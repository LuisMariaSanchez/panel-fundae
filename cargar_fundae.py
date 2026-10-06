"""
Carga los listados FUNDAE 'rptListadoParticipantesPorAgrup' (.xlsx) en una base SQLite normalizada.
Uso:  python cargar_fundae.py <carpeta_con_excels> <fundae.db> [--fecha 2026-10-05]
Se puede ejecutar cada vez que llegue un nuevo corte: añade la foto de crédito de esa fecha
sin borrar las anteriores (si repites la misma fecha, la sustituye).
"""
import sys, re, glob, os, sqlite3, argparse
import pandas as pd

SCHEMA = """
CREATE TABLE IF NOT EXISTS agrupacion(
  id INTEGER PRIMARY KEY, nombre TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS cnae(
  id INTEGER PRIMARY KEY, descripcion TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS convenio(
  id INTEGER PRIMARY KEY, descripcion TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS empresa(
  nif TEXT PRIMARY KEY, razon_social TEXT, plantilla_media INTEGER,
  cnae_id INTEGER REFERENCES cnae(id), convenio_id INTEGER REFERENCES convenio(id),
  pyme INTEGER, nueva_creacion INTEGER, poblacion TEXT,
  telefono TEXT, telefono_original TEXT, email TEXT, actualizado TEXT);
-- Foto del crédito FUNDAE de la empresa en cada fecha de corte (es dato de EMPRESA, no de agrupación)
CREATE TABLE IF NOT EXISTS credito(
  nif TEXT REFERENCES empresa(nif), fecha_corte TEXT,
  reserva INTEGER, importe_reserva_2024 REAL, importe_reserva_2025 REAL,
  credito_asignado REAL, credito_dispuesto REAL, credito_disponible REAL, tgss REAL,
  cofin_exigido REAL, cofin_cumplido REAL, bloqueada INTEGER,
  PRIMARY KEY(nif, fecha_corte));
-- Pertenencia empresa <-> agrupación en cada corte
CREATE TABLE IF NOT EXISTS empresa_agrupacion(
  nif TEXT REFERENCES empresa(nif), agrupacion_id INTEGER REFERENCES agrupacion(id),
  fecha_corte TEXT, anulada INTEGER, archivo_origen TEXT,
  PRIMARY KEY(nif, agrupacion_id, fecha_corte));

DROP VIEW IF EXISTS v_listado;
CREATE VIEW v_listado AS
SELECT ea.fecha_corte, a.nombre AS agrupacion, e.nif, e.razon_social, e.plantilla_media,
       c.descripcion AS cnae, cv.descripcion AS convenio, e.pyme, e.nueva_creacion,
       e.poblacion, e.telefono, e.email,
       cr.reserva, cr.importe_reserva_2024, cr.importe_reserva_2025,
       cr.credito_asignado, cr.credito_dispuesto, cr.credito_disponible, cr.tgss,
       cr.cofin_exigido, cr.cofin_cumplido, cr.bloqueada, ea.anulada
FROM empresa_agrupacion ea
JOIN agrupacion a ON a.id = ea.agrupacion_id
JOIN empresa e    ON e.nif = ea.nif
LEFT JOIN credito cr ON cr.nif = ea.nif AND cr.fecha_corte = ea.fecha_corte
LEFT JOIN cnae c   ON c.id = e.cnae_id
LEFT JOIN convenio cv ON cv.id = e.convenio_id;

DROP VIEW IF EXISTS v_resumen_agrupacion;
CREATE VIEW v_resumen_agrupacion AS
SELECT fecha_corte, agrupacion, COUNT(*) AS empresas,
       SUM(anulada) AS anuladas, SUM(bloqueada) AS bloqueadas,
       ROUND(SUM(credito_asignado),2) AS asignado, ROUND(SUM(credito_dispuesto),2) AS dispuesto,
       ROUND(SUM(credito_disponible),2) AS disponible,
       ROUND(100.0*SUM(credito_dispuesto)/NULLIF(SUM(credito_asignado),0),1) AS pct_consumido
FROM v_listado GROUP BY fecha_corte, agrupacion;

DROP VIEW IF EXISTS v_empresas_multiagrupacion;
CREATE VIEW v_empresas_multiagrupacion AS
SELECT ea.fecha_corte, ea.nif, e.razon_social, COUNT(*) AS n_agrupaciones,
       GROUP_CONCAT(a.nombre, ' | ') AS agrupaciones
FROM empresa_agrupacion ea JOIN empresa e ON e.nif=ea.nif JOIN agrupacion a ON a.id=ea.agrupacion_id
GROUP BY ea.fecha_corte, ea.nif HAVING COUNT(*) > 1;

DROP VIEW IF EXISTS v_incidencias;
CREATE VIEW v_incidencias AS
SELECT nif, fecha_corte, 'Dispuesto + disponible no cuadra con asignado' AS incidencia
  FROM credito WHERE ABS(credito_asignado - credito_dispuesto - credito_disponible) > 0.01
UNION ALL SELECT nif, fecha_corte, 'Dispuesto supera asignado'
  FROM credito WHERE credito_dispuesto > credito_asignado + 0.01
UNION ALL SELECT nif, fecha_corte, 'Cofinanciación privada cumplida < exigida (con crédito dispuesto)'
  FROM credito WHERE credito_dispuesto > 0 AND cofin_cumplido < cofin_exigido
UNION ALL SELECT e.nif, NULL, 'Sin CNAE' FROM empresa e WHERE cnae_id IS NULL
UNION ALL SELECT e.nif, NULL, 'Teléfono de 12 cifras (probablemente dos números truncados)'
  FROM empresa e WHERE LENGTH(telefono_original) > 9;
"""

COLS = {'NIF':'nif','Razón Social':'razon_social','Plantilla Media':'plantilla_media','Reserva':'reserva',
 'Importe Reserva 2024':'importe_reserva_2024','Importe Reserva 2025':'importe_reserva_2025',
 'Crédito asignado':'credito_asignado','Crédito dispuesto':'credito_dispuesto','Crédito disponible':'credito_disponible',
 'TGSS':'tgss','% Cofinanciacion Privada exigido':'cofin_exigido','% Cofinanciacion Privada cumplido':'cofin_cumplido',
 'CNAE':'cnae','Convenio':'convenio','Pyme':'pyme','Nueva Creación':'nueva_creacion','Población':'poblacion',
 'Teléfono':'telefono','Email':'email','Anulada':'anulada','Bloqueada':'bloqueada'}

def sino(v):
    s = str(v).strip().upper().replace('Í','I')
    return 1 if s in ('SI','S','1','TRUE') else 0

def nombre_agrupacion(fn):
    n = os.path.splitext(os.path.basename(fn))[0]
    n = re.sub(r'^AGRUPACION\s+', '', n, flags=re.I)
    n = re.sub(r'\s+\d{1,2}-\d{1,2}$', '', n)     # quita '05-10'
    return n.strip().upper()

def lookup(cur, table, val):
    if val is None or (isinstance(val, float) and pd.isna(val)) or str(val).strip() == '':
        return None
    val = re.sub(r'\s+', ' ', str(val)).strip()
    cur.execute(f"INSERT OR IGNORE INTO {table}(descripcion) VALUES (?)", (val,))
    return cur.execute(f"SELECT id FROM {table} WHERE descripcion=?", (val,)).fetchone()[0]

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('carpeta'); ap.add_argument('db')
    ap.add_argument('--fecha', default=None, help='Fecha de corte YYYY-MM-DD (por defecto, la del nombre de archivo dd-mm del año en curso)')
    a = ap.parse_args()
    con = sqlite3.connect(a.db); cur = con.cursor()
    cur.executescript(SCHEMA)
    files = sorted(glob.glob(os.path.join(a.carpeta, '*.xlsx')))
    def fecha_de(f):
        m = re.search(r'(\d{1,2})-(\d{1,2})\.xlsx$', f)
        return f"{pd.Timestamp.today().year}-{int(m.group(2)):02d}-{int(m.group(1)):02d}" if m else None
    detectadas = {fecha_de(f) for f in files} - {None}
    fechas = set()
    for f in files:
        # archivo sin fecha en el nombre: hereda la del resto si todos comparten la misma
        fecha = a.fecha or fecha_de(f) or (next(iter(detectadas)) if len(detectadas) == 1 else None)
        if not fecha:
            sys.exit(f"No encuentro fecha en '{os.path.basename(f)}'; usa --fecha YYYY-MM-DD")
        fechas.add(fecha)
        df = pd.read_excel(f, dtype={'NIF': str, 'Teléfono': str}).rename(columns=COLS)
        df['nif'] = df['nif'].astype(str).str.strip().str.upper()
        ag = nombre_agrupacion(f)
        cur.execute("INSERT OR IGNORE INTO agrupacion(nombre) VALUES (?)", (ag,))
        ag_id = cur.execute("SELECT id FROM agrupacion WHERE nombre=?", (ag,)).fetchone()[0]
        cur.execute("DELETE FROM empresa_agrupacion WHERE agrupacion_id=? AND fecha_corte=?", (ag_id, fecha))
        for r in df.to_dict('records'):
            tel_raw = re.sub(r'\D', '', str(r.get('telefono') or ''))
            tel = tel_raw[:9] if len(tel_raw) >= 9 else (tel_raw or None)
            cur.execute("""INSERT INTO empresa VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
              ON CONFLICT(nif) DO UPDATE SET razon_social=excluded.razon_social, plantilla_media=excluded.plantilla_media,
              cnae_id=excluded.cnae_id, convenio_id=excluded.convenio_id, pyme=excluded.pyme, nueva_creacion=excluded.nueva_creacion,
              poblacion=excluded.poblacion, telefono=excluded.telefono, telefono_original=excluded.telefono_original,
              email=excluded.email, actualizado=excluded.actualizado WHERE excluded.actualizado >= empresa.actualizado""",
              (r['nif'], str(r['razon_social']).strip(), int(r['plantilla_media']),
               lookup(cur,'cnae',r.get('cnae')), lookup(cur,'convenio',r.get('convenio')),
               sino(r['pyme']), sino(r['nueva_creacion']), str(r['poblacion']).strip(),
               tel, tel_raw or None, str(r['email']).strip().lower(), fecha))
            cur.execute("INSERT OR REPLACE INTO credito VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
              (r['nif'], fecha, sino(r['reserva']), r['importe_reserva_2024'], r['importe_reserva_2025'],
               r['credito_asignado'], r['credito_dispuesto'], r['credito_disponible'], r['tgss'],
               r['cofin_exigido'], r['cofin_cumplido'], sino(r.get('bloqueada','No'))))
            cur.execute("INSERT OR REPLACE INTO empresa_agrupacion VALUES (?,?,?,?,?)",
              (r['nif'], ag_id, fecha, sino(r['anulada']), os.path.basename(f)))
        print(f"  {ag:<28} {len(df):>5} filas  (corte {fecha})")
    con.commit()
    n = lambda q: cur.execute(q).fetchone()[0]
    print(f"OK -> {a.db}: {n('select count(*) from empresa')} empresas, {n('select count(*) from agrupacion')} agrupaciones, "
          f"{n('select count(*) from empresa_agrupacion')} pertenencias, cortes: {sorted(fechas)}")
    con.close()

if __name__ == '__main__':
    main()
