"""
SCRIPT: Ranking Ventas x DEPARTAMENTO
Uso: py deptos.py archivo.txt [output.xlsx]

- Lee el .txt exportado del sistema
- Detecta el período automáticamente
- Si el .xlsx ya existe, agrega el mes nuevo
- Genera comparativo mes a mes por sucursal, familia y departamento
- Exporta CSV para importación manual en pgAdmin
- Sube datos a PostgreSQL automáticamente (si está configurado)
"""

import re, sys, os, csv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ════════════════════════════════════════════════════════════
#  CONFIGURACIÓN POSTGRESQL  ← editá estos valores
# ════════════════════════════════════════════════════════════
PG_HOST     = "localhost"
PG_PORT     = 5432
PG_DATABASE = "ventas"        # nombre de tu base de datos
PG_USER     = "postgres"
PG_PASSWORD = "central15"   # ← cambiá esto
PG_TABLA    = "ventas_departamentos"
# ════════════════════════════════════════════════════════════

# ════════════════════════════════════════════════════════════
#  ORDEN DE SUCURSALES  ← editá si cambia el orden deseado
# ════════════════════════════════════════════════════════════
ORDEN_SUCURSALES = ["Fair", "Burzaco", "A.Korn", "Tucuman"]
# ════════════════════════════════════════════════════════════

C_HEADER = "1F4E79"
C_SUC    = "2E75B6"
C_FAM_A  = "BDD7EE"
C_FAM_B  = "DEEAF1"
C_DEP_A  = "EBF3FB"
C_DEP_B  = "F5F5F5"
C_TOTAL  = "FCE4D6"
C_WHITE  = "FFFFFF"

def parse_num(s):
    try: return float(s.strip().replace('.','').replace(',','.'))
    except: return 0.0

def hdr(ws, row, col, text, bg=C_HEADER, fg=C_WHITE, bold=True, size=10, center=True):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name='Arial', bold=bold, color=fg, size=size)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center' if center else 'left', vertical='center', wrap_text=True)
    return c

def num_fmt(ws, row, col, val, bg=None, bold=False):
    c = ws.cell(row=row, column=col, value=val)
    c.number_format = '#,##0'
    c.font = Font(name='Arial', bold=bold, size=9)
    c.alignment = Alignment(horizontal='right', vertical='center')
    if bg: c.fill = PatternFill('solid', start_color=bg)
    return c

def txt_fmt(ws, row, col, text, bg=None, bold=False, size=9):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name='Arial', bold=bold, size=size)
    c.alignment = Alignment(horizontal='left', vertical='center')
    if bg: c.fill = PatternFill('solid', start_color=bg)
    return c

def pct_fmt(ws, row, col, val, bg=None):
    c = ws.cell(row=row, column=col, value=val)
    c.number_format = '+0.0%;-0.0%;0%'
    color = "375623" if (val or 0) >= 0 else "9C0006"
    c.font = Font(name='Arial', size=9, color=color, bold=True)
    c.alignment = Alignment(horizontal='right', vertical='center')
    if bg: c.fill = PatternFill('solid', start_color=bg)
    return c

# ─── Parser ────────────────────────────────────────────────
def parse_txt(filepath):
    with open(filepath, 'r', encoding='latin-1') as f:
        lines = f.readlines()

    periodo = periodo_full = None
    records = []
    cur_suc_code = cur_suc = None
    cur_fam_code = cur_fam = None

    meses = ['','Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']

    for line in lines:
        clean = re.sub(r'[\x00-\x1f\x80-\xff]', ' ', line).strip()
        if not clean: continue

        if not periodo:
            m = re.search(r'Del\s+(\d{2}/\d{2}/\d{4})\s+al\s+(\d{2}/\d{2}/\d{4})', clean)
            if m:
                d_desde = m.group(1)
                d_hasta = m.group(2)
                mes_num = int(d_desde[3:5])
                anio    = d_desde[6:]
                periodo = f"{meses[mes_num]} {anio}"
                periodo_full = f"{d_desde} al {d_hasta}"

        m = re.search(r'^Sucursal\s+(\S+)\s+(.+?)\s+([\d\.]+,\d+)\s+\d', clean)
        if m:
            cur_suc_code = m.group(1).strip()
            cur_suc      = m.group(2).strip().rstrip('. ')
            cur_fam_code = cur_fam = None
            continue

        m = re.search(r'^Familia\s+(\S+)\s+(.+?)\s+([\d\.]+,\d+)\s+\d', clean)
        if m:
            cur_fam_code = m.group(1).strip()
            cur_fam      = m.group(2).strip()
            continue

        m = re.search(r'^Departamento\s+(\S+)\s+(.+?)\s+([\d\.]+,\d+)\s+\d', clean)
        if m:
            records.append({
                'suc_code':  cur_suc_code,
                'sucursal':  cur_suc,
                'fam_code':  cur_fam_code,
                'familia':   cur_fam,
                'dep_code':  m.group(1).strip(),
                'depto':     m.group(2).strip(),
                'total':     parse_num(m.group(3))
            })

    return periodo, periodo_full, records

# ─── Leer historial ─────────────────────────────────────────
def read_existing(xlsx_path):
    if not os.path.exists(xlsx_path):
        return {}, []
    wb = load_workbook(xlsx_path, data_only=True)
    if 'Datos Historicos' not in wb.sheetnames:
        return {}, []
    ws = wb['Datos Historicos']
    history = {}
    meses_order = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]: continue
        per, suc, fam, dep, total = row[0], row[1], row[2], row[3], row[4]
        if per not in history:
            history[per] = {}
            meses_order.append(per)
        history[per][(suc, fam, dep)] = total or 0
    return history, meses_order

# ─── Guardar histórico ──────────────────────────────────────
def write_historico(wb, all_history, meses_order, all_keys):
    if 'Datos Historicos' in wb.sheetnames:
        del wb['Datos Historicos']
    ws = wb.create_sheet('Datos Historicos')
    for ci, h in enumerate(['Periodo','Sucursal','Familia','Departamento','Total'], 1):
        hdr(ws, 1, ci, h)
    row = 2
    for mes in meses_order:
        data = all_history[mes]
        for key in all_keys:
            val = data.get(key, 0)
            ws.cell(row,1,mes); ws.cell(row,2,key[0]); ws.cell(row,3,key[1]); ws.cell(row,4,key[2])
            c = ws.cell(row,5,val); c.number_format='#,##0'
            row += 1
    for ci,w in [(1,12),(2,16),(3,24),(4,30),(5,14)]:
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = 'A2'

# ─── Hoja mes actual ────────────────────────────────────────
def write_deptos_mes(wb, sheet_name, periodo_full, records, sucursales):
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    ws.freeze_panes = 'D3'

    n_suc = len(sucursales)
    total_col = 4 + n_suc

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col)
    hdr(ws, 1, 1, f"RANKING VENTA x DEPARTAMENTO  |  {periodo_full}", size=12)
    ws.row_dimensions[1].height = 22

    for ci, h in enumerate(['Familia','Cod. Dpto.','Departamento'], 1):
        hdr(ws, 2, ci, h, bg=C_SUC)
    for i, suc in enumerate(sucursales):
        hdr(ws, 2, 4+i, suc, bg=C_SUC)
    hdr(ws, 2, total_col, "TOTAL GENERAL", bg=C_HEADER)
    ws.row_dimensions[2].height = 18

    # Agrupar: lista ordenada de (fam_code, familia, dep_code, depto)
    keys_seen = set()
    keys_order = []
    fam_code_map = {}
    for r in records:
        k = (r['fam_code'], r['familia'], r['dep_code'], r['depto'])
        if k not in keys_seen:
            keys_seen.add(k)
            keys_order.append(k)
            fam_code_map[r['familia']] = r['fam_code']
    keys_order.sort(key=lambda x: (x[0] or '', x[2] or ''))

    # Lookup ventas
    dep_suc = {}
    for r in records:
        dep_suc[(r['sucursal'], r['familia'], r['depto'])] = r['total']

    prev_fam = None
    fam_idx = -1
    for ki, (fcod, fam, dcod, dep) in enumerate(keys_order):
        row = 3 + ki
        if fam != prev_fam:
            fam_idx += 1
            prev_fam = fam
        bg = C_FAM_A if fam_idx % 2 == 0 else C_DEP_A

        txt_fmt(ws, row, 1, fam,  bg=bg, bold=False)
        txt_fmt(ws, row, 2, dcod, bg=bg)
        txt_fmt(ws, row, 3, dep,  bg=bg)

        for i, suc in enumerate(sucursales):
            val = dep_suc.get((suc, fam, dep), None)
            num_fmt(ws, row, 4+i, val, bg=bg)

        sc = get_column_letter(4); ec = get_column_letter(3+n_suc)
        c = ws.cell(row, total_col, value=f"=SUM({sc}{row}:{ec}{row})")
        c.number_format='#,##0'; c.font=Font(name='Arial',bold=True,size=9)
        c.fill=PatternFill('solid',start_color=bg)
        c.alignment=Alignment(horizontal='right',vertical='center')

    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 30
    for i in range(n_suc+1):
        ws.column_dimensions[get_column_letter(4+i)].width = 13

# ─── Hoja comparativo ───────────────────────────────────────
def write_comparativo(wb, all_history, meses_order, all_keys, sucursales):
    if 'Comparativo Deptos' in wb.sheetnames:
        del wb['Comparativo Deptos']
    ws = wb.create_sheet('Comparativo Deptos')
    ws.freeze_panes = 'D3'

    if len(meses_order) < 1:
        ws['A1'] = 'Sin datos para comparativo.'
        return

    n_meses = len(meses_order)
    has_var = n_meses >= 2

    # Cabeceras fijas
    hdr(ws,1,1,"Familia",bg=C_SUC); hdr(ws,2,1,"Familia",bg=C_SUC)
    hdr(ws,1,2,"Cod.",bg=C_SUC);    hdr(ws,2,2,"Cod.",bg=C_SUC)
    hdr(ws,1,3,"Departamento",bg=C_SUC); hdr(ws,2,3,"Departamento",bg=C_SUC)

    col = 4
    suc_col_start = {}
    for suc in sucursales:
        suc_col_start[suc] = col
        span = n_meses + (1 if has_var else 0)
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col+span-1)
        hdr(ws,1,col,suc,bg=C_SUC)
        for mes in meses_order:
            hdr(ws,2,col,mes,bg="2E75B6",fg=C_WHITE,size=8)
            col += 1
        if has_var:
            hdr(ws,2,col,"Var%",bg="833C00",fg=C_WHITE,size=8)
            col += 1

    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 18

    prev_fam = None; fam_idx = -1
    for ki, (suc0, fam, dep) in enumerate(all_keys):
        # all_keys are (suc, fam, dep) — we need unique (fam, dep) rows
        pass

    # Build unique (fam_code, fam, dep_code, dep) list from all history
    dep_meta = {}  # (fam, dep) -> (fam_code, dep_code)
    for mes, data in all_history.items():
        for (suc, fam, dep) in data.keys():
            if (fam, dep) not in dep_meta:
                dep_meta[(fam, dep)] = ('', '')

    # Try to enrich from records in current parse (passed via all_keys which is list of (suc,fam,dep))
    rows_list = sorted(set((fam, dep) for (_, fam, dep) in all_keys), key=lambda x: (x[0] or '', x[1] or ''))

    for ri, (fam, dep) in enumerate(rows_list):
        row = 3 + ri
        if fam != prev_fam:
            fam_idx += 1
            prev_fam = fam
        bg = C_FAM_A if fam_idx % 2 == 0 else C_DEP_A

        txt_fmt(ws, row, 1, fam, bg=bg)
        txt_fmt(ws, row, 2, dep_meta.get((fam,dep),('',''))[1], bg=bg)
        txt_fmt(ws, row, 3, dep, bg=bg)

        for suc in sucursales:
            sc = suc_col_start[suc]
            vals = [all_history[mes].get((suc, fam, dep), None) for mes in meses_order]
            for mi, v in enumerate(vals):
                num_fmt(ws, row, sc+mi, v, bg=bg)
            if has_var:
                v_ant = vals[-2] or 0
                v_act = vals[-1] or 0
                var_col = sc + n_meses
                if v_ant:
                    pct_fmt(ws, row, var_col, (v_act - v_ant) / v_ant, bg=bg)
                else:
                    ws.cell(row, var_col).fill = PatternFill('solid', start_color=bg)

    # Anchos
    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 8
    ws.column_dimensions['C'].width = 28
    c = 4
    for suc in sucursales:
        for _ in meses_order:
            ws.column_dimensions[get_column_letter(c)].width = 12; c+=1
        if has_var:
            ws.column_dimensions[get_column_letter(c)].width = 8; c+=1

# ─── MAIN ──────────────────────────────────────────────────
def main():
    if len(sys.argv) < 2:
        print("Uso: python script_departamentos.py archivo.txt [output.xlsx]")
        sys.exit(1)

# ─── Exportar CSV ──────────────────────────────────────────
def export_csv(records, periodo, periodo_full, csv_path):
    """
    Genera CSV listo para importar en pgAdmin.
    Tabla: ventas_departamentos(periodo, fecha_desde, fecha_hasta,
                                sucursal_cod, sucursal, familia_cod,
                                familia, depto_cod, departamento, cantidad)
    """
    fecha_desde, fecha_hasta = periodo_full.split(' al ')
    filas = []
    for r in records:
        filas.append([
            periodo, fecha_desde, fecha_hasta,
            r['suc_code'], r['sucursal'],
            r['fam_code'], r['familia'],
            r['dep_code'], r['depto'],
            r['total']
        ])
    with open(csv_path, 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(['periodo','fecha_desde','fecha_hasta',
                    'sucursal_cod','sucursal','familia_cod','familia',
                    'depto_cod','departamento','cantidad'])
        w.writerows(filas)
    print(f"✓ CSV exportado: {csv_path}  ({len(filas)} filas)")
    print(f"\n  Para importar en pgAdmin:")
    print(f"  1. Creá la tabla con el SQL de abajo (solo la primera vez)")
    print(f"  2. Click derecho en la tabla → Import/Export → Import")
    print(f"  3. Seleccioná el archivo: {csv_path}")
    print(f"  4. Formato: CSV, Header: activado, Delimiter: coma\n")
    print("  -- SQL para crear la tabla (ejecutá en pgAdmin Query Tool):")
    print(f"""
  CREATE TABLE IF NOT EXISTS {PG_TABLA} (
      id            SERIAL PRIMARY KEY,
      periodo       VARCHAR(10),
      fecha_desde   DATE,
      fecha_hasta   DATE,
      sucursal_cod  VARCHAR(10),
      sucursal      VARCHAR(50),
      familia_cod   VARCHAR(10),
      familia       VARCHAR(50),
      depto_cod     VARCHAR(10),
      departamento  VARCHAR(80),
      cantidad      NUMERIC(15,2),
      UNIQUE(periodo, sucursal_cod, depto_cod)
  );
""")

# ─── Subir a PostgreSQL ─────────────────────────────────────
def upload_postgres(records, periodo, periodo_full):
    try:
        import psycopg2
    except ImportError:
        print("  psycopg2 no instalado. Ejecutá: py -m pip install psycopg2-binary")
        return

    fecha_desde, fecha_hasta = periodo_full.split(' al ')
    def fmt_date(d):
        p = d.split('/')
        return f"{p[2]}-{p[1]}-{p[0]}"
    fd = fmt_date(fecha_desde)
    fh = fmt_date(fecha_hasta)

    filas = [(periodo, fd, fh,
              r['suc_code'], r['sucursal'],
              r['fam_code'], r['familia'],
              r['dep_code'], r['depto'],
              r['total']) for r in records]
    try:
        import psycopg2
        conn = psycopg2.connect(
            host=PG_HOST, port=PG_PORT, dbname=PG_DATABASE,
            user=PG_USER, password=PG_PASSWORD
        )
        cur = conn.cursor()
        cur.execute(f"""
            CREATE TABLE IF NOT EXISTS {PG_TABLA} (
                id            SERIAL PRIMARY KEY,
                periodo       VARCHAR(10),
                fecha_desde   DATE,
                fecha_hasta   DATE,
                sucursal_cod  VARCHAR(10),
                sucursal      VARCHAR(50),
                familia_cod   VARCHAR(10),
                familia       VARCHAR(50),
                depto_cod     VARCHAR(10),
                departamento  VARCHAR(80),
                cantidad      NUMERIC(15,2),
                UNIQUE(periodo, sucursal_cod, depto_cod)
            );
        """)
        sql = f"""
            INSERT INTO {PG_TABLA}
                (periodo, fecha_desde, fecha_hasta, sucursal_cod, sucursal,
                 familia_cod, familia, depto_cod, departamento, cantidad)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            ON CONFLICT (periodo, sucursal_cod, depto_cod)
            DO UPDATE SET
                cantidad     = EXCLUDED.cantidad,
                fecha_desde  = EXCLUDED.fecha_desde,
                fecha_hasta  = EXCLUDED.fecha_hasta;
        """
        cur.executemany(sql, filas)
        conn.commit()
        cur.close()
        conn.close()
        print(f"✓ PostgreSQL: {len(filas)} filas subidas a '{PG_TABLA}' ({PG_DATABASE}@{PG_HOST})")
    except Exception as e:
        print(f"✗ Error PostgreSQL: {e}")
        print("  Verificá los datos de conexión al inicio del script.")

# ─── MAIN ──────────────────────────────────────────────────
def main():
    if len(sys.argv) < 2:
        print("Uso: py deptos.py archivo.txt [output.xlsx]")
        sys.exit(1)

    txt_path  = sys.argv[1]
    xlsx_path = sys.argv[2] if len(sys.argv) > 2 else "ventas_departamentos.xlsx"
    csv_path  = xlsx_path.replace('.xlsx', '.csv')

    print(f"\nLeyendo: {txt_path}")
    periodo, periodo_full, records = parse_txt(txt_path)
    print(f"Período: {periodo}  ({periodo_full})")

    sucursales = []
    seen = set()
    for r in records:
        if r['sucursal'] and r['sucursal'] not in seen:
            sucursales.append(r['sucursal'])
            seen.add(r['sucursal'])
    sucursales.sort(key=lambda s: ORDEN_SUCURSALES.index(s) if s in ORDEN_SUCURSALES else 99)
    print(f"Sucursales: {sucursales}")
    print(f"Departamentos: {len(set((r['familia'],r['depto']) for r in records))}")

    # ── Excel ──
    all_history, meses_order = read_existing(xlsx_path)
    mes_data = {}
    for r in records:
        key = (r['sucursal'], r['familia'], r['depto'])
        mes_data[key] = r['total']
    if periodo not in all_history:
        meses_order.append(periodo)
    all_history[periodo] = mes_data

    all_keys = sorted(set(k for data in all_history.values() for k in data.keys()),
                      key=lambda x: (x[1] or '', x[2] or ''))

    if os.path.exists(xlsx_path):
        wb = load_workbook(xlsx_path)
    else:
        wb = Workbook()
        if 'Sheet' in wb.sheetnames: del wb['Sheet']

    write_deptos_mes(wb, periodo, periodo_full, records, sucursales)
    write_comparativo(wb, all_history, meses_order, all_keys, sucursales)
    write_historico(wb, all_history, meses_order, all_keys)

    order = ['Comparativo Deptos'] + \
            [s for s in wb.sheetnames if s not in ('Comparativo Deptos','Datos Historicos')] + \
            ['Datos Historicos']
    wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 99)
    wb.save(xlsx_path)
    print(f"✓ Excel guardado: {xlsx_path}  |  Hojas: {wb.sheetnames}")

    # ── CSV ──
    print("\n── Exportando CSV ──")
    export_csv(records, periodo, periodo_full, csv_path)

    # ── PostgreSQL ──
    print("── Subiendo a PostgreSQL ──")
    upload_postgres(records, periodo, periodo_full)

if __name__ == '__main__':
    main()