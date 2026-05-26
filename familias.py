"""
SCRIPT: Ranking Ventas x FAMILIA
Uso: py familias.py archivo.txt [output.xlsx]

- Lee el .txt exportado del sistema
- Detecta el período automáticamente
- Si el .xlsx ya existe, agrega el mes nuevo
- Genera comparativo mes a mes por sucursal y familia
- Exporta CSV para importación manual en pgAdmin
- Sube datos a PostgreSQL automáticamente (si está configurado)
"""

import re, sys, os, csv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule

# ════════════════════════════════════════════════════════════
#  CONFIGURACIÓN POSTGRESQL  ← editá estos valores
# ════════════════════════════════════════════════════════════
PG_HOST     = "localhost"
PG_PORT     = 5432
PG_DATABASE = "ventas"        # nombre de tu base de datos
PG_USER     = "postgres"
PG_PASSWORD = "central15"   # ← cambiá esto
PG_TABLA    = "ventas_familias"
# ════════════════════════════════════════════════════════════

# ════════════════════════════════════════════════════════════
#  ORDEN DE SUCURSALES  ← editá si cambia el orden deseado
# ════════════════════════════════════════════════════════════
ORDEN_SUCURSALES = ["Fair", "Burzaco", "A.Korn", "Tucuman"]
# ════════════════════════════════════════════════════════════

# ─── Colores ───────────────────────────────────────────────
C_HEADER   = "1F4E79"
C_SUC      = "2E75B6"
C_FAM_A    = "BDD7EE"
C_FAM_B    = "DEEAF1"
C_TOTAL    = "FCE4D6"
C_WHITE    = "FFFFFF"
C_DARK     = "1F3864"

# ─── Helpers ───────────────────────────────────────────────
def parse_num(s):
    try: return float(s.strip().replace('.','').replace(',','.'))
    except: return 0.0

def hdr(ws, row, col, text, bg=C_HEADER, fg=C_WHITE, bold=True, size=10, center=True, wrap=True):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name='Arial', bold=bold, color=fg, size=size)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center' if center else 'left',
                            vertical='center', wrap_text=wrap)
    return c

def num_fmt(ws, row, col, val, bg=None, bold=False, fg="000000"):
    c = ws.cell(row=row, column=col, value=val)
    c.number_format = '#,##0'
    c.font = Font(name='Arial', bold=bold, size=9, color=fg)
    c.alignment = Alignment(horizontal='right', vertical='center')
    if bg: c.fill = PatternFill('solid', start_color=bg)
    return c

def txt_fmt(ws, row, col, text, bg=None, bold=False, indent=0, fg="000000", size=9):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name='Arial', bold=bold, size=size, color=fg)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=indent)
    if bg: c.fill = PatternFill('solid', start_color=bg)
    return c

def pct_fmt(ws, row, col, val, bg=None):
    c = ws.cell(row=row, column=col, value=val)
    c.number_format = '+0.0%;-0.0%;0%'
    c.font = Font(name='Arial', size=9,
                  color=("375623" if (val or 0) >= 0 else "9C0006"),
                  bold=True)
    c.alignment = Alignment(horizontal='right', vertical='center')
    if bg: c.fill = PatternFill('solid', start_color=bg)
    return c

# ─── Parser ────────────────────────────────────────────────
def parse_txt(filepath):
    with open(filepath, 'r', encoding='latin-1') as f:
        lines = f.readlines()

    periodo = None
    records = []
    current_suc_code = current_suc = None
    current_fam_code = current_fam = None

    for line in lines:
        clean = re.sub(r'[\x00-\x1f\x80-\xff]', ' ', line).strip()
        if not clean:
            continue

        # Detectar período
        if not periodo:
            m = re.search(r'Del\s+(\d{2}/\d{2}/\d{4})\s+al\s+(\d{2}/\d{2}/\d{4})', clean)
            if m:
                d_desde, d_hasta = m.group(1), m.group(2)
                # Nombre de período: "Feb 2026"
                meses = ['','Ene','Feb','Mar','Abr','May','Jun',
                         'Jul','Ago','Sep','Oct','Nov','Dic']
                mes_num = int(d_desde[3:5])
                anio    = d_desde[6:]
                periodo = f"{meses[mes_num]} {anio}"
                periodo_full = f"{d_desde} al {d_hasta}"

        m = re.search(r'^Sucursal\s+(\S+)\s+(.+?)\s+([\d\.]+,\d+)\s+\d', clean)
        if m:
            current_suc_code = m.group(1).strip()
            current_suc      = m.group(2).strip().rstrip('. ')
            records.append({'tipo':'Sucursal','suc_code':current_suc_code,'sucursal':current_suc,
                            'fam_code':None,'familia':None,'total':parse_num(m.group(3))})
            current_fam_code = current_fam = None
            continue

        m = re.search(r'^Familia\s+(\S+)\s+(.+?)\s+([\d\.]+,\d+)\s+\d', clean)
        if m:
            current_fam_code = m.group(1).strip()
            current_fam      = m.group(2).strip()
            records.append({'tipo':'Familia','suc_code':current_suc_code,'sucursal':current_suc,
                            'fam_code':current_fam_code,'familia':current_fam,'total':parse_num(m.group(3))})
            continue

    return periodo, periodo_full, records

# ─── Construir datos por mes ────────────────────────────────
def build_data(records):
    sucursales = []
    seen_suc   = set()
    familias   = []
    seen_fam   = set()
    fam_by_suc = {}   # (sucursal, familia) -> total
    suc_totals = {}   # sucursal -> total

    for r in records:
        if r['tipo'] == 'Sucursal':
            if r['sucursal'] not in seen_suc:
                sucursales.append((r['suc_code'], r['sucursal']))
                seen_suc.add(r['sucursal'])
            suc_totals[r['sucursal']] = r['total']
        elif r['tipo'] == 'Familia':
            if r['familia'] not in seen_fam:
                familias.append((r['fam_code'], r['familia']))
                seen_fam.add(r['familia'])
            fam_by_suc[(r['sucursal'], r['familia'])] = r['total']

    familias.sort(key=lambda x: x[0] or '')
    sucursales.sort(key=lambda x: ORDEN_SUCURSALES.index(x[1]) if x[1] in ORDEN_SUCURSALES else 99)
    return sucursales, familias, fam_by_suc, suc_totals

# ─── Leer historial del Excel si existe ────────────────────
def read_existing(xlsx_path):
    """Devuelve dict: mes -> {(sucursal,familia): total, '__suc__sucursal': total}"""
    if not os.path.exists(xlsx_path):
        return {}, []
    wb = load_workbook(xlsx_path, data_only=True)
    if 'Datos Historicos' not in wb.sheetnames:
        return {}, []
    ws = wb['Datos Historicos']
    # Formato: Periodo | Sucursal | Familia | Total
    history = {}
    meses_order = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]: continue
        per, suc, fam, total = row[0], row[1], row[2], row[3]
        if per not in history:
            history[per] = {}
            meses_order.append(per)
        key = (suc, fam) if fam else ('__suc__', suc)
        history[per][key] = total or 0
    return history, meses_order

# ─── Escribir hoja Datos Historicos ────────────────────────
def write_historico(wb, all_history, meses_order, all_suc, all_fam):
    if 'Datos Historicos' in wb.sheetnames:
        del wb['Datos Historicos']
    ws = wb.create_sheet('Datos Historicos')
    hdr(ws,1,1,'Periodo'); hdr(ws,1,2,'Sucursal'); hdr(ws,1,3,'Familia'); hdr(ws,1,4,'Total')
    row = 2
    for mes in meses_order:
        data = all_history[mes]
        # Totales sucursal
        for _, suc in all_suc:
            val = data.get(('__suc__', suc), 0)
            ws.cell(row,1,mes); ws.cell(row,2,suc); ws.cell(row,3,None)
            c = ws.cell(row,4,val); c.number_format='#,##0'
            row += 1
        # Familias
        for _, fam in all_fam:
            for _, suc in all_suc:
                val = data.get((suc, fam), 0)
                ws.cell(row,1,mes); ws.cell(row,2,suc); ws.cell(row,3,fam)
                c = ws.cell(row,4,val); c.number_format='#,##0'
                row += 1
    for col,w in [(1,12),(2,16),(3,26),(4,14)]:
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = 'A2'

# ─── Hoja: Familias x Sucursal (mes actual) ────────────────
def write_familias_mes(wb, sheet_name, periodo_full, sucursales, familias, fam_by_suc, suc_totals):
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    ws.freeze_panes = 'C3'

    n_suc = len(sucursales)
    total_col = 2 + n_suc + 1

    # Fila 1: título
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col)
    hdr(ws, 1, 1, f"RANKING VENTA x FAMILIA  |  {periodo_full}", size=12)
    ws.row_dimensions[1].height = 22

    # Fila 2: cabeceras
    hdr(ws, 2, 1, "Cod.", bg=C_SUC); hdr(ws, 2, 2, "Familia", bg=C_SUC)
    for i, (_, suc) in enumerate(sucursales):
        hdr(ws, 2, 3+i, suc, bg=C_SUC)
    hdr(ws, 2, total_col, "TOTAL GENERAL", bg=C_HEADER)
    ws.row_dimensions[2].height = 18

    # Fila 3: totales sucursal
    hdr(ws, 3, 1, "", bg=C_TOTAL)
    hdr(ws, 3, 2, "TOTAL SUCURSAL", bg=C_TOTAL, fg="9C0006")
    for i, (_, suc) in enumerate(sucursales):
        num_fmt(ws, 3, 3+i, suc_totals.get(suc, 0), bg=C_TOTAL, bold=True)
    sc = get_column_letter(3); ec = get_column_letter(2+n_suc)
    c = ws.cell(3, total_col, value=f"=SUM({sc}3:{ec}3)")
    c.number_format='#,##0'; c.font=Font(name='Arial',bold=True,size=9,color="9C0006")
    c.fill=PatternFill('solid',start_color=C_TOTAL)
    c.alignment=Alignment(horizontal='right',vertical='center')
    ws.row_dimensions[3].height = 18

    # Filas familias
    for fi, (fcod, fam) in enumerate(familias):
        row = 4 + fi
        bg = C_FAM_A if fi % 2 == 0 else C_FAM_B
        txt_fmt(ws, row, 1, fcod, bg=bg)
        txt_fmt(ws, row, 2, fam,  bg=bg, bold=True)
        for i, (_, suc) in enumerate(sucursales):
            val = fam_by_suc.get((suc, fam), None)
            num_fmt(ws, row, 3+i, val, bg=bg)
        sc2 = get_column_letter(3); ec2 = get_column_letter(2+n_suc)
        c = ws.cell(row, total_col, value=f"=SUM({sc2}{row}:{ec2}{row})")
        c.number_format='#,##0'; c.font=Font(name='Arial',bold=True,size=9)
        c.fill=PatternFill('solid',start_color=bg)
        c.alignment=Alignment(horizontal='right',vertical='center')

    # Anchos
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 26
    for i in range(n_suc+1):
        ws.column_dimensions[get_column_letter(3+i)].width = 14

# ─── Hoja: Comparativo meses ───────────────────────────────
def write_comparativo(wb, all_history, meses_order, all_suc, all_fam):
    if 'Comparativo Familias' in wb.sheetnames:
        del wb['Comparativo Familias']
    ws = wb.create_sheet('Comparativo Familias')
    ws.freeze_panes = 'C3'

    if len(meses_order) < 1:
        ws['A1'] = 'Sin datos suficientes para comparativo.'
        return

    n_meses = len(meses_order)
    # Columnas: Cod | Familia | [por cada sucursal: mes1, mes2, ..., Var%] |  ...
    # Simplificado: Cod | Familia | [por cada mes: Total General] | Var% ult 2 meses
    # + bloque por sucursal

    col = 1
    hdr(ws,1,col,"Cod.",bg=C_SUC); hdr(ws,2,col,"Cod.",bg=C_SUC); col+=1
    hdr(ws,1,col,"Familia",bg=C_SUC); hdr(ws,2,col,"Familia",bg=C_SUC); col+=1

    # Por sucursal: columnas de cada mes + variación
    suc_col_start = {}
    for _, suc in all_suc:
        suc_col_start[suc] = col
        span = n_meses + (1 if n_meses >= 2 else 0)
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col+span-1)
        hdr(ws,1,col,suc,bg=C_SUC)
        for mes in meses_order:
            hdr(ws,2,col,mes,bg="2E75B6",fg=C_WHITE,size=8)
            col+=1
        if n_meses >= 2:
            hdr(ws,2,col,"Var %",bg="833C00",fg=C_WHITE,size=8)
            col+=1

    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 18

    # Merge título general
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=1)

    for fi, (fcod, fam) in enumerate(all_fam):
        row = 3 + fi
        bg = C_FAM_A if fi % 2 == 0 else C_FAM_B
        txt_fmt(ws, row, 1, fcod, bg=bg)
        txt_fmt(ws, row, 2, fam,  bg=bg, bold=True)

        for _, suc in all_suc:
            sc = suc_col_start[suc]
            vals = []
            for mi, mes in enumerate(meses_order):
                val = all_history[mes].get((suc,fam), None)
                vals.append(val)
                num_fmt(ws, row, sc+mi, val, bg=bg)
            if n_meses >= 2:
                v_ant = vals[-2] or 0
                v_act = vals[-1] or 0
                var_col = sc + n_meses
                if v_ant and v_ant != 0:
                    pct = (v_act - v_ant) / v_ant
                    pct_fmt(ws, row, var_col, pct, bg=bg)
                else:
                    ws.cell(row, var_col, value=None).fill = PatternFill('solid',start_color=bg)

    # Anchos
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 26
    col_idx = 3
    for _, suc in all_suc:
        for _ in meses_order:
            ws.column_dimensions[get_column_letter(col_idx)].width = 12
            col_idx += 1
        if n_meses >= 2:
            ws.column_dimensions[get_column_letter(col_idx)].width = 8
            col_idx += 1

# ─── Exportar CSV ──────────────────────────────────────────
def export_csv(records, periodo, periodo_full, csv_path):
    """
    Genera CSV con formato listo para importar en pgAdmin.
    Tabla: ventas_familias(periodo, fecha_desde, fecha_hasta,
                           sucursal_cod, sucursal, familia_cod,
                           familia, cantidad)
    """
    fecha_desde, fecha_hasta = periodo_full.split(' al ')
    filas = []
    for r in records:
        if r['tipo'] == 'Familia':
            filas.append([
                periodo, fecha_desde, fecha_hasta,
                r['suc_code'], r['sucursal'],
                r['fam_code'], r['familia'],
                r['total']
            ])
    with open(csv_path, 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(['periodo','fecha_desde','fecha_hasta',
                    'sucursal_cod','sucursal','familia_cod','familia','cantidad'])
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
      cantidad      NUMERIC(15,2),
      UNIQUE(periodo, sucursal_cod, familia_cod)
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
    # Convertir fechas dd/mm/yyyy -> yyyy-mm-dd
    def fmt_date(d):
        p = d.split('/')
        return f"{p[2]}-{p[1]}-{p[0]}"
    fd = fmt_date(fecha_desde)
    fh = fmt_date(fecha_hasta)

    filas = []
    for r in records:
        if r['tipo'] == 'Familia':
            filas.append((periodo, fd, fh,
                          r['suc_code'], r['sucursal'],
                          r['fam_code'], r['familia'],
                          r['total']))
    try:
        conn = psycopg2.connect(
            host=PG_HOST, port=PG_PORT, dbname=PG_DATABASE,
            user=PG_USER, password=PG_PASSWORD
        )
        cur = conn.cursor()

        # Crear tabla si no existe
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
                cantidad      NUMERIC(15,2),
                UNIQUE(periodo, sucursal_cod, familia_cod)
            );
        """)

        # Insertar o actualizar (upsert)
        sql = f"""
            INSERT INTO {PG_TABLA}
                (periodo, fecha_desde, fecha_hasta, sucursal_cod,
                 sucursal, familia_cod, familia, cantidad)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
            ON CONFLICT (periodo, sucursal_cod, familia_cod)
            DO UPDATE SET
                cantidad    = EXCLUDED.cantidad,
                fecha_desde = EXCLUDED.fecha_desde,
                fecha_hasta = EXCLUDED.fecha_hasta;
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
        print("Uso: py familias.py archivo.txt [output.xlsx]")
        sys.exit(1)

    txt_path  = sys.argv[1]
    xlsx_path = sys.argv[2] if len(sys.argv) > 2 else "ventas_familias.xlsx"
    csv_path  = xlsx_path.replace('.xlsx', '.csv')

    print(f"\nLeyendo: {txt_path}")
    periodo, periodo_full, records = parse_txt(txt_path)
    print(f"Período detectado: {periodo}  ({periodo_full})")

    sucursales, familias, fam_by_suc, suc_totals = build_data(records)
    print(f"Sucursales: {[s for _,s in sucursales]}")
    print(f"Familias:   {len(familias)}")

    # ── Excel ──
    all_history, meses_order = read_existing(xlsx_path)
    mes_data = {}
    for _, suc in sucursales:
        mes_data[('__suc__', suc)] = suc_totals.get(suc, 0)
    for _, fam in familias:
        for _, suc in sucursales:
            mes_data[(suc, fam)] = fam_by_suc.get((suc, fam), 0)
    if periodo not in all_history:
        meses_order.append(periodo)
    all_history[periodo] = mes_data
    all_suc = sucursales
    all_fam = familias

    if os.path.exists(xlsx_path):
        wb = load_workbook(xlsx_path)
    else:
        wb = Workbook()
        if 'Sheet' in wb.sheetnames:
            del wb['Sheet']

    sheet_name = periodo[:3] + " " + periodo.split()[-1]
    write_familias_mes(wb, sheet_name, periodo_full, all_suc, all_fam, fam_by_suc, suc_totals)
    write_comparativo(wb, all_history, meses_order, all_suc, all_fam)
    write_historico(wb, all_history, meses_order, all_suc, all_fam)

    sheet_order = ['Comparativo Familias'] + \
                  [s for s in wb.sheetnames if s not in ('Comparativo Familias','Datos Historicos')] + \
                  ['Datos Historicos']
    wb._sheets.sort(key=lambda s: sheet_order.index(s.title) if s.title in sheet_order else 99)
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