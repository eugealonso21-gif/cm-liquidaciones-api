"""
CM Liquidaciones — Backend Flask
Recibe: CSV de AFIP + config del cliente (JSON)
Devuelve: archivo .xlsx listo para descargar
"""

from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
import io
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

app = Flask(__name__)
CORS(app)

# ─── ESTILOS ──────────────────────────────────────────────────────────────────
def thin():
    s = Side(style='thin')
    return Border(left=s, right=s, top=s, bottom=s)

def hair():
    s = Side(style='hair')
    return Border(left=s, right=s, top=s, bottom=s)

FILLS = {
    "header":  PatternFill('solid', fgColor='0F172A'),
    "juri_h":  PatternFill('solid', fgColor='3B82F6'),
    "col_hdr": PatternFill('solid', fgColor='D6DCE4'),
    "subtot":  PatternFill('solid', fgColor='E2EFDA'),
    "total_f": PatternFill('solid', fgColor='FCE4D6'),
    "liquid":  PatternFill('solid', fgColor='FFF2CC'),
    "caba":    PatternFill('solid', fgColor='DBEAFE'),
    "lp":      PatternFill('solid', fgColor='DCFCE7'),
    "cba":     PatternFill('solid', fgColor='FEF9C3'),
    "rural":   PatternFill('solid', fgColor='F3E8FF'),
    "grey":    PatternFill('solid', fgColor='F1F5F9'),
    "sect":    PatternFill('solid', fgColor='DDEBF7'),
}

JFILL = {"901": "caba", "911": "lp", "904": "cba", "rural": "rural"}

def ft(bold=False, size=9, color='000000', italic=False):
    return Font(name='Arial', bold=bold, size=size, color=color, italic=italic)

ALIGN_C = Alignment(horizontal='center', vertical='center', wrap_text=True)
ALIGN_L = Alignment(horizontal='left',   vertical='center')
ALIGN_R = Alignment(horizontal='right',  vertical='center')
NUM_ARS  = '#,##0.00'
NUM_ARS0 = '#,##0'

MESES = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
         "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
MESES_UPPER = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO",
               "JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]

# ─── PARSEO CSV ───────────────────────────────────────────────────────────────
def parse_csv(content_bytes):
    text = content_bytes.decode('latin-1')
    reader = csv.DictReader(io.StringIO(text), delimiter=';')
    return [dict(row) for row in reader]

def get_mes_num(fecha):
    try:
        return int(fecha[5:7])
    except:
        return 0

def get_mes_nombre(fecha):
    m = get_mes_num(fecha)
    return MESES[m-1] if 1 <= m <= 12 else "?"

def parse_importe(val):
    try:
        return float(str(val).replace('.','').replace(',','.'))
    except:
        return 0.0

# ─── CLASIFICACIÓN ────────────────────────────────────────────────────────────
def clasificar(rows, cliente):
    result = []
    for row in rows:
        pv       = str(row.get("Punto de Venta","")).strip()
        receptor = str(row.get("Denominación Receptor","")).strip() or "(sin datos)"
        total    = parse_importe(row.get("Imp. Total","0"))
        fecha    = str(row.get("Fecha de Emisión","")).strip()
        nro      = f"{pv}-{str(row.get('Número Desde','')).strip()}"
        mes_n    = get_mes_num(fecha)
        mes_nom  = get_mes_nombre(fecha)

        juris    = cliente["jurisdicciones"][0]["cod"]
        actividad= cliente["actividad"]

        if cliente["tipo"] == "pv":
            for regla in cliente.get("reglasPV", []):
                if regla["pv"] == pv:
                    juris     = regla["juris"]
                    actividad = regla["desc"]
                    break
        else:
            receptores = cliente.get("receptores", {})
            if receptor in receptores:
                juris     = receptores[receptor]["juris"]
                actividad = receptores[receptor]["act"]

        result.append({
            "fecha": fecha, "nro": nro, "receptor": receptor,
            "total": total, "mes_n": mes_n, "mes": mes_nom,
            "pv": pv, "juris": juris, "actividad": actividad
        })
    return result

# ─── GENERACIÓN EXCEL ─────────────────────────────────────────────────────────
def generar_excel(cliente, clasificados, retenciones):
    wb = Workbook()

    # ── HOJA COMPROBANTES ─────────────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Comprobantes"

    for col, w in zip(['A','B','C','D','E','F'], [13,12,34,16,26,10]):
        ws1.column_dimensions[col].width = w

    ws1.merge_cells('A1:F1')
    c = ws1['A1']
    c.value = f"{cliente['nombre']}  —  COMPROBANTES EMITIDOS 2026"
    c.font = ft(bold=True, size=12, color='FFFFFF')
    c.fill = FILLS["header"]; c.alignment = ALIGN_C
    ws1.row_dimensions[1].height = 22

    ws1.merge_cells('A2:F2')
    c = ws1['A2']
    c.value = f"CUIT: {cliente['cuit']}  |  {cliente['actividad']}"
    c.font = ft(italic=True, size=9, color='FFFFFF')
    c.fill = FILLS["juri_h"]; c.alignment = ALIGN_C
    ws1.row_dimensions[2].height = 15

    for i, h in enumerate(['Fecha Emisión','Nº Cpte.','Denominación Receptor','Importe ($)','Jurisdicción','Mes'], 1):
        c = ws1.cell(3, i)
        c.value = h; c.font = ft(bold=True, size=8)
        c.fill = FILLS["col_hdr"]; c.alignment = ALIGN_C; c.border = thin()
    ws1.row_dimensions[3].height = 28

    for idx, row in enumerate(sorted(clasificados, key=lambda x: (x["mes_n"], x["nro"])), 4):
        fill = FILLS.get(JFILL.get(row["juris"], "grey"), FILLS["grey"])
        for j, v in enumerate([row["fecha"], row["nro"], row["receptor"], row["total"], row["juris"], row["mes"]], 1):
            c = ws1.cell(idx, j)
            c.value = v; c.fill = fill; c.border = hair(); c.font = ft(size=8)
            if j == 4: c.number_format = NUM_ARS0; c.alignment = ALIGN_R
            elif j in (1,2,6): c.alignment = ALIGN_C
            else: c.alignment = ALIGN_L
        ws1.row_dimensions[idx].height = 13

    total_row = 4 + len(clasificados) + 1
    ws1.merge_cells(f'A{total_row}:C{total_row}')
    ws1.cell(total_row,1).value = 'TOTAL GENERAL'
    ws1.cell(total_row,1).font = ft(bold=True,size=10)
    ws1.cell(total_row,1).fill = FILLS["total_f"]; ws1.cell(total_row,1).alignment = ALIGN_R
    c = ws1.cell(total_row,4)
    c.value = sum(r["total"] for r in clasificados)
    c.number_format = NUM_ARS0; c.font = ft(bold=True,size=10)
    c.fill = FILLS["total_f"]; c.border = thin(); c.alignment = ALIGN_R

    # ── HOJA CM ───────────────────────────────────────────────────────────────
    ws2 = wb.create_sheet(f"CM - {cliente['nombre'].split()[0]}")
    juris_list = cliente["jurisdicciones"]
    n_juris    = len(juris_list)

    # Anchos de columna: A-E datos + 3 cols por jurisdicción
    ws2.column_dimensions['A'].width = 10
    ws2.column_dimensions['B'].width = 30
    ws2.column_dimensions['C'].width = 12
    ws2.column_dimensions['D'].width = 14
    ws2.column_dimensions['E'].width = 4
    col_start = 6  # F
    for i in range(n_juris * 3):
        ws2.column_dimensions[get_column_letter(col_start + i)].width = 12

    # Header
    last_col = get_column_letter(col_start + n_juris * 3 - 1)
    ws2.merge_cells(f'A1:{last_col}1')
    c = ws2['A1']
    c.value = cliente['nombre']
    c.font = ft(bold=True,size=13,color='FFFFFF'); c.fill = FILLS["header"]; c.alignment = ALIGN_C
    ws2.row_dimensions[1].height = 22

    ws2.merge_cells(f'A2:{last_col}2')
    c = ws2['A2']
    c.value = 'DDJJ INGRESOS BRUTOS 2026 — CONVENIO MULTILATERAL'
    c.font = ft(bold=True,size=10,color='FFFFFF'); c.fill = FILLS["juri_h"]; c.alignment = ALIGN_C
    ws2.row_dimensions[2].height = 16

    # Coeficientes display
    ws2['E4'] = 'CÓDIGOS'; ws2['E4'].font = ft(bold=True,size=8)
    for i, j in enumerate(juris_list):
        ws2.cell(5+i, 5).value = i
        ws2.cell(5+i, 5).font = ft(size=8); ws2.cell(5+i,5).alignment = ALIGN_C
        ws2.merge_cells(f'F{5+i}:G{5+i}')
        ws2.cell(5+i, 6).value = f"{j['nombre']} — {j['cod']}"
        ws2.cell(5+i, 6).font = ft(size=8)

    # Bloques mensuales
    current_row = 9
    prev_liq_refs = None  # referencias a totales del mes anterior para saldo

    for mes_idx in range(12):
        mes_n   = mes_idx + 1
        mes_nom = MESES[mes_idx]
        mes_up  = MESES_UPPER[mes_idx]
        fecha_dt= datetime(2026, mes_n, 1)
        prev_mes= f"{mes_idx:02d}" if mes_idx > 0 else "12"
        prev_year = "2025" if mes_idx == 0 else "2026"
        prev_label = f"{prev_mes}/{prev_year}"

        # Filtrar comprobantes de este mes
        cptes_mes = [c for c in clasificados if c["mes_n"] == mes_n]

        r = current_row

        # Juri header
        for ji, j in enumerate(juris_list):
            col_b = col_start + ji * 3
            col_e = col_b + 2
            cl_b  = get_column_letter(col_b)
            cl_e  = get_column_letter(col_e)
            ws2.merge_cells(f'{cl_b}{r}:{cl_e}{r}')
            c = ws2[f'{cl_b}{r}']
            c.value = j['nombre']
            c.font  = ft(bold=True,size=9,color='1F3864')
            c.fill  = FILLS.get(JFILL.get(j['cod'],'grey'), FILLS['grey'])
            c.alignment = ALIGN_C; c.border = thin()
        for col in range(1,6):
            ws2.cell(r,col).fill = FILLS["grey"]; ws2.cell(r,col).border = thin()
        ws2.row_dimensions[r].height = 18

        # Col headers
        r += 1
        col_hdr_row = r
        base_hdrs = ['Fecha','Comprador','Nº Cpte.','$','Cod']
        for i, h in enumerate(base_hdrs, 1):
            c = ws2.cell(r,i); c.value = h; c.font = ft(bold=True,size=8)
            c.fill = FILLS["col_hdr"]; c.alignment = ALIGN_C; c.border = thin()
        for ji in range(n_juris):
            for sub_i, sub_h in enumerate(['Base imp.','Imp.','Ret.']):
                col_n = col_start + ji*3 + sub_i
                c = ws2.cell(r, col_n); c.value = sub_h; c.font = ft(bold=True,size=8)
                c.fill = FILLS["col_hdr"]; c.alignment = ALIGN_C; c.border = thin()
        ws2.row_dimensions[r].height = 28

        # Sect ALQUILERES / actividad
        r += 1
        sect_row = r
        ws2.merge_cells(f'B{r}:{last_col}{r}')
        ws2.cell(r,2).value = cliente['actividad'].upper()
        ws2.cell(r,2).font  = ft(bold=True,size=9,color='1F3864')
        ws2.cell(r,2).fill  = FILLS["sect"]; ws2.cell(r,2).alignment = ALIGN_L
        ws2.cell(r,1).fill  = FILLS["sect"]
        ws2.row_dimensions[r].height = 13

        # Filas de comprobantes
        first_cpte_row = r + 1
        if cptes_mes:
            for cpte in sorted(cptes_mes, key=lambda x: x["nro"]):
                r += 1
                ws2.cell(r,1).value = fecha_dt; ws2.cell(r,1).number_format='DD/MM/YYYY'
                ws2.cell(r,1).font=ft(size=8); ws2.cell(r,1).alignment=ALIGN_C
                ws2.cell(r,2).value = cpte["receptor"]
                ws2.cell(r,2).font=ft(size=8); ws2.cell(r,2).alignment=ALIGN_L
                ws2.cell(r,3).value = cpte["nro"]
                ws2.cell(r,3).font=ft(size=8); ws2.cell(r,3).alignment=ALIGN_C
                ws2.cell(r,4).value = cpte["total"]
                ws2.cell(r,4).number_format=NUM_ARS0; ws2.cell(r,4).font=ft(size=8); ws2.cell(r,4).alignment=ALIGN_R
                ws2.cell(r,5).value = 0; ws2.cell(r,5).font=ft(size=8); ws2.cell(r,5).alignment=ALIGN_C
                fill = FILLS.get(JFILL.get(cpte["juris"],"grey"), FILLS["grey"])
                ws2.cell(r,1).fill=fill; ws2.cell(r,2).fill=fill
                for col in range(1, col_start + n_juris*3):
                    ws2.cell(r,col).border = hair()
                ws2.row_dimensions[r].height = 13
        else:
            # Fila vacía
            r += 1
            ws2.cell(r,1).value = fecha_dt; ws2.cell(r,1).number_format='DD/MM/YYYY'
            ws2.cell(r,1).font=ft(size=8); ws2.cell(r,1).alignment=ALIGN_C
            ws2.cell(r,4).value=0; ws2.cell(r,4).number_format=NUM_ARS0; ws2.cell(r,4).alignment=ALIGN_R
            for col in range(1, col_start + n_juris*3):
                ws2.cell(r,col).border = hair()
            ws2.row_dimensions[r].height = 13
        last_cpte_row = r

        # SIRCREB row
        r += 1
        ws2.cell(r,2).value='SIRCREB'; ws2.cell(r,2).font=ft(italic=True,size=8,color='808080')
        for ji in range(n_juris):
            ws2.cell(r, col_start+ji*3+2).value = 0
        for col in range(1, col_start + n_juris*3): ws2.cell(r,col).border = hair()
        ws2.row_dimensions[r].height = 11
        sircreb_row = r

        # AJUSTES row
        r += 1
        ws2.cell(r,2).value='AJUSTE BASE IMPONIBLE'; ws2.cell(r,2).font=ft(italic=True,size=8,color='808080')
        for col in range(1, col_start + n_juris*3): ws2.cell(r,col).border = hair()
        ws2.row_dimensions[r].height = 11
        ajuste_row = r

        # Total actividad
        r += 1
        tot_act_row = r
        ws2.cell(r,2).value=f'Total {mes_nom}'; ws2.cell(r,2).font=ft(bold=True,size=9)
        ws2.cell(r,2).fill=FILLS["subtot"]
        # D = SUM de todas las filas
        ws2.cell(r,4).value=f'=SUM(D{first_cpte_row}:D{ajuste_row})'
        ws2.cell(r,4).number_format=NUM_ARS0; ws2.cell(r,4).font=ft(bold=True)
        ws2.cell(r,4).fill=FILLS["subtot"]; ws2.cell(r,4).alignment=ALIGN_R

        # Fórmulas base imp + impuesto por jurisdicción (en primera fila de comprobantes)
        total_fact = sum(c["total"] for c in cptes_mes)
        for ji, j in enumerate(juris_list):
            col_base = col_start + ji*3
            col_imp  = col_base + 1
            col_ret  = col_base + 2
            cl_base  = get_column_letter(col_base)
            cl_imp   = get_column_letter(col_imp)

            # En primera fila cpte: base = D_total * coef
            ws2.cell(first_cpte_row, col_base).value  = f'=+D{tot_act_row}*{j["coef"]}'
            ws2.cell(first_cpte_row, col_imp).value   = f'=+{cl_base}{first_cpte_row}*{j["alic"]}'
            for col in [col_base, col_imp]:
                ws2.cell(first_cpte_row,col).number_format=NUM_ARS
                ws2.cell(first_cpte_row,col).font=ft(size=8)
                ws2.cell(first_cpte_row,col).alignment=ALIGN_R

            # SUM en tot_act_row
            for sub_col in [col_base, col_imp, col_ret]:
                cl = get_column_letter(sub_col)
                ws2.cell(tot_act_row,sub_col).value=f'=SUM({cl}{first_cpte_row}:{cl}{ajuste_row})'
                ws2.cell(tot_act_row,sub_col).number_format=NUM_ARS
                ws2.cell(tot_act_row,sub_col).font=ft(bold=True,size=9,color='1F497D')
                ws2.cell(tot_act_row,sub_col).fill=FILLS["subtot"]
                ws2.cell(tot_act_row,sub_col).alignment=ALIGN_R

        for col in range(1, col_start+n_juris*3): ws2.cell(tot_act_row,col).border = thin()
        ws2.row_dimensions[tot_act_row].height = 15

        # LIQUIDACIÓN
        r += 1
        # Juri codes
        for ji, j in enumerate(juris_list):
            col_b = col_start + ji*3
            col_e = col_b+2
            ws2.merge_cells(f'{get_column_letter(col_b)}{r}:{get_column_letter(col_e)}{r}')
            c = ws2.cell(r, col_b)
            c.value = f'{j["cod"]} — {j["nombre"]}'
            c.font  = ft(bold=True,size=9,color='1F3864')
            c.fill  = FILLS.get(JFILL.get(j['cod'],'grey'), FILLS['grey'])
            c.alignment = ALIGN_C; c.border = thin()
        ws2.row_dimensions[r].height = 16
        liq_juri_row = r

        # Posición
        r += 1
        posicion_row = r
        for ji, j in enumerate(juris_list):
            col_b = col_start + ji*3
            col_i = col_b+1
            col_r = col_b+2
            ws2.merge_cells(f'{get_column_letter(col_b)}{r}:{get_column_letter(col_i)}{r}')
            ws2.cell(r,col_b).value = f'Posición {mes_n:02d}/2026'
            ws2.cell(r,col_b).font  = ft(size=8); ws2.cell(r,col_b).alignment=ALIGN_L; ws2.cell(r,col_b).border=thin()
            cl_imp = get_column_letter(col_start+ji*3+1)
            cl_ret = get_column_letter(col_start+ji*3+2)
            ws2.cell(r,col_r).value = f'=+{cl_imp}{tot_act_row}-{cl_ret}{tot_act_row}'
            ws2.cell(r,col_r).number_format=NUM_ARS
            ws2.cell(r,col_r).font=ft(bold=True,size=9,color='C00000')
            ws2.cell(r,col_r).alignment=ALIGN_R; ws2.cell(r,col_r).fill=FILLS["liquid"]; ws2.cell(r,col_r).border=thin()
        ws2.row_dimensions[r].height = 14

        # Saldo a Favor
        r += 1
        saldo_row = r
        for ji, j in enumerate(juris_list):
            col_b = col_start + ji*3
            col_i = col_b+1
            col_r = col_b+2
            ws2.merge_cells(f'{get_column_letter(col_b)}{r}:{get_column_letter(col_i)}{r}')
            ws2.cell(r,col_b).value = f'Saldo a Favor {prev_label}'
            ws2.cell(r,col_b).font  = ft(size=8); ws2.cell(r,col_b).alignment=ALIGN_L; ws2.cell(r,col_b).border=thin()
            if prev_liq_refs and j["cod"] in prev_liq_refs:
                ws2.cell(r,col_r).value = f'=IF({prev_liq_refs[j["cod"]]}<0,ABS({prev_liq_refs[j["cod"]]}),0)'
            else:
                saldo_ini = abs(j.get("saldo_ini", 0))
                ws2.cell(r,col_r).value = saldo_ini
            ws2.cell(r,col_r).number_format=NUM_ARS; ws2.cell(r,col_r).font=ft(size=8)
            ws2.cell(r,col_r).alignment=ALIGN_R; ws2.cell(r,col_r).border=thin()
        ws2.row_dimensions[r].height = 14

        # Pagos
        r += 1
        pagos_row = r
        for ji, j in enumerate(juris_list):
            col_b = col_start + ji*3
            col_i = col_b+1
            col_r = col_b+2
            ws2.merge_cells(f'{get_column_letter(col_b)}{r}:{get_column_letter(col_i)}{r}')
            ws2.cell(r,col_b).value = 'Pagos'
            ws2.cell(r,col_b).font  = ft(size=8); ws2.cell(r,col_b).alignment=ALIGN_L; ws2.cell(r,col_b).border=thin()
            ws2.cell(r,col_r).value = retenciones.get(j["cod"], 0)
            ws2.cell(r,col_r).number_format=NUM_ARS; ws2.cell(r,col_r).font=ft(size=8)
            ws2.cell(r,col_r).alignment=ALIGN_R; ws2.cell(r,col_r).border=thin()
        ws2.row_dimensions[r].height = 14

        # Total mes
        r += 1
        total_mes_row = r
        liq_refs_este_mes = {}
        for ji, j in enumerate(juris_list):
            col_b = col_start + ji*3
            col_i = col_b+1
            col_r = col_b+2
            ws2.merge_cells(f'{get_column_letter(col_b)}{r}:{get_column_letter(col_i)}{r}')
            ws2.cell(r,col_b).value = f'Total {mes_n:02d}/2026'
            ws2.cell(r,col_b).font  = ft(bold=True,size=9)
            ws2.cell(r,col_b).fill  = FILLS["total_f"]; ws2.cell(r,col_b).alignment=ALIGN_L; ws2.cell(r,col_b).border=thin()
            cl_r = get_column_letter(col_r)
            ws2.cell(r,col_r).value = f'=SUM({cl_r}{posicion_row}:{cl_r}{pagos_row})'
            ws2.cell(r,col_r).number_format=NUM_ARS
            ws2.cell(r,col_r).font=ft(bold=True,size=10,color='C00000')
            ws2.cell(r,col_r).alignment=ALIGN_R; ws2.cell(r,col_r).fill=FILLS["total_f"]; ws2.cell(r,col_r).border=thin()
            liq_refs_este_mes[j["cod"]] = f'{cl_r}{r}'
        ws2.row_dimensions[r].height = 18

        prev_liq_refs = liq_refs_este_mes

        # Spacer
        r += 1; ws2.row_dimensions[r].height = 8
        current_row = r + 1

    # Guardar en buffer
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


# ─── ENDPOINTS ────────────────────────────────────────────────────────────────
@app.route('/health', methods=['GET'])
def health():
    return jsonify({"status": "ok", "service": "CM Liquidaciones API"})


@app.route('/generar-excel', methods=['POST'])
def generar():
    try:
        # Obtener CSV
        if 'csv' not in request.files:
            return jsonify({"error": "Falta el archivo CSV"}), 400
        csv_file = request.files['csv']

        # Obtener config cliente
        cliente_json = request.form.get('cliente')
        if not cliente_json:
            return jsonify({"error": "Falta la configuración del cliente"}), 400

        import json
        cliente = json.loads(cliente_json)

        # Obtener retenciones
        retenciones_json = request.form.get('retenciones', '{}')
        retenciones = json.loads(retenciones_json)
        retenciones = {k: float(v) for k, v in retenciones.items()}

        # Procesar
        rows = parse_csv(csv_file.read())
        clasificados = clasificar(rows, cliente)
        excel_buffer = generar_excel(cliente, clasificados, retenciones)

        nombre_archivo = f"CM_{cliente['nombre'].split()[0]}_{datetime.now().strftime('%Y%m')}.xlsx"

        return send_file(
            excel_buffer,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=nombre_archivo
        )

    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5000)
