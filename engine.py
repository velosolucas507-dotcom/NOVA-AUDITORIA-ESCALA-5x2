import re, unicodedata, calendar
from collections import Counter
from datetime import date, datetime
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak

APP_VERSION = "0.2.0"
SHEET_NAME = "Escala 5x2"
# Layout verificado nos arquivos-modelo: E:L é a transição; N:T, V:AB, AD:AJ, AL:AR são semanas.
TRANSITION_COLS = list(range(5, 13))
WEEK_GROUPS = [list(range(14, 21)), list(range(22, 29)), list(range(30, 37)), list(range(38, 45))]
WEEK_LABELS = ["14–20/12/2026", "21–27/12/2026", "28/12/2026–03/01/2027", "04–10/01/2027"]
DAYS = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo"]


def norm(value):
    s = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode("ascii").lower()
    return re.sub(r"\s+", " ", s).strip()


def text(value):
    return str(value).strip() if value is not None else ""


def parse_date_header(value, default_year=2026):
    raw = text(value).replace("\n", " ")
    match = re.search(r"(\d{1,2})/(\d{1,2})", raw)
    if not match:
        return None, False
    day, month = map(int, match.groups())
    year = default_year if month >= 12 else default_year + 1 if month <= 2 else default_year
    try:
        return date(year, month, day), "fechad" in norm(raw)
    except ValueError:
        return None, False


def parse_minutes(value):
    if value is None:
        return None
    if isinstance(value, (int, float)) and 0 <= value < 1:
        return round(float(value) * 24 * 60)
    raw = text(value).lower().replace("h", ":")
    m = re.fullmatch(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", raw)
    if m:
        h, minute = int(m.group(1)), int(m.group(2))
        seconds = int(m.group(3) or 0)
        if h < 24 and minute < 60 and seconds < 60:
            return h * 60 + minute
    return None


def is_yellow(cell):
    fill = cell.fill
    if not fill or not fill.fill_type:
        return False
    color = fill.fgColor
    return color.type == "rgb" and bool(color.rgb) and color.rgb[-6:].upper() == "FFFF00"


def kind(value):
    raw = text(value)
    n = norm(raw)
    if not raw:
        return "VAZIO"
    if "ferias" in n:
        return "FERIAS"
    if n in {"folga", "f"}:
        return "FOLGA"
    if "fechad0" in n:
        return "OUTRO"
    if "fechado" in n:
        return "FECHADO"
    if n in {"trabalhando", "trabalho"}:
        return "TRABALHO_SEM_HORAS"
    if parse_minutes(value) is not None:
        return "JORNADA"
    return "OUTRO"


def cell_ref(col, row):
    return f"{get_column_letter(col)}{row}"


def add_issue(issues, severity, row, employee, period, refs, rule, description, recommendation):
    if isinstance(refs, str):
        refs = [x.strip() for x in refs.split(",") if x.strip()]
    refs = list(dict.fromkeys(refs))
    key = (severity, row, str(period), tuple(refs), rule)
    if any(item["_key"] == key for item in issues):
        return
    issues.append({
        "_key": key, "classification": severity, "branch": "", "employee": employee,
        "row": row, "period": str(period), "cells": ", ".join(refs), "rule": rule,
        "description": description, "recommendation": recommendation, "status": "Pendente"
    })


def identify_employees(ws):
    result = []
    for row in range(7, ws.max_row + 1):
        code, name = ws.cell(row, 1).value, ws.cell(row, 2).value
        if isinstance(code, (int, float)) and text(name):
            result.append(row)
    return result


def date_columns(ws):
    result = {}
    for col in TRANSITION_COLS + [c for g in WEEK_GROUPS for c in g]:
        dt, closed = parse_date_header(ws.cell(6, col).value)
        if dt:
            result[col] = {"date": dt, "closed": closed, "header": text(ws.cell(6, col).value)}
    return result


def employee_fixed_weekday(ws, row):
    # A primeira semana 5x2 (14–20/12) é a linha de base do dia fixo.
    # As semanas seguintes são comparadas a esse dia; isso também resolve empates 2x2.
    baseline = []
    for offset, col in enumerate(WEEK_GROUPS[0]):
        c = ws.cell(row, col)
        if is_yellow(c) and kind(c.value) == "FOLGA":
            baseline.append(offset)
    if baseline:
        return baseline[0], baseline
    # Se a primeira semana não tiver marcação amarela, usa o padrão predominante
    # das demais semanas apenas como fallback; a falta de baseline é sinalizada.
    marked = []
    for group in WEEK_GROUPS[1:]:
        for offset, col in enumerate(group):
            c = ws.cell(row, col)
            if is_yellow(c) and kind(c.value) == "FOLGA":
                marked.append(offset)
    if not marked:
        return None, marked
    counts = Counter(marked)
    ranked = counts.most_common()
    if len(ranked) > 1 and ranked[0][1] == ranked[1][1]:
        return None, marked
    return ranked[0][0], marked


def extract_branch(ws):
    title = text(ws["A1"].value)
    m = re.search(r"LOJA\s+\d+\s*\(([^)]+)\)", title, re.I)
    return m.group(1).strip() if m else "Não identificada"


def audit_file(file_bytes, weekly_limit=42, max_consecutive=5, transition_limit=6,
               sunday_hours=6, apprentice_daily=4, extra_closed_dates=None):
    wb = load_workbook(BytesIO(file_bytes))
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"A aba '{SHEET_NAME}' não foi encontrada. Envie o modelo padrão.")
    ws = wb[SHEET_NAME]
    employees = identify_employees(ws)
    if not employees:
        raise ValueError("Não foram identificados colaboradores nas colunas A e B.")
    dates = date_columns(ws)
    if len(dates) < 28:
        raise ValueError("Não foi possível reconhecer as datas dos quatro blocos semanais.")
    branch = extract_branch(ws)
    extra_closed_dates = extra_closed_dates or set()
    issues = []
    correct_checks = Counter()
    transition_working_sundays = 0
    vacation_employees = set()

    for row in employees:
        employee = text(ws.cell(row, 2).value)
        role_data = " ".join(norm(ws.cell(row, c).value) for c in (2, 3, 4))
        apprentice = "aprendiz" in role_data
        fixed_day, marked_days = employee_fixed_weekday(ws, row)

        # 1) Transição da escala anterior (06 a 13/12): limite próprio de até 6 dias.
        transition_values = []
        for col in TRANSITION_COLS:
            meta = dates.get(col)
            if not meta:
                continue
            value = ws.cell(row, col).value
            transition_values.append((col, meta["date"], kind(value), value))
        sunday_transition = next((x for x in transition_values if x[1] == date(2026, 12, 13)), None)
        if sunday_transition and sunday_transition[2] in {"TRABALHO_SEM_HORAS", "JORNADA"}:
            transition_working_sundays += 1
            prior_off = [x for x in transition_values if x[1] < date(2026, 12, 13) and x[2] == "FOLGA"]
            if prior_off:
                last_off = max(prior_off, key=lambda x: x[1])
                consecutive = (date(2026, 12, 13) - last_off[1]).days
                if consecutive > transition_limit:
                    add_issue(issues, "ERRO", row, employee, "Transição 06–13/12/2026",
                              [cell_ref(sunday_transition[0], row)], "Transição 6x1",
                              f"Foram identificados {consecutive} dias consecutivos desde a última folga, acima do limite de {transition_limit}.",
                              "Revisar a folga da escala anterior e a passagem para o 5x2.")
                else:
                    correct_checks["Transição 6x1"] += 1
            else:
                add_issue(issues, "ATENÇÃO", row, employee, "Transição 06–13/12/2026",
                          [cell_ref(sunday_transition[0], row)], "Transição 6x1",
                          "Domingo 13/12 está marcado como trabalhado, mas não foi localizada folga anterior em 06–12/12.",
                          "Conferir a escala anterior e confirmar a última folga semanal.")

        # 2) Integridade de dados apenas nas quatro semanas 5x2.
        for group in WEEK_GROUPS:
            for col in group:
                meta = dates.get(col)
                if not meta:
                    continue
                c = ws.cell(row, col)
                k = kind(c.value)
                is_closed = meta["closed"] or meta["date"] in extra_closed_dates
                if is_closed:
                    if k in {"JORNADA", "TRABALHO_SEM_HORAS"}:
                        add_issue(issues, "ERRO", row, employee, meta["date"].strftime("%d/%m/%Y"),
                                  [c.coordinate], "Feriado / loja fechada",
                                  f"Consta lançamento de trabalho ({text(c.value)}) em dia de loja fechada.",
                                  "Substituir por FECHADO ou justificar formalmente; preservar eventual folga fixa amarela.")
                    continue
                if k == "FERIAS":
                    vacation_employees.add(employee)
                if k == "VAZIO":
                    add_issue(issues, "ATENÇÃO", row, employee, meta["date"].strftime("%d/%m/%Y"),
                              [c.coordinate], "Preenchimento",
                              "Há célula vazia em dia normal do período 5x2.",
                              "Confirmar se deveria constar jornada, folga, férias ou outra ocorrência.")
                elif k == "OUTRO":
                    add_issue(issues, "ATENÇÃO", row, employee, meta["date"].strftime("%d/%m/%Y"),
                              [c.coordinate], "Integridade do lançamento",
                              f"Texto ou valor não reconhecido: '{text(c.value)}'.",
                              "Padronizar o lançamento ou confirmar sua natureza. Verificar possíveis erros como FECHAD0.")

        # 3) Folga fixa: comparar o dia amarelo de cada semana com o padrão predominante.
        if fixed_day is None and marked_days:
            add_issue(issues, "ATENÇÃO", row, employee, "Ciclo 5x2", [], "Folga fixa",
                      "Não foi possível determinar um único dia predominante para a folga fixa (marcação amarela).",
                      "Conferir manualmente o padrão da folga fixa antes de validar as semanas.")
        elif fixed_day is not None:
            for week_index, group in enumerate(WEEK_GROUPS):
                yellow_cells = []
                for offset, col in enumerate(group):
                    c = ws.cell(row, col)
                    if is_yellow(c) and kind(c.value) == "FOLGA":
                        yellow_cells.append((offset, c.coordinate))
                for offset, ref in yellow_cells:
                    if offset != fixed_day:
                        add_issue(issues, "ERRO", row, employee, WEEK_LABELS[week_index], [ref], "Folga fixa alterada",
                                  f"Folga fixa predominante: {DAYS[fixed_day]}; registrada como {DAYS[offset]}.",
                                  f"Restabelecer a folga fixa em {DAYS[fixed_day]} na semana indicada; reavaliar a folga variável sem alterar a escala automaticamente.")
            # 4) Folga variável antes da fixa.
            for week_index, group in enumerate(WEEK_GROUPS):
                for offset, col in enumerate(group):
                    c = ws.cell(row, col)
                    if kind(c.value) == "FOLGA" and not is_yellow(c) and offset < fixed_day:
                        add_issue(issues, "ERRO", row, employee, WEEK_LABELS[week_index], [c.coordinate], "Folga variável antes da fixa",
                                  f"Folga variável ocorre antes da folga fixa ({DAYS[fixed_day]}).",
                                  "Reposicionar a folga variável para depois da folga fixa, evitando sequência de 6 dias na semana seguinte.")

        # 5) Sequência de trabalho ao longo do ciclo inteiro; fechamento e folga quebram a sequência.
        cycle = []
        for group in WEEK_GROUPS:
            for col in group:
                meta = dates[col]
                c = ws.cell(row, col)
                closed = meta["closed"] or meta["date"] in extra_closed_dates
                k = kind(c.value)
                worked = (not closed) and k in {"JORNADA", "TRABALHO_SEM_HORAS"}
                cycle.append((meta["date"], col, worked, closed, k))
        run = []
        for item in cycle:
            if item[2]:
                run.append(item)
            else:
                if len(run) > max_consecutive:
                    first, last = run[0], run[-1]
                    refs = [cell_ref(x[1], row) for x in run]
                    add_issue(issues, "ERRO", row, employee,
                              f"{first[0].strftime('%d/%m')} a {last[0].strftime('%d/%m/%Y')}", refs,
                              "Mais de 5 dias consecutivos",
                              f"{len(run)} dias consecutivos de trabalho.",
                              f"Inserir/ajustar uma folga para limitar a sequência a no máximo {max_consecutive} dias.")
                run = []
        if len(run) > max_consecutive:
            first, last = run[0], run[-1]
            refs = [cell_ref(x[1], row) for x in run]
            add_issue(issues, "ERRO", row, employee,
                      f"{first[0].strftime('%d/%m')} a {last[0].strftime('%d/%m/%Y')}", refs,
                      "Mais de 5 dias consecutivos",
                      f"{len(run)} dias consecutivos de trabalho.",
                      f"Inserir/ajustar uma folga para limitar a sequência a no máximo {max_consecutive} dias.")

        # 6) Jornada semanal e compensação de domingo.
        for week_index, group in enumerate(WEEK_GROUPS):
            week_dates = [dates[col] for col in group if col in dates]
            if not week_dates:
                continue
            total_minutes = 0
            for col in group:
                meta = dates[col]
                c = ws.cell(row, col)
                k = kind(c.value)
                if meta["closed"] or meta["date"] in extra_closed_dates:
                    continue
                if k == "JORNADA":
                    mins = parse_minutes(c.value)
                    if mins is not None:
                        total_minutes += mins
                elif k == "TRABALHO_SEM_HORAS" and meta["date"].weekday() == 6:
                    total_minutes += int(sunday_hours * 60)
                elif k == "TRABALHO_SEM_HORAS":
                    add_issue(issues, "ATENÇÃO", row, employee, meta["date"].strftime("%d/%m/%Y"),
                              [c.coordinate], "Jornada sem duração",
                              "Dia marcado como TRABALHANDO sem duração informada.",
                              "Confirmar a jornada efetivamente cumprida para calcular o total semanal.")
            if total_minutes > int(weekly_limit * 60):
                refs = [cell_ref(col, row) for col in group if kind(ws.cell(row, col).value) in {"JORNADA", "TRABALHO_SEM_HORAS"}]
                add_issue(issues, "ERRO", row, employee, WEEK_LABELS[week_index], refs, "Limite semanal de horas",
                          f"Total calculado: {total_minutes/60:.2f} horas na semana; limite configurado: {weekly_limit} horas.",
                          f"Reorganizar jornadas/folgas para não ultrapassar {weekly_limit} horas semanais.")
            else:
                correct_checks["Limite semanal"] += 1

            # Aprendiz: regra específica fica em ATENÇÃO, não se presume autorização/contrato.
            if apprentice:
                for col in group:
                    c = ws.cell(row, col)
                    mins = parse_minutes(c.value)
                    if mins is not None and mins > apprentice_daily * 60:
                        add_issue(issues, "ATENÇÃO", row, employee, dates[col]["date"].strftime("%d/%m/%Y"),
                                  [c.coordinate], "Jornada de aprendiz",
                                  f"Jornada de {mins/60:.2f}h acima da referência diária de {apprentice_daily}h.",
                                  "Conferir contrato de aprendizagem, modalidade e regra específica aplicável.")

            sunday_col = group[-1]
            sunday_meta = dates.get(sunday_col)
            sunday_cell = ws.cell(row, sunday_col)
            if sunday_meta and kind(sunday_cell.value) == "TRABALHO_SEM_HORAS":
                closed_cols = [col for col in group if dates[col]["closed"] or dates[col]["date"] in extra_closed_dates]
                fixed_holiday = fixed_day is not None and any((col - group[0]) == fixed_day for col in closed_cols)
                expected_848 = 4 if (not closed_cols or fixed_holiday) else 3
                got_848 = sum(1 for col in group if parse_minutes(ws.cell(row, col).value) == 8 * 60 + 48)
                if got_848 < expected_848:
                    add_issue(issues, "ERRO", row, employee, f"Domingo {sunday_meta['date'].strftime('%d/%m/%Y')}",
                              [cell_ref(sunday_col, row)], "Compensação do domingo",
                              f"Foram identificadas {got_848} jornadas de 08:48; referência necessária: {expected_848}.",
                              "Ajustar as jornadas compensadas para cumprir a composição aplicável ao domingo trabalhado e respeitar o limite semanal de 42h.")
                else:
                    correct_checks["Compensação dominical"] += 1

    # Construção do Excel final: preserva valores e estilos, destaca somente células apontadas.
    audit_sheet_name = "AUDITORIA - CORREÇÕES"
    if audit_sheet_name in wb.sheetnames:
        del wb[audit_sheet_name]
    audit = wb.create_sheet(audit_sheet_name)
    audit.sheet_view.showGridLines = False
    audit.merge_cells("A1:J1")
    audit["A1"] = f"AUDITORIA DA ESCALA 5X2 — {branch.upper()}"
    audit["A1"].font = Font(bold=True, color="FFFFFF", size=16)
    audit["A1"].fill = PatternFill("solid", fgColor="17365D")
    audit["A1"].alignment = Alignment(vertical="center")
    audit.row_dimensions[1].height = 30
    audit.merge_cells("A2:J2")
    audit["A2"] = f"Colaboradores analisados: {len(employees)} | Período: 06/12/2026 a 10/01/2027 | Auditor 5x2 v{APP_VERSION}"
    audit["A2"].font = Font(italic=True, color="666666")
    audit["A4"] = "RESUMO DA AUDITORIA"
    audit["A4"].font = Font(bold=True, color="FFFFFF")
    audit["A4"].fill = PatternFill("solid", fgColor="2563EB")
    counts = Counter(x["classification"] for x in issues)
    summary = [
        ("Colaboradores analisados", len(employees), "CORRETO"),
        ("Folga fixa alterada", counts_by_rule(issues, "Folga fixa alterada"), "ERRO"),
        ("Mais de 5 dias consecutivos", counts_by_rule(issues, "Mais de 5 dias consecutivos"), "ERRO"),
        ("Limite semanal excedido", counts_by_rule(issues, "Limite semanal de horas"), "ERRO"),
        ("Folga variável antes da fixa", counts_by_rule(issues, "Folga variável antes da fixa"), "ERRO"),
        ("Compensação dominical insuficiente", counts_by_rule(issues, "Compensação do domingo"), "ERRO"),
        ("Jornada em dia fechado", counts_by_rule(issues, "Feriado / loja fechada"), "ERRO"),
        ("Células vazias / integridade", counts_by_rule(issues, "Preenchimento") + counts_by_rule(issues, "Integridade do lançamento"), "ATENÇÃO"),
        ("Transição 6x1 — domingos trabalhados", transition_working_sundays, "CORRETO"),
        ("Colaboradores com férias identificadas", len(vacation_employees), "NÃO APLICÁVEL"),
        ("Total de erros", counts["ERRO"], "ERRO"),
        ("Total de atenções", counts["ATENÇÃO"], "ATENÇÃO"),
    ]
    for r, (label, value, status) in enumerate(summary, 5):
        audit.cell(r, 1, label)
        audit.cell(r, 2, value)
        audit.cell(r, 3, status)
        audit.cell(r, 3).font = Font(bold=True)
        audit.cell(r, 3).fill = PatternFill("solid", fgColor={"ERRO":"FEE2E2", "ATENÇÃO":"FEF3C7", "CORRETO":"DCFCE7", "NÃO APLICÁVEL":"E5E7EB"}[status])
    detail_start = 19
    audit.merge_cells(start_row=detail_start-1, start_column=1, end_row=detail_start-1, end_column=10)
    audit.cell(detail_start-1, 1, "DETALHAMENTO DOS PONTOS DE AUDITORIA")
    audit.cell(detail_start-1, 1).font = Font(bold=True, color="FFFFFF")
    audit.cell(detail_start-1, 1).fill = PatternFill("solid", fgColor="2563EB")
    headers = ["Classificação", "Filial", "Colaborador", "Linha original", "Período / data", "Célula(s)", "Regra", "Descrição do problema", "Correção recomendada", "Situação"]
    for col, heading in enumerate(headers, 1):
        c = audit.cell(detail_start, col, heading)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="334155")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    audit.row_dimensions[detail_start].height = 32
    for idx, issue in enumerate(sorted(issues, key=lambda x: (x["row"], x["period"], x["rule"])), detail_start + 1):
        vals = [issue["classification"], branch, issue["employee"], issue["row"], issue["period"], issue["cells"], issue["rule"], issue["description"], issue["recommendation"], issue["status"]]
        for col, val in enumerate(vals, 1):
            c = audit.cell(idx, col, val)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        color = "FEE2E2" if issue["classification"] == "ERRO" else "FEF3C7"
        audit.cell(idx, 1).fill = PatternFill("solid", fgColor=color)
        audit.cell(idx, 1).font = Font(bold=True)
        # Marca células originais sem alterar seu conteúdo.
        for ref in re.findall(r"[A-Z]{1,3}\d+", issue["cells"]):
            target = ws[ref]
            target.fill = PatternFill("solid", fgColor="FCA5A5" if issue["classification"] == "ERRO" else "FDE68A")
            target.comment = Comment(f"{issue['classification']} — {issue['rule']}\n{issue['description']}\nSugestão: {issue['recommendation']}", "Auditor 5x2")
    widths = [16, 19, 30, 14, 22, 22, 30, 58, 62, 18]
    for col, width in enumerate(widths, 1):
        audit.column_dimensions[get_column_letter(col)].width = width
    audit.freeze_panes = f"A{detail_start+1}"
    audit.auto_filter.ref = f"A{detail_start}:J{max(detail_start, detail_start+len(issues))}"
    audit.sheet_properties.pageSetUpPr.fitToPage = True
    audit.page_setup.fitToWidth = 1
    audit.page_setup.fitToHeight = 0
    out = BytesIO()
    wb.save(out)
    return out.getvalue(), issues, {"employees": len(employees), "branch": branch, "transition_sundays": transition_working_sundays, "vacation_employees": sorted(vacation_employees), "correct_checks": dict(correct_checks)}


def counts_by_rule(issues, rule):
    return sum(1 for x in issues if x["rule"] == rule)


def make_pdf_report(issues, meta, source_name):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), rightMargin=12*mm, leftMargin=12*mm, topMargin=12*mm, bottomMargin=12*mm)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="SmallCell", parent=styles["BodyText"], fontSize=7, leading=8))
    story = [Paragraph("AUDITOR 5x2 — RELATÓRIO DE AUDITORIA", styles["Title"]),
             Paragraph(f"Arquivo: {source_name} | Filial: {meta['branch']} | Colaboradores: {meta['employees']}", styles["Normal"]), Spacer(1, 5*mm)]
    counts = Counter(x["classification"] for x in issues)
    story.append(Paragraph(f"Resultado: {counts['ERRO']} erros e {counts['ATENÇÃO']} pontos de atenção.", styles["Heading2"]))
    story.append(Paragraph("A planilha original foi preservada. As recomendações não alteram automaticamente jornadas ou folgas. Itens legais e convencionais exigem validação conforme contrato, categoria e instrumentos coletivos aplicáveis.", styles["BodyText"]))
    story.append(Spacer(1, 4*mm))
    data = [["Classificação", "Colaborador", "Linha", "Período", "Células", "Regra", "Achado", "Correção recomendada"]]
    for x in issues:
        data.append([x["classification"], x["employee"], str(x["row"]), x["period"], x["cells"], x["rule"], x["description"], x["recommendation"]])
    wrapped = [[Paragraph(str(v), styles["SmallCell"]) for v in row] for row in data]
    table = Table(wrapped, repeatRows=1, colWidths=[22*mm, 34*mm, 12*mm, 25*mm, 25*mm, 34*mm, 55*mm, 65*mm])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#17365D")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("GRID", (0,0), (-1,-1), 0.3, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("LEFTPADDING", (0,0), (-1,-1), 4), ("RIGHTPADDING", (0,0), (-1,-1), 4),
        ("TOPPADDING", (0,0), (-1,-1), 4), ("BOTTOMPADDING", (0,0), (-1,-1), 4),
    ]))
    for row_idx, x in enumerate(issues, 1):
        bg = colors.HexColor("#FEE2E2") if x["classification"] == "ERRO" else colors.HexColor("#FEF3C7")
        table.setStyle(TableStyle([("BACKGROUND", (0,row_idx), (0,row_idx), bg)]))
    story.append(table)
    doc.build(story)
    return buffer.getvalue()


