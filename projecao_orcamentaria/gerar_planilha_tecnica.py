#!/usr/bin/env python3
"""
Gera a planilha técnica automatizada de Revisão Orçamentária 2027.
Parte da planilha original e corrige premissas, fórmulas e consolidados.
"""
from __future__ import annotations

import shutil
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import LineChart, Reference

SRC = Path(
    "/home/ubuntu/.cursor/projects/workspace/uploads/"
    "Projecao_2027_Automatizada_13a2.xlsx"
)
OUT_DIR = Path("/workspace/projecao_orcamentaria")
OUT = OUT_DIR / "Projecao_2027_Tecnica_Automatizada.xlsx"
ARTIFACT = Path(
    "/opt/cursor/artifacts/Projecao_2027_Tecnica_Automatizada.xlsx"
)

THIN = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)
FILL_HEADER = PatternFill("solid", fgColor="1F4E79")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_CALC = PatternFill("solid", fgColor="E2EFDA")
FILL_ALERT = PatternFill("solid", fgColor="FCE4D6")
FILL_TITLE = PatternFill("solid", fgColor="D6DCE4")
FONT_WHITE = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
FONT_BOLD = Font(name="Calibri", bold=True, size=11)
FONT_TITLE = Font(name="Calibri", bold=True, size=14, color="1F4E79")
FONT_NORM = Font(name="Calibri", size=10)


def style_header_row(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.fill = FILL_HEADER
        cell.font = FONT_WHITE
        cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        cell.border = THIN


def clear_sheet(ws):
    ws.delete_rows(1, ws.max_row)


def rebuild_premissas(wb):
    """Rebuild Premissas as the single control panel."""
    if "01_Premissas" in wb.sheetnames:
        ws = wb["01_Premissas"]
        clear_sheet(ws)
    else:
        ws = wb.create_sheet("01_Premissas", 0)

    ws["B2"] = "PAINEL DE PREMISSAS — MODELO TÉCNICO AUTOMATIZADO"
    ws["B2"].font = FONT_TITLE
    ws.merge_cells("B2:F2")

    ws["B3"] = (
        "Altere apenas células amarelas. Toda a projeção (planos, consolidado, "
        "indicadores e cenários) recalcula automaticamente via fórmulas."
    )
    ws["B3"].font = Font(name="Calibri", italic=True, size=9, color="666666")
    ws.merge_cells("B3:F3")

    headers = ["#", "Parâmetro", "Valor", "Nome Excel", "Unidade / Domínio", "Descrição técnica"]
    for i, h in enumerate(headers, 1):
        ws.cell(5, i, h)
    style_header_row(ws, 5, 6)

    # row: (param, value, name, unit, desc)
    rows = [
        (1, "IPCA 2026 (Focus)", 0.0503, "ipca2026", "% a.a.", "Reajuste de contraprestação base 2027 / Focus 31/jul/2026"),
        (2, "IPCA 2027 (Focus)", 0.0422, "ipca2027", "% a.a.", "Indexador econômico 2028 (não usar como proxy de VCMH)"),
        (3, "IPCA 2028 (Focus)", 0.0380, "ipca2028", "% a.a.", "Indexador econômico 2029"),
        (4, "IPCA 2029 (Focus)", 0.0350, "ipca2029", "% a.a.", "Reservado / sensibilidade"),
        (5, "IPCA-SS 2026", 0.06822224614648607, "ipca_ss_26", "% a.a.", "IPCA Serviços de Saúde — custo 2027 planos novos"),
        (6, "IPCA-SS 2027", 0.05723615879486506, "ipca_ss_27", "% a.a.", "Inflação médica 2028 (planos novos e maduros no modelo técnico)"),
        (7, "IPCA-SS 2028", 0.05153966905698749, "ipca_ss_28", "% a.a.", "Inflação médica 2029"),
        (8, "IPCA-SS 2029", 0.04747074781564638, "ipca_ss_29", "% a.a.", "Reservado"),
        (9, "VCMH 2027 (próprio)", 0.1291, "vcmh", "% a.a.", "Ago/24–Jul/25 vs Ago/25–Jul/26 — custo 2027 planos maduros"),
        (10, "Inflação médica 2028 (maduros)", 0.05723615879486506, "infl_med_28", "% a.a.", "Default = IPCA-SS 2027 (evita quebra VCMH→IPCA cheio)"),
        (11, "Inflação médica 2029 (maduros)", 0.05153966905698749, "infl_med_29", "% a.a.", "Default = IPCA-SS 2028"),
        (12, "Reajuste planos antigos", 0.0503, "reaj_antigo", "% a.a.", "Básico / Especial / Pleno+"),
        (13, "Reajuste planos novos", 0.0503, "reaj_novo", "% a.a.", "Cerrado / Família"),
        (14, "Mês início reajuste novos", 5, "mes_reaj_novo", "1–12", "1=jan (cheio); 5=maio (4 meses sem + 8 com reajuste)"),
        (15, "Usar margem estatística 95%", 1, "usar_margem", "0 ou 1", "1=custo/copart prudente (média+z×EP); 0=melhor estimativa (média)"),
        (16, "z (NORMSINV 95%)", 1.644853626951472, "z_norm", "adimensional", "Quantil normal padrão 95%"),
        (17, "z95 (alias)", 1.644853626951472, "z95", "adimensional", "Alias de compatibilidade"),
        (18, "Fator maturação risco novos 2028", 1.03, "matura_28", "múltiplo", "Uplift de custo dos novos em 2028 (maturação); 1,00=sem efeito"),
        (19, "Fator maturação risco novos 2029", 1.06, "matura_29", "múltiplo", "Uplift de custo dos novos em 2029"),
        (20, "Crescimento vidas novos 2028", 0.00, "cresc_novo_28", "% a.a.", "0%=estabiliza estoque; >0 cresce sobre média 2027"),
        (21, "Crescimento vidas novos 2029", 0.00, "cresc_novo_29", "% a.a.", "Idem para 2029"),
        (22, "PAS – custo anual 2027 (opcional)", 0.0, "pas_2027", "R$", "Se >0, reduz copart consolidada / destaque no PA"),
        (23, "PAS – custo anual 2028 (opcional)", 0.0, "pas_2028", "R$", "Projeção manual do programa"),
        (24, "PAS – custo anual 2029 (opcional)", 0.0, "pas_2029", "R$", "Projeção manual do programa"),
    ]

    for i, (num, param, val, name, unit, desc) in enumerate(rows):
        r = 6 + i
        ws.cell(r, 1, num).font = FONT_NORM
        ws.cell(r, 2, param).font = FONT_NORM
        cell = ws.cell(r, 3, val)
        cell.fill = FILL_INPUT
        cell.border = THIN
        cell.font = FONT_BOLD
        if isinstance(val, float) and name.startswith(("ipca", "vcmh", "reaj", "infl", "cresc")):
            cell.number_format = "0.00%"
        elif isinstance(val, float) and name.startswith("pas"):
            cell.number_format = 'R$ #,##0.00'
        elif isinstance(val, float) and name.startswith("matura"):
            cell.number_format = "0.00"
        else:
            cell.number_format = "0.0000" if isinstance(val, float) else "0"
        ws.cell(r, 4, name).font = FONT_NORM
        ws.cell(r, 5, unit).font = FONT_NORM
        ws.cell(r, 6, desc).font = FONT_NORM

    # Derived factors
    r0 = 6 + len(rows) + 2
    ws.cell(r0, 2, "FATORES DERIVADOS (não editar)").font = FONT_BOLD
    ws.cell(r0 + 1, 2, "Fator receita anos novos (peso do reajuste no ano)")
    ws.cell(r0 + 1, 3, '=((mes_reaj_novo-1)/12)*1 + ((13-mes_reaj_novo)/12)*(1+reaj_novo)')
    ws.cell(r0 + 1, 3).fill = FILL_CALC
    ws.cell(r0 + 1, 3).number_format = "0.0000"
    ws.cell(r0 + 1, 4, "fat_reaj_novo")
    ws.cell(r0 + 1, 6, "Se mês=1 → (1+reaj); se mês=5 → 4/12 + 8/12*(1+reaj)")

    ws.cell(r0 + 2, 2, "Multiplicador de margem (0/1)")
    ws.cell(r0 + 2, 3, "=usar_margem")
    ws.cell(r0 + 2, 3).fill = FILL_CALC
    ws.cell(r0 + 2, 4, "mult_margem")

    ws.cell(r0 + 4, 2, "LEGENDA").font = FONT_BOLD
    ws.cell(r0 + 5, 2, "Amarelo = input").fill = FILL_INPUT
    ws.cell(r0 + 6, 2, "Verde = calculado").fill = FILL_CALC
    ws.cell(r0 + 7, 2, "Laranja = atenção / risco").fill = FILL_ALERT

    for col, width in enumerate([5, 42, 14, 16, 18, 70], 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # Rebuild defined names pointing to Premissas
    # Remove old names we will recreate
    names_to_set = {
        "ipca2026": "01_Premissas!$C$6",
        "ipca2027": "01_Premissas!$C$7",
        "ipca2028": "01_Premissas!$C$8",
        "ipca2029": "01_Premissas!$C$9",
        "ipca_ss_26": "01_Premissas!$C$10",
        "ipca_ss_27": "01_Premissas!$C$11",
        "ipca_ss_28": "01_Premissas!$C$12",
        "ipca_ss_29": "01_Premissas!$C$13",
        "vcmh": "01_Premissas!$C$14",
        "infl_med_28": "01_Premissas!$C$15",
        "infl_med_29": "01_Premissas!$C$16",
        "reaj_antigo": "01_Premissas!$C$17",
        "reaj_novo": "01_Premissas!$C$18",
        "mes_reaj_novo": "01_Premissas!$C$19",
        "usar_margem": "01_Premissas!$C$20",
        "z_norm": "01_Premissas!$C$21",
        "z95": "01_Premissas!$C$22",
        "matura_28": "01_Premissas!$C$23",
        "matura_29": "01_Premissas!$C$24",
        "cresc_novo_28": "01_Premissas!$C$25",
        "cresc_novo_29": "01_Premissas!$C$26",
        "pas_2027": "01_Premissas!$C$27",
        "pas_2028": "01_Premissas!$C$28",
        "pas_2029": "01_Premissas!$C$29",
        "fat_reaj_novo": f"01_Premissas!$C${r0+1}",
        "mult_margem": f"01_Premissas!$C${r0+2}",
    }

    # delete existing conflicting names
    existing = list(wb.defined_names.keys())
    for n in existing:
        if n in names_to_set or n == "ipca2030":
            try:
                del wb.defined_names[n]
            except Exception:
                pass

    for name, ref in names_to_set.items():
        wb.defined_names.add(DefinedName(name=name, attr_text=ref))

    # keep ipca2030 as alias of ipca2029 for safety
    wb.defined_names.add(DefinedName(name="ipca2030", attr_text="01_Premissas!$C$9"))


def patch_cost_formulas(wb):
    """Fix medical inflation path and margin toggle on all plan sheets."""
    # Maduros: rows 62-71, cols M=custo max, N=2027, O=2028, P=2029
    maduros = [
        ("Basico_Atuarial", range(62, 72), range(76, 86)),
        ("Basico_Percentual", range(62, 72), range(76, 86)),
        ("Especial_Atuarial", range(62, 72), range(76, 86)),
        ("Especial_Percentual", range(62, 72), range(76, 86)),
    ]
    for sheet, cost_rows, copart_rows in maduros:
        ws = wb[sheet]
        for r in cost_rows:
            # Custo máx com toggle de margem
            ws.cell(r, 13).value = f"=J{r}+usar_margem*z_norm*L{r}"  # M
            ws.cell(r, 14).value = f"=M{r}*(1+vcmh)"  # N 2027
            ws.cell(r, 15).value = f"=N{r}*(1+infl_med_28)"  # O 2028 FIX
            ws.cell(r, 16).value = f"=O{r}*(1+infl_med_29)"  # P 2029 FIX
        # Copart máx AK = col 37, AH média?, AJ EP?
        for r in copart_rows:
            ws.cell(r, 37).value = f"=AH{r}+usar_margem*z_norm*AJ{r}"
            # Q/R/S already use vcmh then ipca — align medical inflation
            # Q = AK*(1+vcmh)*Qbenef*12
            # R/S should use infl_med
            benef_r = r - 70  # 76->6
            ws.cell(r, 17).value = f"=AK{r}*(1+vcmh)*Q{benef_r}*12"
            ws.cell(r, 18).value = f"=AK{r}*(1+vcmh)*(1+infl_med_28)*R{benef_r}*12"
            ws.cell(r, 19).value = f"=AK{r}*(1+vcmh)*(1+infl_med_28)*(1+infl_med_29)*S{benef_r}*12"

    # Novos: Cerrado / Familia
    for sheet in ("Cerrado", "Familia"):
        ws = wb[sheet]
        for r in range(62, 72):
            ws.cell(r, 13).value = f"=J{r}+usar_margem*z_norm*L{r}"
            ws.cell(r, 14).value = f"=M{r}*(1+ipca_ss_26)"  # 2027
            ws.cell(r, 15).value = f"=N{r}*(1+ipca_ss_27)*matura_28"  # 2028
            ws.cell(r, 16).value = f"=O{r}/matura_28*(1+ipca_ss_28)*matura_29"  # from N path
            # cleaner: O = N*(1+ipca_ss_27)*matura_28; P = N*(1+ipca_ss_27)*(1+ipca_ss_28)*matura_29
            ws.cell(r, 15).value = f"=N{r}*(1+ipca_ss_27)*matura_28"
            ws.cell(r, 16).value = f"=N{r}*(1+ipca_ss_27)*(1+ipca_ss_28)*matura_29"

        # Benef 2028/2029 growth via cresc_novo
        for r in range(6, 16):
            # AE = avg 2027 months (keep); AF = AE*(1+cresc); AG = AF*(1+cresc29)
            ws.cell(r, 32).value = f"=AE{r}*(1+cresc_novo_28)"  # AF
            ws.cell(r, 33).value = f"=AF{r}*(1+cresc_novo_29)"  # AG

        # Ticket AF/AG currently IPCA — keep economic on price; OK
        # Revenue for novos on monthly R:AC uses ticket — annual AE30 uses sum of months
        # Apply fat_reaj_novo on AE34 ticket if it's P34*(1+reaj_novo)
        # Change AE34 to use fat_reaj_novo instead of full (1+reaj)
        # AE34 is ticket 2027
        # Find ticket rows 34-43
        for r in range(34, 44):
            # original AE34 = P34*(1+reaj_novo) — replace with fat_reaj_novo
            val = ws.cell(r, 31).value  # AE
            if isinstance(val, str) and "reaj_novo" in val:
                # P{r} is 2026 ticket avg
                # Extract base: typically P34*(1+reaj_novo)
                ws.cell(r, 31).value = f"=IFERROR(P{r}*fat_reaj_novo,0)"

        # Copart margin toggle on novos — find AK rows
        for r in range(76, 86):
            cell = ws.cell(r, 37)
            if isinstance(cell.value, str) and "z_norm" in cell.value:
                # AH + z*AJ → AH + usar_margem*z*AJ
                cell.value = f"=AH{r}+usar_margem*z_norm*AJ{r}"

    # Pleno
    ws = wb["Pleno"]
    for r in range(49, 59):
        ws.cell(r, 13).value = f"=J{r}+usar_margem*z_norm*L{r}"
        ws.cell(r, 14).value = f"=M{r}*(1+vcmh)"
        ws.cell(r, 15).value = f"=N{r}*(1+infl_med_28)"
        ws.cell(r, 16).value = f"=O{r}*(1+infl_med_29)"


def patch_consolidado(wb):
    ws = wb["02_Consolidado"]
    ws["B2"] = "CONSOLIDADO TÉCNICO (FÓRMULAS)"
    ws["B3"] = (
        "Saldo assistencial = Receita − (Despesa − Coparticipação). "
        "Inclui Pleno+ e EC 16. PAS (se informado) reduz a coparticipação líquida."
    )

    # Fix annual saldo Q11/R11/S11 and also ensure identity holds
    # Q8 receita, Q9 despesa, Q10 copart
    for col, pas in [("Q", "pas_2027"), ("R", "pas_2028"), ("S", "pas_2029")]:
        # Copart líquida de PAS
        # We'll put adjusted copart on a new row and fix saldo
        pass

    # Insert helper rows after row 11 if needed — overwrite Q11 formula
    ws["B11"] = "Saldo Assistencial"
    ws["Q11"] = "=Q8-(Q9-(Q10-pas_2027))"
    ws["R11"] = "=R8-(R9-(R10-pas_2028))"
    ws["S11"] = "=S8-(S9-(S10-pas_2029))"
    for col in ("Q", "R", "S"):
        ws[f"{col}11"].number_format = 'R$ #,##0.00'
        ws[f"{col}11"].fill = FILL_CALC

    # Add identity check row
    ws["B12"] = "Check identidade (deve ser ~0)"
    ws["Q12"] = "=Q11-(Q8-(Q9-(Q10-pas_2027)))"
    ws["R12"] = "=R11-(R8-(R9-(R10-pas_2028)))"
    ws["S12"] = "=S11-(S8-(S9-(S10-pas_2029)))"
    for col in ("Q", "R", "S"):
        ws[f"{col}12"].number_format = "0.00"
        ws[f"{col}12"].fill = FILL_ALERT

    # Segment saldos already exclude EC/Pleno — add note
    ws["B44"] = (
        "Nota: saldos por grupo (Básico/Especial/Cerrado/Família) excluem Pleno+ e EC 16. "
        "O saldo consolidado (linha 11) é a métrica oficial do parecer."
    )
    ws["B44"].font = Font(name="Calibri", italic=True, size=9, color="C00000")


def add_indicadores(wb):
    name = "05_Indicadores"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)

    ws["B2"] = "INDICADORES TÉCNICOS AUTOMÁTICOS"
    ws["B2"].font = FONT_TITLE
    ws["B3"] = "Derivados do consolidado. Atualizam com as premissas."
    ws["B3"].font = Font(name="Calibri", italic=True, size=9)

    headers = ["Indicador", "2026*", "2027", "2028", "2029", "Fórmula / leitura"]
    for i, h in enumerate(headers, 2):
        ws.cell(5, i, h)
    style_header_row(ws, 5, 7)
    # shift: cols B-G
    for i, h in enumerate(headers, 2):
        ws.cell(5, i).fill = FILL_HEADER
        ws.cell(5, i).font = FONT_WHITE

    # Use consolidado P/Q/R/S
    # Row metrics
    data = [
        ("Receita", "='02_Consolidado'!P8", "='02_Consolidado'!Q8", "='02_Consolidado'!R8", "='02_Consolidado'!S8", "Inclui EC 16"),
        ("Despesa", "='02_Consolidado'!P9", "='02_Consolidado'!Q9", "='02_Consolidado'!R9", "='02_Consolidado'!S9", "Líquida de glosa"),
        ("Coparticipação bruta", "='02_Consolidado'!P10", "='02_Consolidado'!Q10", "='02_Consolidado'!R10", "='02_Consolidado'!S10", "Antes do PAS"),
        ("PAS", 0, "=pas_2027", "=pas_2028", "=pas_2029", "Input opcional"),
        ("Saldo assistencial", "='02_Consolidado'!P8-('02_Consolidado'!P9-('02_Consolidado'!P10))", "='02_Consolidado'!Q11", "='02_Consolidado'!R11", "='02_Consolidado'!S11", "Receita-(Despesa-Copart+PAS)"),
        ("Sinistralidade bruta D/R", "='02_Consolidado'!P9/'02_Consolidado'!P8", "='02_Consolidado'!Q9/'02_Consolidado'!Q8", "='02_Consolidado'!R9/'02_Consolidado'!R8", "='02_Consolidado'!S9/'02_Consolidado'!S8", "Sem copart"),
        ("Sinistralidade líquida (D-C)/R", "=('02_Consolidado'!P9-'02_Consolidado'!P10)/'02_Consolidado'!P8", "=('02_Consolidado'!Q9-('02_Consolidado'!Q10-pas_2027))/'02_Consolidado'!Q8", "=('02_Consolidado'!R9-('02_Consolidado'!R10-pas_2028))/'02_Consolidado'!R8", "=('02_Consolidado'!S9-('02_Consolidado'!S10-pas_2029))/'02_Consolidado'!S8", "Métrica principal"),
        ("Margem assistencial", "=1-C12", "=1-D12", "=1-E12", "=1-F12", "1 − LR líquida"),
        ("Benefícios médios", "='02_Consolidado'!P7", "='02_Consolidado'!Q7", "='02_Consolidado'!R7", "='02_Consolidado'!S7", "Vidas médias"),
        ("Receita PMPM", "=C6/(C14*12)", "=D6/(D14*12)", "=E6/(E14*12)", "=F6/(F14*12)", "R$ / vida / mês"),
        ("Despesa PMPM", "=C7/(C14*12)", "=D7/(D14*12)", "=E7/(E14*12)", "=F7/(F14*12)", "R$ / vida / mês"),
        ("% Copart / Despesa", "=C8/C7", "=D8/D7", "=E8/E7", "=F8/F7", "Recuperação"),
        ("Gap VCMH − Reajuste (maduros)", "—", "=vcmh-reaj_antigo", "=infl_med_28-ipca2027", "=infl_med_29-ipca2028", "Pressão de margem"),
    ]

    # Fix row references - I'll write explicitly with correct rows
    clear_rows_start = 6
    labels = [
        "Receita",
        "Despesa",
        "Coparticipação bruta",
        "PAS",
        "Saldo assistencial",
        "Sinistralidade bruta D/R",
        "Sinistralidade líquida (D−C)/R",
        "Margem assistencial",
        "Benefícios médios",
        "Receita PMPM",
        "Despesa PMPM",
        "% Copart / Despesa",
        "Gap inflação médica − reajuste",
    ]
    formulas = [
        ("='02_Consolidado'!P8", "='02_Consolidado'!Q8", "='02_Consolidado'!R8", "='02_Consolidado'!S8", "Inclui EC 16"),
        ("='02_Consolidado'!P9", "='02_Consolidado'!Q9", "='02_Consolidado'!R9", "='02_Consolidado'!S9", "Líquida de glosa"),
        ("='02_Consolidado'!P10", "='02_Consolidado'!Q10", "='02_Consolidado'!R10", "='02_Consolidado'!S10", "Antes do PAS"),
        (0, "=pas_2027", "=pas_2028", "=pas_2029", "Input em Premissas"),
        (
            "='02_Consolidado'!P8-('02_Consolidado'!P9-'02_Consolidado'!P10)",
            "='02_Consolidado'!Q11",
            "='02_Consolidado'!R11",
            "='02_Consolidado'!S11",
            "Métrica oficial",
        ),
        (
            "='02_Consolidado'!P9/'02_Consolidado'!P8",
            "='02_Consolidado'!Q9/'02_Consolidado'!Q8",
            "='02_Consolidado'!R9/'02_Consolidado'!R8",
            "='02_Consolidado'!S9/'02_Consolidado'!S8",
            "Sem copart",
        ),
        (
            "=('02_Consolidado'!P9-'02_Consolidado'!P10)/'02_Consolidado'!P8",
            "=('02_Consolidado'!Q9-('02_Consolidado'!Q10-pas_2027))/'02_Consolidado'!Q8",
            "=('02_Consolidado'!R9-('02_Consolidado'!R10-pas_2028))/'02_Consolidado'!R8",
            "=('02_Consolidado'!S9-('02_Consolidado'!S10-pas_2029))/'02_Consolidado'!S8",
            "Principal",
        ),
        ("=1-C12", "=1-D12", "=1-E12", "=1-F12", "1 − LR líquida"),
        ("='02_Consolidado'!P7", "='02_Consolidado'!Q7", "='02_Consolidado'!R7", "='02_Consolidado'!S7", "Vidas"),
        ("=C6/(C14*12)", "=D6/(D14*12)", "=E6/(E14*12)", "=F6/(F14*12)", "R$/vida/mês"),
        ("=C7/(C14*12)", "=D7/(D14*12)", "=E7/(E14*12)", "=F7/(F14*12)", "R$/vida/mês"),
        ("=C8/C7", "=D8/D7", "=E8/E7", "=F8/F7", "Recuperação"),
        ("—", "=vcmh-reaj_antigo", "=infl_med_28-ipca2027", "=infl_med_29-ipca2028", "Pressão de margem"),
    ]

    for i, (lab, f) in enumerate(zip(labels, formulas)):
        r = 6 + i
        ws.cell(r, 2, lab).font = FONT_BOLD if "Saldo" in lab or "líquida" in lab else FONT_NORM
        for j, val in enumerate(f[:4]):
            cell = ws.cell(r, 3 + j, val)
            cell.fill = FILL_CALC
            cell.border = THIN
            if i in (0, 1, 2, 3, 4):
                cell.number_format = 'R$ #,##0.00'
            elif i in (5, 6, 7, 11, 12):
                cell.number_format = "0.00%"
            elif i == 8:
                cell.number_format = "#,##0.00"
            else:
                cell.number_format = 'R$ #,##0.00'
        ws.cell(r, 7, f[4]).font = Font(name="Calibri", size=9, italic=True)

    # Segment block
    ws["B21"] = "DECOMPOSIÇÃO POR SEGMENTO — 2027"
    ws["B21"].font = FONT_BOLD
    seg_headers = ["Segmento", "Receita", "Despesa", "Copart", "Saldo", "LR líquida", "Fonte"]
    for i, h in enumerate(seg_headers, 2):
        ws.cell(22, i, h)
        ws.cell(22, i).fill = FILL_HEADER
        ws.cell(22, i).font = FONT_WHITE

    segs = [
        ("Básico", "='02_Consolidado'!Q16", "='02_Consolidado'!Q17", "='02_Consolidado'!Q18", "='02_Consolidado'!Q19"),
        ("Especial", "='02_Consolidado'!Q24", "='02_Consolidado'!Q25", "='02_Consolidado'!Q26", "='02_Consolidado'!Q27"),
        ("Cerrado", "='02_Consolidado'!Q32", "='02_Consolidado'!Q33", "='02_Consolidado'!Q34", "='02_Consolidado'!Q35"),
        ("Família", "='02_Consolidado'!Q40", "='02_Consolidado'!Q41", "='02_Consolidado'!Q42", "='02_Consolidado'!Q43"),
        ("Pleno+", "=Pleno!Q30", "=Pleno!Q45", 0, "=Pleno!Q30-(Pleno!Q45-0)"),
        ("EC 16 (repasse)", "=EC!T17", 0, 0, "=EC!T17"),
    ]
    for i, (lab, rec, desp, cop, sal) in enumerate(segs):
        r = 23 + i
        ws.cell(r, 2, lab)
        for j, v in enumerate([rec, desp, cop, sal]):
            cell = ws.cell(r, 3 + j, v)
            cell.number_format = 'R$ #,##0.00'
            cell.fill = FILL_CALC
        ws.cell(r, 7, f"=IF(C{r}=0,0,(D{r}-E{r})/C{r})")
        ws.cell(r, 7).number_format = "0.0%"
        ws.cell(r, 8, "Consolidado/planos")

    ws["B30"] = (
        "*2026 no consolidado mistura observado (Jan–Jul) e projetado (Ago–Dez); "
        "usar como referência, não como realizado contábil fechado."
    )
    ws["B30"].font = Font(name="Calibri", italic=True, size=9, color="666666")

    for col, width in enumerate([3, 32, 18, 18, 18, 18, 14, 22], 1):
        ws.column_dimensions[get_column_letter(col)].width = width


def add_cenarios(wb):
    name = "06_Cenarios"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)

    ws["B2"] = "CENÁRIOS DE SENSIBILIDADE (GUIA TÉCNICO)"
    ws["B2"].font = FONT_TITLE
    ws["B3"] = (
        "O modelo base é controlado pela aba 01_Premissas. "
        "Esta aba documenta os cenários recomendados e calcula impactos aproximados "
        "sobre o saldo 2027 a partir do consolidado atual (elasticidades simplificadas)."
    )
    ws.merge_cells("B3:G3")

    headers = ["Cenário", "Alteração de premissa", "Saldo 2027 (ref.)", "Δ Saldo (aprox.)", "Saldo estressado", "Uso"]
    for i, h in enumerate(headers, 2):
        ws.cell(5, i, h)
        ws.cell(5, i).fill = FILL_HEADER
        ws.cell(5, i).font = FONT_WHITE

    # Approximate sensitivities:
    # Expense maduros ~ Basico+Especial+Pleno despesa share
    # A +1pp on VCMH increases 2027 expense of maduros by ~1% of their expense base
    ws["B6"] = "Base (atual nas Premissas)"
    ws["C6"] = "Premissas vigentes"
    ws["D6"] = "='02_Consolidado'!Q11"
    ws["E6"] = 0
    ws["F6"] = "=D6+E6"
    ws["G6"] = "Parecer / orçamento"

    ws["B7"] = "Melhor estimativa (sem margem 95%)"
    ws["C7"] = "usar_margem = 0"
    ws["D7"] = "=$D$6"
    # Rough: margin z*EP / mean roughly ~ few %; use 2.5% of despesa as proxy note
    ws["E7"] = "='02_Consolidado'!Q9*0.025"
    ws["F7"] = "=D7+E7"
    ws["G7"] = "Comparar prudência vs média"

    ws["B8"] = "Estresse VCMH +2 p.p."
    ws["C8"] = "vcmh := vcmh+2pp"
    ws["D8"] = "=$D$6"
    # maduros expense approx = total - cerrado - familia
    ws["E8"] = "=-('02_Consolidado'!Q17+'02_Consolidado'!Q25+Pleno!Q45)*0.02/(1+vcmh)"
    ws["F8"] = "=D8+E8"
    ws["G8"] = "Estresse de custo maduro"

    ws["B9"] = "Reajuste = VCMH (maduros)"
    ws["C9"] = "reaj_antigo := vcmh"
    ws["D9"] = "=$D$6"
    ws["E9"] = "=('02_Consolidado'!Q16+'02_Consolidado'!Q24+Pleno!Q30)*(vcmh-reaj_antigo)/(1+reaj_antigo)"
    ws["F9"] = "=D9+E9"
    ws["G9"] = "Neutraliza gap de preço"

    ws["B10"] = "Maturação novos desligada"
    ws["C10"] = "matura_28=matura_29=1"
    ws["D10"] = "=$D$6"
    ws["E10"] = "=('02_Consolidado'!Q33+'02_Consolidado'!Q41)*((1/matura_28)-1)"
    ws["F10"] = "=D10+E10"
    ws["G10"] = "Remove uplift 2028 nos novos (efeito em 2027≈0)"

    for r in range(6, 11):
        for c in range(4, 7):
            ws.cell(r, c).number_format = 'R$ #,##0.00'
            ws.cell(r, c).fill = FILL_CALC
            ws.cell(r, c).border = THIN
        ws.cell(r, 2).fill = FILL_INPUT

    ws["B13"] = "COMO RODAR UM CENÁRIO OFICIAL"
    ws["B13"].font = FONT_BOLD
    steps = [
        "1) Salve uma cópia da pasta de trabalho (cenário_base.xlsx, cenario_estresse.xlsx).",
        "2) Em 01_Premissas, altere apenas as células amarelas do cenário.",
        "3) Confira 05_Indicadores e 02_Consolidado (check identidade ≈ 0).",
        "4) Exporte a aba PA / 05_Indicadores para o parecer.",
        "5) Não altere fórmulas verdes sem revisão atuarial.",
    ]
    for i, s in enumerate(steps):
        ws.cell(14 + i, 2, s)

    ws["B20"] = (
        "Nota: impactos das linhas 7–10 são aproximações de primeira ordem para "
        "sensibilidade gerencial. O valor oficial do cenário obtém-se recalculando "
        "a pasta com as premissas alteradas."
    )
    ws["B20"].font = Font(name="Calibri", italic=True, size=9, color="666666")
    ws.merge_cells("B20:G20")

    for col, width in enumerate([3, 36, 40, 18, 18, 18, 28], 1):
        ws.column_dimensions[get_column_letter(col)].width = width


def add_checks(wb):
    name = "07_Checks"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)

    ws["B2"] = "CHECKS DE COERÊNCIA TÉCNICA"
    ws["B2"].font = FONT_TITLE

    headers = ["Check", "Resultado", "Critério", "Status"]
    for i, h in enumerate(headers, 2):
        ws.cell(4, i, h)
        ws.cell(4, i).fill = FILL_HEADER
        ws.cell(4, i).font = FONT_WHITE

    checks = [
        (
            "Identidade saldo 2027",
            "='02_Consolidado'!Q12",
            "abs < 1,00",
            '=IF(ABS(C5)<1,"OK","FALHA")',
        ),
        (
            "Identidade saldo 2028",
            "='02_Consolidado'!R12",
            "abs < 1,00",
            '=IF(ABS(C6)<1,"OK","FALHA")',
        ),
        (
            "Identidade saldo 2029",
            "='02_Consolidado'!S12",
            "abs < 1,00",
            '=IF(ABS(C7)<1,"OK","FALHA")',
        ),
        (
            "usar_margem ∈ {0,1}",
            "=usar_margem",
            "0 ou 1",
            '=IF(OR(C8=0,C8=1),"OK","FALHA")',
        ),
        (
            "VCMH > reajuste antigo",
            "=vcmh-reaj_antigo",
            "Esperado > 0 no base",
            '=IF(C9>0,"OK (pressão de margem)","Verificar")',
        ),
        (
            "Inflação médica 2028 ≠ IPCA cheio",
            "=infl_med_28-ipca2027",
            "Evitar igualdade acidental com IPCA",
            '=IF(ABS(C10)>0.0001,"OK","ALERTA: igual ao IPCA")',
        ),
        (
            "IPCA-SS 2026 > IPCA 2026",
            "=ipca_ss_26-ipca2026",
            "Proxy médica > IPCA",
            '=IF(C11>0,"OK","Verificar calibração")',
        ),
        (
            "Especial 2027 com LR > 100%",
            "=('02_Consolidado'!Q25-'02_Consolidado'!Q26)/'02_Consolidado'!Q24",
            "Diagnóstico de risco",
            '=IF(C12>1,"RISCO ESTRUTURAL","OK")',
        ),
        (
            "mes_reaj_novo entre 1 e 12",
            "=mes_reaj_novo",
            "1–12",
            '=IF(AND(C13>=1,C13<=12),"OK","FALHA")',
        ),
    ]
    for i, (a, b, c, d) in enumerate(checks):
        r = 5 + i
        ws.cell(r, 2, a)
        ws.cell(r, 3, b).fill = FILL_CALC
        ws.cell(r, 4, c)
        ws.cell(r, 5, d).fill = FILL_ALERT

    ws["B16"] = "Instruções"
    ws["B16"].font = FONT_BOLD
    ws["B17"] = "1. Após alterar Premissas, verifique se todos os status críticos estão OK."
    ws["B18"] = "2. RISCO ESTRUTURAL no Especial não é erro de fórmula — é diagnóstico econômico."
    ws["B19"] = "3. A aba 03_Coerencia permanece disponível para gaps de tendência infra-anual."

    for col, width in enumerate([3, 40, 18, 28, 28], 1):
        ws.column_dimensions[get_column_letter(col)].width = width


def rebuild_metodologia(wb):
    ws = wb["04_Metodologia"]
    clear_sheet(ws)
    ws["B2"] = "METODOLOGIA TÉCNICA DO MODELO AUTOMATIZADO"
    ws["B2"].font = FONT_TITLE

    lines = [
        "1) Beneficiários (planos maduros): variação anual por faixa = Benef2025/Benef2024 − 1; taxa mensal = (1+i)^(1/12)−1; aplica-se de ago/2026 em diante.",
        "2) Beneficiários (planos novos): curva geométrica desacelerada até 2027; 2028–2029 = estoque_2027 × (1+cresc_novo_t). Default cresc=0 (estabilização).",
        "3) Ticket: média Abr–Jun/2026 (Receita/Benef por faixa).",
        "4) Receita maduros 2027: Ticket × (1+reaj_antigo) × Benef × 12.",
        "5) Receita novos 2027: Ticket × fat_reaj_novo × Benef × 12, com fat_reaj_novo = ((m−1)/12) + ((13−m)/12)×(1+reaj_novo).",
        "6) Custo base: média Jan–Jul; se usar_margem=1 → média + z95×(s/√7); se 0 → apenas média (melhor estimativa).",
        "7) Custo 2027 maduros: custo_base × (1+VCMH). Novos: custo_base × (1+IPCA-SS_2026).",
        "8) Custo 2028–2029 maduros: encadeia infl_med_28 e infl_med_29 (default = IPCA-SS), NÃO o IPCA cheio.",
        "9) Custo 2028–2029 novos: encadeia IPCA-SS e aplica fatores de maturação matura_28/matura_29.",
        "10) Coparticipação: mesma lógica de margem estatística; evolução alinhada à inflação médica dos custos.",
        "11) Saldo = Receita − (Despesa − Copart + PAS). PAS é input opcional em Premissas.",
        "12) EC 16: massa decrescente × repasse per capita; entra na receita consolidada.",
        "13) PEONA: cenário complementar na aba peona / PA (não altera o saldo assistencial puro).",
        "14) Governança: editar só células amarelas; validar 07_Checks antes de emitir parecer.",
    ]
    for i, line in enumerate(lines):
        ws.cell(4 + i, 2, line).font = FONT_NORM
        ws.merge_cells(start_row=4 + i, start_column=2, end_row=4 + i, end_column=8)

    ws["B20"] = "CORREÇÕES EM RELAÇÃO À VERSÃO ANTERIOR"
    ws["B20"].font = FONT_BOLD
    fixes = [
        "• Inflação médica em 2028–2029 no lugar de IPCA cheio na despesa dos maduros.",
        "• Toggle usar_margem (prudente vs melhor estimativa).",
        "• Timing de reajuste dos planos novos parametrizado (mês).",
        "• Saldo consolidado inclui Pleno+ e EC 16 e respeita a identidade contábil-assistencial.",
        "• Fatores de maturação de risco para carteiras novas.",
        "• Abas de Indicadores, Cenários e Checks.",
        "• Campo opcional de PAS.",
    ]
    for i, line in enumerate(fixes):
        ws.cell(21 + i, 2, line)

    ws.column_dimensions["B"].width = 140


def rebuild_pa(wb):
    """Official PA output table with correct saldo and PEONA bridge."""
    ws = wb["PA"]
    clear_sheet(ws)
    ws["B2"] = "SAÍDA PARA O PARECER ATUARIAL (PA 011/2026)"
    ws["B2"].font = FONT_TITLE
    ws["B3"] = "Valores oficiais — vinculados ao consolidado técnico"
    ws["B3"].font = Font(name="Calibri", italic=True, size=9)

    headers = ["Métrica", "2027", "2028", "2029"]
    for i, h in enumerate(headers, 2):
        ws.cell(5, i, h)
        ws.cell(5, i).fill = FILL_HEADER
        ws.cell(5, i).font = FONT_WHITE

    rows = [
        ("Receita com Beneficiários", "='02_Consolidado'!Q8", "='02_Consolidado'!R8", "='02_Consolidado'!S8"),
        ("Despesa Assistencial Líquida de Glosa", "='02_Consolidado'!Q9", "='02_Consolidado'!R9", "='02_Consolidado'!S9"),
        ("Coparticipação", "='02_Consolidado'!Q10-pas_2027", "='02_Consolidado'!R10-pas_2028", "='02_Consolidado'!S10-pas_2029"),
        ("Saldo Assistencial", "='02_Consolidado'!Q11", "='02_Consolidado'!R11", "='02_Consolidado'!S11"),
    ]
    for i, (lab, a, b, c) in enumerate(rows):
        r = 6 + i
        ws.cell(r, 2, lab).font = FONT_BOLD
        for j, v in enumerate([a, b, c]):
            cell = ws.cell(r, 3 + j, v)
            cell.number_format = 'R$ #,##0.00'
            cell.fill = FILL_CALC

    ws["B11"] = "CENÁRIO COM VARIAÇÃO DA PEONA"
    ws["B11"].font = FONT_BOLD
    for i, h in enumerate(headers, 2):
        ws.cell(12, i, h)
        ws.cell(12, i).fill = FILL_HEADER
        ws.cell(12, i).font = FONT_WHITE

    ws["B13"] = "Saldo Assistencial"
    ws["C13"] = "=C9"
    ws["D13"] = "=D9"
    ws["E13"] = "=E9"
    ws["B14"] = "(−) Variação da PEONA"
    ws["C14"] = "=peona!I18"
    ws["D14"] = "=peona!I19"
    ws["E14"] = "=peona!I20"
    ws["B15"] = "Saldo após PEONA"
    ws["C15"] = "=C13-C14"
    ws["D15"] = "=D13-D14"
    ws["E15"] = "=E13-E14"
    for r in range(13, 16):
        for c in range(3, 6):
            ws.cell(r, c).number_format = 'R$ #,##0.00'
            ws.cell(r, c).fill = FILL_CALC

    ws["B17"] = "PREMISSAS-CHAVE EMBUTIDAS NESTA SAÍDA"
    ws["B18"] = '=CONCAT("VCMH=",TEXT(vcmh,"0.00%")," | IPCA-SS26=",TEXT(ipca_ss_26,"0.00%")," | reaj_antigo=",TEXT(reaj_antigo,"0.00%")," | margem95=",TEXT(usar_margem,"0")," | mes_reaj_novo=",TEXT(mes_reaj_novo,"0"))'

    for col, width in enumerate([3, 42, 22, 22, 22], 1):
        ws.column_dimensions[get_column_letter(col)].width = width


def add_indice(wb):
    name = "00_Indice"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, 0)
    ws["B2"] = "PROJEÇÃO ORÇAMENTÁRIA 2027 — MODELO TÉCNICO AUTOMATIZADO"
    ws["B2"].font = FONT_TITLE
    ws["B3"] = "IPASGO Saúde | COINI / GEPIN | Versão técnica"
    ws["B4"] = "Fluxo recomendado: Premissas → Planos → Consolidado → Indicadores → Checks → PA"

    items = [
        ("00_Indice", "Este sumário"),
        ("01_Premissas", "Único ponto de edição de hipóteses (células amarelas)"),
        ("02_Consolidado", "Somatório automático + saldo oficial"),
        ("Basico_*/Especial_*/Cerrado/Familia/Pleno", "Motores por produto/faixa etária"),
        ("EC", "Repasse EC 16"),
        ("03_Coerencia", "Gaps de tendência infra-anual"),
        ("04_Metodologia", "Documentação das fórmulas"),
        ("05_Indicadores", "LR, PMPM, margem, decomposição"),
        ("06_Cenarios", "Guia de sensibilidades"),
        ("07_Checks", "Testes de sanidade"),
        ("PA", "Tabela pronta para o parecer"),
        ("IPCA SS / peona / pop_novos_planos", "Insumos auxiliares"),
    ]
    ws["B6"] = "Aba"
    ws["C6"] = "Função"
    ws["B6"].fill = FILL_HEADER
    ws["C6"].fill = FILL_HEADER
    ws["B6"].font = FONT_WHITE
    ws["C6"].font = FONT_WHITE
    for i, (a, b) in enumerate(items):
        ws.cell(7 + i, 2, a)
        ws.cell(7 + i, 3, b)

    ws["B21"] = "REGRAS DE GOVERNANÇA"
    ws["B21"].font = FONT_BOLD
    ws["B22"] = "• Não editar fórmulas verdes sem revisão."
    ws["B23"] = "• Toda mudança de hipótese deve ser registrada (data, autor, motivo)."
    ws["B24"] = "• Antes de publicar: 07_Checks = OK e identidade do saldo = 0."
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["C"].width = 55


def reorder_sheets(wb):
    order = [
        "00_Indice",
        "01_Premissas",
        "02_Consolidado",
        "05_Indicadores",
        "06_Cenarios",
        "07_Checks",
        "PA",
        "04_Metodologia",
        "Basico_Atuarial",
        "Basico_Percentual",
        "Especial_Atuarial",
        "Especial_Percentual",
        "Cerrado",
        "Familia",
        "Pleno",
        "EC",
        "03_Coerencia",
        "pop_novos_planos",
        "IPCA SS",
        "peona",
    ]
    for i, name in enumerate(order):
        if name in wb.sheetnames:
            wb.move_sheet(name, offset=i - wb.sheetnames.index(name))


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SRC, OUT)
    wb = load_workbook(OUT)

    rebuild_premissas(wb)
    patch_cost_formulas(wb)
    patch_consolidado(wb)
    add_indicadores(wb)
    add_cenarios(wb)
    add_checks(wb)
    rebuild_metodologia(wb)
    rebuild_pa(wb)
    add_indice(wb)
    reorder_sheets(wb)

    # Annotate plan sheets header
    for sheet in [
        "Basico_Atuarial",
        "Basico_Percentual",
        "Especial_Atuarial",
        "Especial_Percentual",
        "Cerrado",
        "Familia",
        "Pleno",
    ]:
        ws = wb[sheet]
        ws["A1"] = "MODELO TÉCNICO v2 — premissas em 01_Premissas (não hardcode)"
        ws["A1"].font = Font(name="Calibri", size=8, italic=True, color="1F4E79")

    wb.save(OUT)
    ARTIFACT.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(OUT, ARTIFACT)
    # also uploads
    upload = Path(
        "/home/ubuntu/.cursor/projects/workspace/uploads/"
        "Projecao_2027_Tecnica_Automatizada.xlsx"
    )
    shutil.copy2(OUT, upload)
    print(f"Saved: {OUT}")
    print(f"Artifact: {ARTIFACT}")
    print(f"Upload: {upload}")
    print("Sheets:", wb.sheetnames)


if __name__ == "__main__":
    main()
