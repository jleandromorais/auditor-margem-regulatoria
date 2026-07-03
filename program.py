"""
╔══════════════════════════════════════════════════════════════════╗
║  AUDITORIA AUTOMÁTICA — Planilha Margem Regulatória (MARGEM)   ║
║  Verifica integridade dos cálculos das linhas 9 a 583          ║
╚══════════════════════════════════════════════════════════════════╝

Uso:
    python auditar_margem.py                          → usa planilha padrão
    python auditar_margem.py minha_planilha.xlsx      → planilha customizada
    python auditar_margem.py planilha.xlsx --csv      → exporta relatório CSV
    python auditar_margem.py planilha.xlsx --detalhe  → mostra TODAS as linhas (não só erros)
"""

import sys
import os
from datetime import datetime

# Garante saída UTF-8 no terminal (Windows usa cp1252 por padrão, que não
# suporta os caracteres de caixa/símbolos usados no relatório).
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

# ══════════════════════════════════════════════════════
# CONFIGURAÇÃO
# ══════════════════════════════════════════════════════

ARQUIVO_PADRAO = "7.3 - Planilha Margem Regulatoria_com reajuste IGP DI Ciclo 2024-25 - Copia.xlsx"
ABA = "MARGEM"
LINHA_INICIO = 9
LINHA_FIM = 583
TOLERANCIA = 0.01

# Colunas da aba MARGEM (1-indexed no openpyxl)
COL = {
    "B": 2,   # Mês/Ano
    "E": 5,   # Investimento Bruto Corrigido
    "F": 6,   # Inv. Bruto Acumulado Corrigido
    "H": 8,   # Depreciação Mensal Corrigida
    "I": 9,   # Dep. Corrigida Acumulada
    "J": 10,  # Investimento Líquido Corrigido
}


# ══════════════════════════════════════════════════════
# CORES PARA O TERMINAL
# ══════════════════════════════════════════════════════

class Cor:
    VERDE = "\033[92m"
    VERMELHO = "\033[91m"
    AMARELO = "\033[93m"
    AZUL = "\033[94m"
    CINZA = "\033[90m"
    NEGRITO = "\033[1m"
    RESET = "\033[0m"

    @staticmethod
    def desativar():
        """Desativa cores (ex.: redirecionamento para arquivo)."""
        for attr in ["VERDE", "VERMELHO", "AMARELO", "AZUL", "CINZA", "NEGRITO", "RESET"]:
            setattr(Cor, attr, "")


def ok(texto="OK"):
    return f"{Cor.VERDE}{texto}{Cor.RESET}"

def erro(texto="ERRO"):
    return f"{Cor.VERMELHO}{texto}{Cor.RESET}"

def titulo(texto):
    return f"{Cor.NEGRITO}{Cor.AZUL}{texto}{Cor.RESET}"

def aviso(texto):
    return f"{Cor.AMARELO}{texto}{Cor.RESET}"


# ══════════════════════════════════════════════════════
# LEITURA DA PLANILHA
# ══════════════════════════════════════════════════════

def carregar_planilha(caminho):
    """Carrega a aba MARGEM e retorna os dados das linhas 9 a 583."""
    try:
        from openpyxl import load_workbook
    except ImportError:
        print(erro("openpyxl não está instalado. Instale com: pip install openpyxl"))
        sys.exit(1)

    if not os.path.exists(caminho):
        print(erro(f"Arquivo não encontrado: {caminho}"))
        sys.exit(1)

    print(f"\n{Cor.CINZA}Carregando {caminho}...{Cor.RESET}")
    wb = load_workbook(caminho, data_only=True, read_only=True)

    if ABA not in wb.sheetnames:
        print(erro(f"Aba '{ABA}' não encontrada. Abas disponíveis: {wb.sheetnames}"))
        sys.exit(1)

    ws = wb[ABA]

    # Lê checks existentes (D5, E5, D6, E6)
    checks_existentes = {}
    wb_formulas = load_workbook(caminho, data_only=True)
    ws_f = wb_formulas[ABA]
    checks_existentes["tir_valor"] = ws_f.cell(row=5, column=4).value
    checks_existentes["tir_status"] = ws_f.cell(row=5, column=5).value
    checks_existentes["dep_valor"] = ws_f.cell(row=6, column=4).value
    checks_existentes["dep_status"] = ws_f.cell(row=6, column=5).value
    wb_formulas.close()

    # Extrai dados das linhas 9 a 583
    dados = {}
    for row in ws.iter_rows(min_row=LINHA_INICIO, max_row=LINHA_FIM, min_col=1, max_col=12):
        r = row[0].row
        dados[r] = {
            "B": row[COL["B"] - 1].value,  # Mês/Ano
            "E": _num(row[COL["E"] - 1].value),
            "F": _num(row[COL["F"] - 1].value),
            "H": _num(row[COL["H"] - 1].value),
            "I": _num(row[COL["I"] - 1].value),
            "J": _num(row[COL["J"] - 1].value),
        }

    wb.close()
    print(f"{Cor.CINZA}Lidas {len(dados)} linhas da aba {ABA} (linhas {LINHA_INICIO} a {LINHA_FIM}){Cor.RESET}\n")
    return dados, checks_existentes


def _num(valor):
    """Converte valor para float, tratando None como 0."""
    if valor is None:
        return 0.0
    try:
        return float(valor)
    except (ValueError, TypeError):
        return 0.0


# ══════════════════════════════════════════════════════
# CHECKS
# ══════════════════════════════════════════════════════

def executar_checks(dados, checks_existentes):
    """Executa todos os 7 checks globais + detalhe linha a linha."""

    resultados_globais = []
    detalhe = []

    # ── Check 1: J = F − I ──────────────────────────
    erros_c1 = []
    for r in range(LINHA_INICIO, LINHA_FIM + 1):
        d = dados[r]
        diff = d["J"] - (d["F"] - d["I"])
        if abs(diff) > TOLERANCIA:
            erros_c1.append((r, diff))

    resultados_globais.append({
        "check": "1. Inv. Líquido = Inv. Bruto Acum. − Dep. Acum. (J = F − I)",
        "valor": f"{len(erros_c1)} divergências",
        "ok": len(erros_c1) == 0,
        "linhas_erro": erros_c1,
    })

    # ── Check 2: Acumulado Inv. Bruto (F = E + F anterior) ──
    erros_c2 = []
    for r in range(LINHA_INICIO + 1, LINHA_FIM + 1):
        d = dados[r]
        d_prev = dados[r - 1]
        esperado = d["E"] + d_prev["F"]
        diff = d["F"] - esperado
        if abs(diff) > TOLERANCIA:
            erros_c2.append((r, diff))

    resultados_globais.append({
        "check": "2. Acumulado correto do Inv. Bruto (F = E + F anterior)",
        "valor": f"{len(erros_c2)} divergências",
        "ok": len(erros_c2) == 0,
        "linhas_erro": erros_c2,
    })

    # ── Check 3: Acumulado Dep. Corrigida (I = H + I anterior) ──
    erros_c3 = []
    for r in range(LINHA_INICIO + 1, LINHA_FIM + 1):
        d = dados[r]
        d_prev = dados[r - 1]
        esperado = d["H"] + d_prev["I"]
        diff = d["I"] - esperado
        if abs(diff) > TOLERANCIA:
            erros_c3.append((r, diff))

    resultados_globais.append({
        "check": "3. Acumulado correto da Dep. Corrigida (I = H + I anterior)",
        "valor": f"{len(erros_c3)} divergências",
        "ok": len(erros_c3) == 0,
        "linhas_erro": erros_c3,
    })

    # ── Check 4: J ≥ 0 ──────────────────────────────
    erros_c4 = []
    for r in range(LINHA_INICIO, LINHA_FIM + 1):
        d = dados[r]
        if d["J"] < -TOLERANCIA:
            erros_c4.append((r, d["J"]))

    resultados_globais.append({
        "check": "4. Inv. Líquido ≥ 0 em todas as linhas",
        "valor": f"{len(erros_c4)} linhas negativas",
        "ok": len(erros_c4) == 0,
        "linhas_erro": erros_c4,
    })

    # ── Check 5: J583 = 0 (convergência) ────────────
    j_final = dados[LINHA_FIM]["J"]
    resultados_globais.append({
        "check": "5. Convergência final: J583 = 0 (ativo totalmente depreciado)",
        "valor": f"{j_final:,.4f}",
        "ok": abs(j_final) < TOLERANCIA,
        "linhas_erro": [],
    })

    # ── Check 6: TIR = 20% ──────────────────────────
    tir = checks_existentes.get("tir_valor")
    tir_status = checks_existentes.get("tir_status", "?")
    tir_display = f"{tir:.2%}" if tir is not None else "N/D"
    resultados_globais.append({
        "check": "6. TIR = 20% (MARGEM!D5)",
        "valor": f"{tir_display} (status original: {tir_status})",
        "ok": tir_status == "OK",
        "linhas_erro": [],
    })

    # ── Check 7: Depreciação total = 0 ──────────────
    dep = checks_existentes.get("dep_valor")
    dep_status = checks_existentes.get("dep_status", "?")
    dep_display = f"{dep:,.2f}" if dep is not None else "N/D"
    resultados_globais.append({
        "check": "7. Depreciação total = 0 (MARGEM!D6)",
        "valor": f"{dep_display} (status original: {dep_status})",
        "ok": dep_status == "OK",
        "linhas_erro": [],
    })

    # ── Detalhe linha a linha ────────────────────────
    for r in range(LINHA_INICIO, LINHA_FIM + 1):
        d = dados[r]
        mes = d["B"]
        if isinstance(mes, datetime):
            mes_str = mes.strftime("%b/%Y")
        elif mes is not None:
            mes_str = str(mes)
        else:
            mes_str = f"Linha {r}"

        diff_ji = d["J"] - (d["F"] - d["I"])
        check_ji = abs(diff_ji) <= TOLERANCIA
        check_neg = d["J"] >= -TOLERANCIA

        if r == LINHA_INICIO:
            check_acum_f = None  # sem linha anterior
            check_acum_i = None
        else:
            d_prev = dados[r - 1]
            check_acum_f = abs(d["F"] - (d["E"] + d_prev["F"])) <= TOLERANCIA
            check_acum_i = abs(d["I"] - (d["H"] + d_prev["I"])) <= TOLERANCIA

        detalhe.append({
            "linha": r,
            "mes": mes_str,
            "check_ji": check_ji,
            "check_acum_f": check_acum_f,
            "check_acum_i": check_acum_i,
            "check_neg": check_neg,
            "diferenca": diff_ji,
        })

    return resultados_globais, detalhe


# ══════════════════════════════════════════════════════
# RELATÓRIO NO TERMINAL
# ══════════════════════════════════════════════════════

def imprimir_relatorio(resultados_globais, detalhe, mostrar_tudo=False):
    """Imprime o relatório colorido no terminal."""

    linha_sep = "═" * 72

    print(titulo(f"╔{linha_sep}╗"))
    print(titulo(f"║{'RELATÓRIO DE AUDITORIA — Aba MARGEM':^72}║"))
    print(titulo(f"║{f'Executado em {datetime.now().strftime("%d/%m/%Y %H:%M:%S")}':^72}║"))
    print(titulo(f"╚{linha_sep}╝"))

    # ── Seção 1: Checks globais ──
    print(f"\n{titulo('SEÇÃO 1 — CHECKS GLOBAIS')}")
    print(f"{'─' * 72}")

    total_ok = 0
    total_checks = len(resultados_globais)

    for r in resultados_globais:
        status = ok("✓ OK") if r["ok"] else erro("✗ ERRO")
        total_ok += 1 if r["ok"] else 0
        print(f"  {status}  {r['check']}")
        print(f"        {Cor.CINZA}Valor: {r['valor']}{Cor.RESET}")

        if r["linhas_erro"]:
            primeiros = r["linhas_erro"][:5]
            for linha, val in primeiros:
                print(f"        {erro(f'  → Linha {linha}: diferença = {val:,.4f}')}")
            if len(r["linhas_erro"]) > 5:
                print(f"        {aviso(f'  ... e mais {len(r["linhas_erro"]) - 5} linhas')}")
        print()

    # Resumo
    cor_resumo = Cor.VERDE if total_ok == total_checks else Cor.VERMELHO
    print(f"{'─' * 72}")
    print(f"  {cor_resumo}{Cor.NEGRITO}RESULTADO: {total_ok}/{total_checks} checks OK{Cor.RESET}")
    if total_ok == total_checks:
        print(f"  {ok('✓ Planilha consistente — nenhuma divergência encontrada')}")
    else:
        print(f"  {erro(f'✗ {total_checks - total_ok} check(s) com problemas — verificar detalhes acima')}")

    # ── Seção 2: Detalhe ──
    erros_detalhe = [d for d in detalhe if not all([
        d["check_ji"],
        d["check_acum_f"] is None or d["check_acum_f"],
        d["check_acum_i"] is None or d["check_acum_i"],
        d["check_neg"],
    ])]

    print(f"\n{titulo('SEÇÃO 2 — DETALHE LINHA A LINHA')}")
    print(f"{'─' * 72}")

    if not erros_detalhe and not mostrar_tudo:
        print(f"  {ok('✓ Todas as 575 linhas estão OK — nenhum erro no detalhe')}")
        print(f"  {Cor.CINZA}(use --detalhe para ver todas as linhas){Cor.RESET}")
        return

    linhas_mostrar = detalhe if mostrar_tudo else erros_detalhe

    if not mostrar_tudo and erros_detalhe:
        print(f"  {erro(f'Mostrando {len(erros_detalhe)} linha(s) com erro:')}\n")

    header = f"  {'Linha':>5}  {'Mês/Ano':<10}  {'J=F-I':^7}  {'Acum.F':^7}  {'Acum.I':^7}  {'J≥0':^7}  {'Diferença':>12}"
    print(f"{Cor.NEGRITO}{header}{Cor.RESET}")
    print(f"  {'─' * 66}")

    for d in linhas_mostrar:
        s_ji = ok("OK") if d["check_ji"] else erro("ERRO")
        s_af = "—" if d["check_acum_f"] is None else (ok("OK") if d["check_acum_f"] else erro("ERRO"))
        s_ai = "—" if d["check_acum_i"] is None else (ok("OK") if d["check_acum_i"] else erro("ERRO"))
        s_neg = ok("OK") if d["check_neg"] else erro("ERRO")

        # Compensar caracteres ANSI na largura
        pad = 10  # cada cor OK/ERRO adiciona ~10 chars invisíveis
        print(f"  {d['linha']:>5}  {d['mes']:<10}  {s_ji:^{7+pad}}  {s_af:^{7+pad}}  {s_ai:^{7+pad}}  {s_neg:^{7+pad}}  {d['diferenca']:>12,.4f}")

    print(f"\n  {Cor.CINZA}Total: {len(detalhe)} linhas verificadas, {len(erros_detalhe)} com erro{Cor.RESET}")


# ══════════════════════════════════════════════════════
# EXPORTAÇÃO CSV
# ══════════════════════════════════════════════════════

def exportar_csv(resultados_globais, detalhe, caminho_csv):
    """Exporta o relatório completo para CSV."""
    import csv

    with open(caminho_csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")

        # Cabeçalho geral
        w.writerow(["AUDITORIA — Planilha Margem Regulatória"])
        w.writerow([f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"])
        w.writerow([])

        # Checks globais
        w.writerow(["SEÇÃO 1 — CHECKS GLOBAIS"])
        w.writerow(["Check", "Valor encontrado", "Status"])
        for r in resultados_globais:
            status = "OK" if r["ok"] else "ERRO"
            w.writerow([r["check"], r["valor"], status])
        w.writerow([])

        # Detalhe
        w.writerow(["SEÇÃO 2 — DETALHE LINHA A LINHA"])
        w.writerow(["Linha MARGEM", "Mês/Ano", "Check J=F-I", "Check Acum.F", "Check Acum.I", "J≥0?", "Diferença"])
        for d in detalhe:
            def _s(v):
                if v is None: return "—"
                return "OK" if v else "ERRO"

            w.writerow([
                d["linha"],
                d["mes"],
                _s(d["check_ji"]),
                _s(d["check_acum_f"]),
                _s(d["check_acum_i"]),
                _s(d["check_neg"]),
                f"{d['diferenca']:.4f}",
            ])

    print(f"\n  {ok(f'✓ Relatório CSV exportado: {caminho_csv}')}")


# ══════════════════════════════════════════════════════
# EXPORTAÇÃO PARA ABA NO EXCEL
# ══════════════════════════════════════════════════════

def exportar_excel(arquivo_origem, resultados_globais, detalhe, caminho_saida=None):
    """Escreve uma aba 'AUDITORIA' colorida numa CÓPIA do arquivo Excel.

    Preserva o arquivo original. Por padrão grava em
    'NomeDaPlanilha_auditada.xlsx' na mesma pasta. Retorna o caminho gerado.
    """
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    if caminho_saida is None:
        base, ext = os.path.splitext(arquivo_origem)
        caminho_saida = f"{base}_auditada{ext}"

    # Carrega o arquivo original (mantém todas as abas e fórmulas)
    wb = load_workbook(arquivo_origem)

    # Remove aba AUDITORIA antiga, se existir (re-execução)
    if "AUDITORIA" in wb.sheetnames:
        del wb["AUDITORIA"]
    ws = wb.create_sheet("AUDITORIA", 0)  # insere como primeira aba

    # ── Estilos ──
    verde = PatternFill("solid", fgColor="C6EFCE")
    vermelho = PatternFill("solid", fgColor="FFC7CE")
    cinza_cab = PatternFill("solid", fgColor="44546A")
    cinza_claro = PatternFill("solid", fgColor="D9D9D9")
    fonte_titulo = Font(bold=True, size=14, color="FFFFFF")
    fonte_cab = Font(bold=True, color="FFFFFF")
    fonte_negr = Font(bold=True)
    txt_verde = Font(bold=True, color="006100")
    txt_vermelho = Font(bold=True, color="9C0006")
    centro = Alignment(horizontal="center", vertical="center")
    borda_fina = Border(*[Side(style="thin", color="BFBFBF")] * 4)

    todas_ok = all(r["ok"] for r in resultados_globais)

    # ── Cabeçalho ──
    ws.merge_cells("A1:G1")
    ws["A1"] = "RELATÓRIO DE AUDITORIA — Aba MARGEM"
    ws["A1"].font = fonte_titulo
    ws["A1"].alignment = centro
    ws["A1"].fill = cinza_cab
    ws.row_dimensions[1].height = 24

    ws.merge_cells("A2:G2")
    ws["A2"] = f"Arquivo: {os.path.basename(arquivo_origem)}  |  Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    ws["A2"].alignment = centro

    ws.merge_cells("A3:G3")
    n_ok = sum(1 for r in resultados_globais if r["ok"])
    ws["A3"] = ("✓ PLANILHA CONSISTENTE — todos os checks OK" if todas_ok
                else f"✗ {len(resultados_globais) - n_ok} CHECK(S) COM PROBLEMA — verificar abaixo")
    ws["A3"].font = txt_verde if todas_ok else txt_vermelho
    ws["A3"].fill = verde if todas_ok else vermelho
    ws["A3"].alignment = centro
    ws.row_dimensions[3].height = 20

    # ── Seção 1: Checks globais ──
    lin = 5
    ws.cell(lin, 1, "SEÇÃO 1 — CHECKS GLOBAIS").font = fonte_negr
    lin += 1
    for c, txt in enumerate(["Check", "Valor encontrado", "Status"], start=1):
        cel = ws.cell(lin, c, txt)
        cel.font = fonte_cab
        cel.fill = cinza_cab
        cel.alignment = centro
    ws.merge_cells(start_row=lin, start_column=1, end_row=lin, end_column=5)
    lin += 1
    for r in resultados_globais:
        ws.merge_cells(start_row=lin, start_column=1, end_row=lin, end_column=5)
        ws.cell(lin, 1, r["check"]).border = borda_fina
        ws.cell(lin, 6, r["valor"]).border = borda_fina
        cel_status = ws.cell(lin, 7, "OK" if r["ok"] else "ERRO")
        cel_status.fill = verde if r["ok"] else vermelho
        cel_status.font = txt_verde if r["ok"] else txt_vermelho
        cel_status.alignment = centro
        cel_status.border = borda_fina
        lin += 1

    # ── Seção 2: Detalhe linha a linha ──
    lin += 1
    ws.cell(lin, 1, "SEÇÃO 2 — DETALHE LINHA A LINHA").font = fonte_negr
    lin += 1
    cabecalhos = ["Linha", "Mês/Ano", "Check J=F-I", "Check Acum.F", "Check Acum.I", "J≥0?", "Diferença"]
    for c, txt in enumerate(cabecalhos, start=1):
        cel = ws.cell(lin, c, txt)
        cel.font = fonte_cab
        cel.fill = cinza_cab
        cel.alignment = centro
    lin += 1
    linha_cabecalho_detalhe = lin - 1

    def _pintar(cel, valor):
        """Pinta a célula conforme o status (None = não aplicável)."""
        if valor is None:
            cel.value = "—"
            cel.alignment = centro
        else:
            cel.value = "OK" if valor else "ERRO"
            cel.fill = verde if valor else vermelho
            cel.font = txt_verde if valor else txt_vermelho
            cel.alignment = centro

    for d in detalhe:
        ws.cell(lin, 1, d["linha"]).alignment = centro
        ws.cell(lin, 2, d["mes"]).alignment = centro
        _pintar(ws.cell(lin, 3), d["check_ji"])
        _pintar(ws.cell(lin, 4), d["check_acum_f"])
        _pintar(ws.cell(lin, 5), d["check_acum_i"])
        _pintar(ws.cell(lin, 6), d["check_neg"])
        ws.cell(lin, 7, round(d["diferenca"], 4)).alignment = centro
        lin += 1

    # ── Larguras e congelamento ──
    larguras = {"A": 14, "B": 12, "C": 13, "D": 14, "E": 14, "F": 12, "G": 14}
    for col, larg in larguras.items():
        ws.column_dimensions[col].width = larg
    ws.freeze_panes = ws.cell(row=linha_cabecalho_detalhe + 1, column=1)

    wb.save(caminho_saida)
    wb.close()
    return caminho_saida


# ══════════════════════════════════════════════════════
# DESCOBERTA / SELEÇÃO DE PLANILHAS
# ══════════════════════════════════════════════════════

def descobrir_planilhas():
    """Lista os .xlsx da pasta do script que possuem a aba MARGEM."""
    from openpyxl import load_workbook

    pasta = os.path.dirname(os.path.abspath(__file__))
    encontradas = []
    for nome in sorted(os.listdir(pasta)):
        if not nome.lower().endswith(".xlsx") or nome.startswith("~$"):
            continue
        caminho = os.path.join(pasta, nome)
        try:
            wb = load_workbook(caminho, read_only=True)
            tem_margem = ABA in wb.sheetnames
            wb.close()
        except Exception:
            tem_margem = False
        if tem_margem:
            encontradas.append(nome)
    return encontradas


def escolher_planilhas(disponiveis):
    """Mostra um menu e retorna a lista de planilhas escolhidas."""
    print(titulo("\nPlanilhas encontradas (com aba MARGEM):"))
    for i, nome in enumerate(disponiveis, start=1):
        print(f"  {Cor.NEGRITO}{i}{Cor.RESET}. {nome}")
    print(f"  {Cor.NEGRITO}0{Cor.RESET}. {aviso('Todas as planilhas acima')}")

    escolha = input(f"\nDigite o número (0 = todas) e Enter: ").strip()

    if escolha == "" or escolha == "0":
        return list(disponiveis)
    try:
        idx = int(escolha)
        if 1 <= idx <= len(disponiveis):
            return [disponiveis[idx - 1]]
    except ValueError:
        pass
    print(erro("Opção inválida — auditando todas."))
    return list(disponiveis)


def auditar_uma(arquivo, exportar, mostrar_tudo, excel=False):
    """Audita uma planilha e devolve True se passou em todos os checks."""
    dados, checks_existentes = carregar_planilha(arquivo)
    resultados_globais, detalhe = executar_checks(dados, checks_existentes)
    imprimir_relatorio(resultados_globais, detalhe, mostrar_tudo)

    if exportar:
        nome_csv = os.path.splitext(arquivo)[0] + "_auditoria.csv"
        exportar_csv(resultados_globais, detalhe, nome_csv)

    if excel:
        saida = exportar_excel(arquivo, resultados_globais, detalhe)
        print(f"\n  {ok(f'✓ Aba AUDITORIA gravada em: {saida}')}")

    return all(r["ok"] for r in resultados_globais)


# ══════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════

def main():
    # Detecta se está redirecionando output (desativa cores)
    if not sys.stdout.isatty():
        Cor.desativar()

    # Parse args
    args = sys.argv[1:]
    arquivo = None
    exportar = False
    mostrar_tudo = False
    excel = False

    for arg in args:
        if arg == "--csv":
            exportar = True
        elif arg == "--excel":
            excel = True
        elif arg == "--detalhe":
            mostrar_tudo = True
        elif not arg.startswith("--"):
            arquivo = arg

    # Define quais planilhas auditar
    if arquivo is not None:
        # Arquivo explícito por argumento
        alvos = [arquivo]
    else:
        # Sem argumento (ex.: botão play): menu interativo
        disponiveis = descobrir_planilhas()
        if not disponiveis:
            print(erro(f"Nenhum .xlsx com aba '{ABA}' encontrado na pasta."))
            sys.exit(1)

        if sys.stdin and sys.stdin.isatty():
            alvos = escolher_planilhas(disponiveis)
        else:
            # Sem terminal interativo: audita todas
            print(aviso("Sem entrada interativa — auditando todas as planilhas."))
            alvos = disponiveis

    # Executa para cada alvo
    resultados = []
    for alvo in alvos:
        passou = auditar_uma(alvo, exportar, mostrar_tudo, excel)
        resultados.append((alvo, passou))

    # Resumo final quando há mais de uma planilha
    if len(resultados) > 1:
        print(f"\n{titulo('RESUMO GERAL')}")
        print(f"{'─' * 72}")
        for nome, passou in resultados:
            status = ok("✓ OK") if passou else erro("✗ ERRO")
            print(f"  {status}  {nome}")

    # Exit code: 0 se todas OK, 1 se alguma tem erros
    todas_ok = all(passou for _, passou in resultados)
    sys.exit(0 if todas_ok else 1)


if __name__ == "__main__":
    main()