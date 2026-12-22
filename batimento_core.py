# -*- coding: utf-8 -*-
"""
batimento_core.py
==================
Lógica de negócio do Batimento de Remessas (conversão das macros VBA),
independente de interface. Usada pela GUI (batimento_gui.py).

Equivalente às macros:
- BatimentoRemessasporCPF.Comparar_Remessas_Historico
- BatimentoRemessasporContrato.Comparar_Remessas_Historico_Contrato
"""

import os
import re
from collections import defaultdict
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


class BatimentoCancelado(Exception):
    """Levantada quando o usuário cancela a execução pela GUI."""
    pass


# ============================================================
# FUNÇÕES AUXILIARES (comuns às duas macros)
# ============================================================

def extrair_data_do_nome(nome_arquivo: str) -> datetime:
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", nome_arquivo)
    if m:
        dia, mes, ano = m.groups()
        try:
            return datetime(int(ano), int(mes), int(dia))
        except ValueError:
            pass
    return datetime(1900, 1, 1)


def buscar_arquivos_periodo(pasta: str, data_inicial: datetime, data_final: datetime):
    encontrados = []
    for raiz, _, arquivos in os.walk(pasta):
        for nome in arquivos:
            if nome.lower().startswith("remessa") and nome.lower().endswith(".csv"):
                data_arq = extrair_data_do_nome(nome)
                if data_inicial <= data_arq <= data_final and data_arq > datetime(1900, 1, 1):
                    encontrados.append((os.path.join(raiz, nome), data_arq))
    encontrados.sort(key=lambda x: x[1], reverse=True)
    return encontrados


def normaliza_cpf(valor) -> str:
    return re.sub(r"\D", "", str(valor or ""))


def limpa_texto(valor) -> str:
    txt = str(valor if valor is not None else "")
    txt = txt.replace('="', "").replace('"', "")
    return txt.strip()


def ajustar_flag(valor) -> str:
    txt = str(valor or "").strip().upper()
    if txt == "S":
        return "Judicial"
    if txt == "N":
        return "Extrajudicial"
    return txt


def ler_linhas(caminho: str, encoding: str):
    with open(caminho, "r", encoding=encoding, errors="replace") as f:
        conteudo = f.read()
    return conteudo.replace("\r\n", "\n").split("\n")


def ler_cabecalho_e_linhas_completas(caminho: str, encoding: str):
    """
    Lê o CSV preservando TODAS as colunas originais (sem descartar nenhuma).
    Retorna (headers_originais, lista_de_linhas) onde cada linha é uma lista de
    valores já limpos (LimpaTexto), alinhada com headers_originais.
    """
    linhas = ler_linhas(caminho, encoding)
    if len(linhas) < 2 or not linhas[0].strip():
        return [], []

    headers = [h.strip() for h in linhas[0].split(";")]
    n_col = len(headers)

    linhas_dados = []
    for linha in linhas[1:]:
        if not linha.strip():
            continue
        partes = linha.split(";")
        # normaliza tamanho da linha ao número de colunas do cabeçalho
        if len(partes) < n_col:
            partes = partes + [""] * (n_col - len(partes))
        elif len(partes) > n_col:
            partes = partes[:n_col]
        linhas_dados.append([limpa_texto(p) for p in partes])

    return headers, linhas_dados


def preparar_planilha(wb: Workbook, nome: str, cabecalho: list, limpar: bool):
    if nome in wb.sheetnames:
        if limpar:
            wb.remove(wb[nome])
            ws = wb.create_sheet(nome)
            sheet_nova = True
        else:
            ws = wb[nome]
            sheet_nova = ws.max_row == 1 and all(
                c.value is None for c in next(ws.iter_rows(min_row=1, max_row=1))
            )
    else:
        ws = wb.create_sheet(nome)
        sheet_nova = True

    if sheet_nova:
        # Grava o cabeçalho célula a célula (evitar ws.cell() + ws.append() juntos,
        # pois isso faz o openpyxl "pular" a linha 1 em planilhas novas).
        for col_idx, valor in enumerate(cabecalho, start=1):
            ws.cell(row=1, column=col_idx, value=valor)

    return ws


def gerar_resumo(wb: Workbook, ws_ent, ws_sai, data_inicial, data_final):
    """
    Substitui a Tabela Dinâmica do Excel por tabelas nativas do Excel (com filtro)
    de contagem Cooperativa x Flag, com cabeçalho azul, linha de Total em cinza no
    rodapé e título em destaque (tamanho 20, negrito).
    """
    COR_CABECALHO = "1F4E79"  # azul escuro
    COR_TOTAL = "D9D9D9"      # cinza claro

    nome_aba = "Resultados"
    if nome_aba in wb.sheetnames:
        wb.remove(wb[nome_aba])
    ws_res = wb.create_sheet(nome_aba)

    ws_res["A1"] = f"Período analisado: {data_inicial:%d/%m/%Y} até {data_final:%d/%m/%Y}"

    def contagem(ws):
        cont = defaultdict(lambda: defaultdict(int))
        flags = set()
        for linha in ws.iter_rows(min_row=2, values_only=True):
            if not linha or linha[0] is None:
                continue
            coop, flag = linha[1], linha[2]
            cont[coop][flag] += 1
            flags.add(flag)
        return cont, sorted(f for f in flags if f is not None)

    def escrever_tabela(cont, flags, linha_ini, col_ini, titulo, nome_tabela):
        col_total = col_ini + 1 + len(flags)

        # Título em destaque
        cel_titulo = ws_res.cell(row=linha_ini - 2, column=col_ini, value=titulo)
        cel_titulo.font = Font(size=20, bold=True)

        # Cabeçalho
        ws_res.cell(row=linha_ini, column=col_ini, value="Cooperativa")
        for j, flag in enumerate(flags):
            ws_res.cell(row=linha_ini, column=col_ini + 1 + j, value=flag)
        ws_res.cell(row=linha_ini, column=col_total, value="Total")

        fill_cabecalho = PatternFill(start_color=COR_CABECALHO, end_color=COR_CABECALHO, fill_type="solid")
        for col in range(col_ini, col_total + 1):
            celula = ws_res.cell(row=linha_ini, column=col)
            celula.fill = fill_cabecalho
            celula.font = Font(bold=True, color="FFFFFF")
            celula.alignment = Alignment(horizontal="center")

        # Linhas de dados (uma por cooperativa)
        coops_ordenadas = sorted(k for k in cont.keys() if k is not None)
        totais_coluna = [0] * len(flags)
        total_geral = 0

        for i, coop in enumerate(coops_ordenadas, start=1):
            ws_res.cell(row=linha_ini + i, column=col_ini, value=coop)
            total_linha = 0
            for j, flag in enumerate(flags):
                qtd = cont[coop].get(flag, 0)
                ws_res.cell(row=linha_ini + i, column=col_ini + 1 + j, value=qtd)
                total_linha += qtd
                totais_coluna[j] += qtd
            ws_res.cell(row=linha_ini + i, column=col_total, value=total_linha)
            total_geral += total_linha

        # Linha de Total (rodapé, em cinza)
        linha_total = linha_ini + len(coops_ordenadas) + 1
        ws_res.cell(row=linha_total, column=col_ini, value="Total")
        for j, valor in enumerate(totais_coluna):
            ws_res.cell(row=linha_total, column=col_ini + 1 + j, value=valor)
        ws_res.cell(row=linha_total, column=col_total, value=total_geral)

        fill_total = PatternFill(start_color=COR_TOTAL, end_color=COR_TOTAL, fill_type="solid")
        for col in range(col_ini, col_total + 1):
            celula = ws_res.cell(row=linha_total, column=col)
            celula.fill = fill_total
            celula.font = Font(bold=True)

        # Tabela nativa do Excel (com filtro no cabeçalho), só se houver linhas de dados
        if coops_ordenadas:
            ref = f"{get_column_letter(col_ini)}{linha_ini}:{get_column_letter(col_total)}{linha_total}"
            tabela = Table(displayName=nome_tabela, ref=ref)
            tabela.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium9", showFirstColumn=False, showLastColumn=False,
                showRowStripes=True, showColumnStripes=False,
            )
            ws_res.add_table(tabela)

        # Larguras de coluna confortáveis
        ws_res.column_dimensions[get_column_letter(col_ini)].width = 20
        for col in range(col_ini + 1, col_total + 1):
            ws_res.column_dimensions[get_column_letter(col)].width = 14

    cont_ent, flags_ent = contagem(ws_ent)
    cont_sai, flags_sai = contagem(ws_sai)

    escrever_tabela(cont_ent, flags_ent, 5, 1, "Entrou na Base", "TabelaEntrouBase")
    escrever_tabela(cont_sai, flags_sai, 5, 8, "Saiu da Base", "TabelaSaiuBase")


# ============================================================
# RELATÓRIO COMPLETO (todas as colunas originais da remessa)
# ============================================================

def _indice_col_cpf(headers_upper: list) -> int:
    for i, col in enumerate(headers_upper):
        if "CPF" in col:
            return i
    return -1


def _indice_col_contrato(headers_upper: list) -> int:
    for i, col in enumerate(headers_upper):
        if col in ("CONTRATOFINAL", "CONTRATO FINAL", "CONTRATO_FINAL"):
            return i
    return -1


def _obter_relatorio_completo(caminho: str, encoding: str, cache: dict, indice_finder, normalizador):
    """
    Lê (com cache por caminho de arquivo) todas as colunas originais do CSV e monta
    um dict {chave_normalizada: linha_completa (lista de valores)}.
    Retorna (headers_originais, dict_chave_para_linha).
    """
    if caminho in cache:
        return cache[caminho]

    headers, linhas = ler_cabecalho_e_linhas_completas(caminho, encoding)
    headers_upper = [h.upper() for h in headers]
    idx = indice_finder(headers_upper)

    dict_completo = {}
    if idx != -1:
        for linha in linhas:
            chave = normalizador(linha[idx])
            if chave and chave not in dict_completo:
                dict_completo[chave] = linha

    resultado = (headers, dict_completo)
    cache[caminho] = resultado
    return resultado


def escrever_relatorio_completo(wb: Workbook, nome_aba: str, registros: list):
    """
    Escreve uma aba com TODAS as colunas originais encontradas nos registros,
    mais as colunas de controle (Data Evento, Tipo, Arquivo Origem).
    `registros` é uma lista de dicts {nome_coluna: valor}.
    """
    if nome_aba in wb.sheetnames:
        wb.remove(wb[nome_aba])
    ws = wb.create_sheet(nome_aba)

    if not registros:
        ws.cell(row=1, column=1, value="Nenhum registro no período informado.")
        return ws

    colunas = []
    vistas = set()
    for reg in registros:
        for col in reg.keys():
            if col not in vistas:
                vistas.add(col)
                colunas.append(col)

    for j, col in enumerate(colunas, start=1):
        ws.cell(row=1, column=j, value=col)

    for i, reg in enumerate(registros, start=2):
        for j, col in enumerate(colunas, start=1):
            ws.cell(row=i, column=j, value=reg.get(col, ""))

    return ws


# ============================================================
# BATIMENTO POR CPF/CNPJ
# ============================================================

def ler_arquivo_para_dict_cpf(caminho: str, encoding: str, log) -> dict:
    linhas = ler_linhas(caminho, encoding)
    dados = {}

    if len(linhas) < 2 or not linhas[0].strip():
        return dados

    cabecalho = [c.strip().upper() for c in linhas[0].split(";")]
    col_cpf = col_coop = col_flag = col_flagvip = -1

    for i, col in enumerate(cabecalho):
        if "CPF" in col:
            col_cpf = i
        if "COOPERATIVA" in col:
            col_coop = i
        if col == "FLAG JUDICIAL":
            col_flag = i
        if col == "FLAG VIP":
            col_flagvip = i

    if -1 in (col_cpf, col_coop, col_flag, col_flagvip):
        log(f"[AVISO] Colunas obrigatórias não encontradas em: {caminho}")
        return dados

    for linha in linhas[1:]:
        if not linha.strip():
            continue
        partes = linha.split(";")
        if len(partes) > col_flagvip:
            cpf = normaliza_cpf(partes[col_cpf])
            if cpf:
                coop = limpa_texto(partes[col_coop])
                flag = ajustar_flag(limpa_texto(partes[col_flag]))
                flagvip = limpa_texto(partes[col_flagvip]).upper()
                dados[cpf] = (coop, flag, flagvip)

    return dados


def comparar_remessas_cpf(
    pasta: str,
    arquivo_saida: str,
    data_inicial: datetime,
    data_final: datetime,
    encoding: str = "latin-1",
    log=print,
    progress=lambda atual, total: None,
    stop_event=None,
    gerar_relatorio_completo: bool = True,
):
    """
    Executa o batimento por CPF/CNPJ. Retorna um dict com o resumo da execução.
    `log(msg)` é chamado para reportar progresso.
    `progress(atual, total)` é chamado a cada par de arquivos processado.
    `stop_event` (threading.Event) permite cancelar entre iterações.
    `gerar_relatorio_completo` adiciona abas extras com TODAS as colunas originais
    da remessa (não só as usadas na comparação) para quem entrou/saiu.
    """
    if data_final < data_inicial:
        raise ValueError("A data final não pode ser menor que a data inicial.")

    log("Buscando arquivos remessa*.csv no período informado...")
    arquivos = buscar_arquivos_periodo(pasta, data_inicial, data_final)
    if len(arquivos) < 2:
        raise ValueError("Não há arquivos suficientes no período informado (mínimo 2).")

    log(f"{len(arquivos)} arquivo(s) encontrado(s). Processando...")

    wb = load_workbook(arquivo_saida) if os.path.exists(arquivo_saida) else Workbook()
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1:
        wb.remove(wb["Sheet"])

    cabecalho = ["CPF/CNPJ", "Cooperativa", "Flag", "Flag VIP", "Data Evento", "Tipo"]
    ws_ent = preparar_planilha(wb, "CPFs CNPjs que Entraram", cabecalho, limpar=True)
    ws_sai = preparar_planilha(wb, "CPFs CNPjs que sairam", cabecalho, limpar=True)
    ws_hist = preparar_planilha(wb, "Historico CPFs", cabecalho, limpar=False)

    historico_existente = set()
    for linha in ws_hist.iter_rows(min_row=2, values_only=True):
        if linha and linha[0] is not None:
            cpf, _, _, _, data_evt, tipo = linha[:6]
            data_evt = data_evt.date() if hasattr(data_evt, "date") else data_evt
            historico_existente.add((str(cpf), tipo, data_evt))

    cache_completo = {}
    registros_entraram_completo = []
    registros_sairam_completo = []

    total_entraram = 0
    total_sairam = 0
    total_pares = len(arquivos) - 1

    for i in range(total_pares):
        if stop_event is not None and stop_event.is_set():
            raise BatimentoCancelado()

        caminho_novo, data_evento = arquivos[i]
        caminho_antigo, _ = arquivos[i + 1]

        log(f"Comparando {os.path.basename(caminho_novo)}  x  {os.path.basename(caminho_antigo)}")

        dict_novo = ler_arquivo_para_dict_cpf(caminho_novo, encoding, log)
        dict_antigo = ler_arquivo_para_dict_cpf(caminho_antigo, encoding, log)

        if gerar_relatorio_completo:
            headers_novo, completo_novo = _obter_relatorio_completo(
                caminho_novo, encoding, cache_completo, _indice_col_cpf, normaliza_cpf
            )
            headers_antigo, completo_antigo = _obter_relatorio_completo(
                caminho_antigo, encoding, cache_completo, _indice_col_cpf, normaliza_cpf
            )

        for cpf, (coop, flag, flagvip) in dict_novo.items():
            if cpf not in dict_antigo:
                ws_ent.append([cpf, coop, flag, flagvip, data_evento, "Entrou"])
                total_entraram += 1
                chave = (cpf, "Entrou", data_evento.date())
                if chave not in historico_existente:
                    ws_hist.append([cpf, coop, flag, flagvip, data_evento, "Entrou"])
                    historico_existente.add(chave)

                if gerar_relatorio_completo:
                    linha_full = completo_novo.get(cpf)
                    if linha_full:
                        reg = dict(zip(headers_novo, linha_full))
                        reg["Data Evento"] = data_evento.strftime("%d/%m/%Y")
                        reg["Tipo"] = "Entrou"
                        reg["Arquivo Origem"] = os.path.basename(caminho_novo)
                        registros_entraram_completo.append(reg)

        for cpf, (coop, flag, flagvip) in dict_antigo.items():
            if cpf not in dict_novo:
                ws_sai.append([cpf, coop, flag, flagvip, data_evento, "Saiu"])
                total_sairam += 1
                chave = (cpf, "Saiu", data_evento.date())
                if chave not in historico_existente:
                    ws_hist.append([cpf, coop, flag, flagvip, data_evento, "Saiu"])
                    historico_existente.add(chave)

                if gerar_relatorio_completo:
                    linha_full = completo_antigo.get(cpf)
                    if linha_full:
                        reg = dict(zip(headers_antigo, linha_full))
                        reg["Data Evento"] = data_evento.strftime("%d/%m/%Y")
                        reg["Tipo"] = "Saiu"
                        reg["Arquivo Origem"] = os.path.basename(caminho_antigo)
                        registros_sairam_completo.append(reg)

        progress(i + 1, total_pares)

    log("Gerando resumo (Cooperativa x Flag)...")
    gerar_resumo(wb, ws_ent, ws_sai, data_inicial, data_final)

    if gerar_relatorio_completo:
        log("Gerando relatório completo (colunas originais da remessa)...")
        escrever_relatorio_completo(wb, "Entraram - Completo", registros_entraram_completo)
        escrever_relatorio_completo(wb, "Sairam - Completo", registros_sairam_completo)

    wb.save(arquivo_saida)
    log(f"Concluído! Arquivo salvo em: {os.path.abspath(arquivo_saida)}")

    return {
        "arquivos_comparados": len(arquivos),
        "entraram": total_entraram,
        "sairam": total_sairam,
        "arquivo_saida": os.path.abspath(arquivo_saida),
    }


# ============================================================
# BATIMENTO POR CONTRATO
# ============================================================

def ler_arquivo_para_dict_contrato(caminho: str, encoding: str, log) -> dict:
    linhas = ler_linhas(caminho, encoding)
    dados = {}

    if len(linhas) < 2 or not linhas[0].strip():
        return dados

    cabecalho = [c.strip().upper() for c in linhas[0].split(";")]
    col_contrato = col_coop = col_flag = col_flagvip = col_conta = col_cpfcnpj = -1

    for i, col in enumerate(cabecalho):
        if col in ("CONTRATOFINAL", "CONTRATO FINAL", "CONTRATO_FINAL"):
            col_contrato = i
        if "COOPERATIVA" in col:
            col_coop = i
        if col == "FLAG JUDICIAL":
            col_flag = i
        if col == "FLAG VIP":
            col_flagvip = i
        if col in ("CONTAFINAL", "CONTA FINAL", "CONTA_FINAL"):
            col_conta = i
        if col in ("CPF/CNPJ", "CPF_CNPJ", "CPFCNPJ") or "CPF" in col or "CNPJ" in col:
            col_cpfcnpj = i

    if -1 in (col_contrato, col_coop, col_flag, col_flagvip):
        log(
            f"[AVISO] Colunas obrigatórias não encontradas em: {caminho} "
            "(ContratoFinal, Cooperativa, Flag Judicial, Flag VIP)"
        )
        return dados

    for linha in linhas[1:]:
        if not linha.strip():
            continue
        partes = linha.split(";")
        if len(partes) > col_flagvip:
            contrato = limpa_texto(partes[col_contrato])
            if contrato and contrato not in dados:
                coop = limpa_texto(partes[col_coop])
                flag = ajustar_flag(limpa_texto(partes[col_flag]))
                flagvip = limpa_texto(partes[col_flagvip]).upper()
                conta = limpa_texto(partes[col_conta]) if 0 <= col_conta < len(partes) else ""
                cpfcnpj = limpa_texto(partes[col_cpfcnpj]) if 0 <= col_cpfcnpj < len(partes) else ""
                dados[contrato] = (coop, flag, flagvip, conta, cpfcnpj)

    return dados


def comparar_remessas_contrato(
    pasta: str,
    arquivo_saida: str,
    data_inicial: datetime,
    data_final: datetime,
    encoding: str = "latin-1",
    log=print,
    progress=lambda atual, total: None,
    stop_event=None,
    gerar_relatorio_completo: bool = True,
):
    if data_final < data_inicial:
        raise ValueError("A data final não pode ser menor que a data inicial.")

    log("Buscando arquivos remessa*.csv no período informado...")
    arquivos = buscar_arquivos_periodo(pasta, data_inicial, data_final)
    if len(arquivos) < 2:
        raise ValueError("Não há arquivos suficientes no período informado (mínimo 2).")

    log(f"{len(arquivos)} arquivo(s) encontrado(s). Processando...")

    wb = load_workbook(arquivo_saida) if os.path.exists(arquivo_saida) else Workbook()
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) == 1:
        wb.remove(wb["Sheet"])

    cabecalho = ["ContratoFinal", "Cooperativa", "Flag", "Flag VIP", "Data Evento",
                 "Tipo", "ContaFinal", "CPF/CNPJ"]
    ws_ent = preparar_planilha(wb, "Contratos que entraram", cabecalho, limpar=True)
    ws_sai = preparar_planilha(wb, "Contratos que sairam", cabecalho, limpar=True)
    ws_hist = preparar_planilha(wb, "Historico Contratos", cabecalho, limpar=False)

    historico_existente = set()
    for linha in ws_hist.iter_rows(min_row=2, values_only=True):
        if linha and linha[0] is not None:
            contrato = str(linha[0])
            data_evt = linha[4].date() if hasattr(linha[4], "date") else linha[4]
            tipo = linha[5]
            historico_existente.add((contrato, tipo, data_evt))

    cache_completo = {}
    registros_entraram_completo = []
    registros_sairam_completo = []

    total_entraram = 0
    total_sairam = 0
    total_pares = len(arquivos) - 1

    for i in range(total_pares):
        if stop_event is not None and stop_event.is_set():
            raise BatimentoCancelado()

        caminho_novo, data_evento = arquivos[i]
        caminho_antigo, _ = arquivos[i + 1]

        log(f"Comparando {os.path.basename(caminho_novo)}  x  {os.path.basename(caminho_antigo)}")

        dict_novo = ler_arquivo_para_dict_contrato(caminho_novo, encoding, log)
        dict_antigo = ler_arquivo_para_dict_contrato(caminho_antigo, encoding, log)

        if gerar_relatorio_completo:
            headers_novo, completo_novo = _obter_relatorio_completo(
                caminho_novo, encoding, cache_completo, _indice_col_contrato, limpa_texto
            )
            headers_antigo, completo_antigo = _obter_relatorio_completo(
                caminho_antigo, encoding, cache_completo, _indice_col_contrato, limpa_texto
            )

        for contrato, (coop, flag, flagvip, conta, cpfcnpj) in dict_novo.items():
            if contrato not in dict_antigo:
                ws_ent.append([contrato, coop, flag, flagvip, data_evento, "Entrou", conta, cpfcnpj])
                total_entraram += 1
                chave = (contrato, "Entrou", data_evento.date())
                if chave not in historico_existente:
                    ws_hist.append([contrato, coop, flag, flagvip, data_evento, "Entrou", conta, cpfcnpj])
                    historico_existente.add(chave)

                if gerar_relatorio_completo:
                    linha_full = completo_novo.get(contrato)
                    if linha_full:
                        reg = dict(zip(headers_novo, linha_full))
                        reg["Data Evento"] = data_evento.strftime("%d/%m/%Y")
                        reg["Tipo"] = "Entrou"
                        reg["Arquivo Origem"] = os.path.basename(caminho_novo)
                        registros_entraram_completo.append(reg)

        for contrato, (coop, flag, flagvip, conta, cpfcnpj) in dict_antigo.items():
            if contrato not in dict_novo:
                ws_sai.append([contrato, coop, flag, flagvip, data_evento, "Saiu", conta, cpfcnpj])
                total_sairam += 1
                chave = (contrato, "Saiu", data_evento.date())
                if chave not in historico_existente:
                    ws_hist.append([contrato, coop, flag, flagvip, data_evento, "Saiu", conta, cpfcnpj])
                    historico_existente.add(chave)

                if gerar_relatorio_completo:
                    linha_full = completo_antigo.get(contrato)
                    if linha_full:
                        reg = dict(zip(headers_antigo, linha_full))
                        reg["Data Evento"] = data_evento.strftime("%d/%m/%Y")
                        reg["Tipo"] = "Saiu"
                        reg["Arquivo Origem"] = os.path.basename(caminho_antigo)
                        registros_sairam_completo.append(reg)

        progress(i + 1, total_pares)

    log("Gerando resumo (Cooperativa x Flag)...")
    gerar_resumo(wb, ws_ent, ws_sai, data_inicial, data_final)

    if gerar_relatorio_completo:
        log("Gerando relatório completo (colunas originais da remessa)...")
        escrever_relatorio_completo(wb, "Entraram - Completo", registros_entraram_completo)
        escrever_relatorio_completo(wb, "Sairam - Completo", registros_sairam_completo)

    wb.save(arquivo_saida)
    log(f"Concluído! Arquivo salvo em: {os.path.abspath(arquivo_saida)}")

    return {
        "arquivos_comparados": len(arquivos),
        "entraram": total_entraram,
        "sairam": total_sairam,
        "arquivo_saida": os.path.abspath(arquivo_saida),
    }