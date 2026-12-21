#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Calculadora do Cidadão - Correção de Valores (v2.1)
====================================================
Reprodução não-oficial em Python/Tkinter da Calculadora do BCB,
estendida com modo Lote, Demonstrativo Previdenciário (FUNFIN),
exportação XLSX estilizada e geração de PDF.

- Dados em tempo real via API pública do BCB (SGS).
- Sem dependências externas obrigatórias (apenas stdlib).
- XLSX requer openpyxl (opcional). PDF requer reportlab (opcional).
"""

import base64
import ctypes
import csv
import json
import math
import os
import re
import struct
import threading
import tkinter as tk
import urllib.error
import urllib.request
import zlib
from calendar import monthrange
from datetime import date, datetime, timedelta
from decimal import Decimal, getcontext, ROUND_HALF_UP
from tkinter import filedialog, font as tkfont, messagebox, ttk

# precisão decimal generosa para os cálculos
getcontext().prec = 30

# openpyxl é opcional (apenas para XLSX)
XLSX_IMPORT_ERROR = None
try:
    import openpyxl
    from openpyxl.styles import (Alignment, Font, PatternFill, Border, Side,
                                 NamedStyle)
    from openpyxl.utils import get_column_letter
    HAS_XLSX = True
except Exception as _e:
    HAS_XLSX = False
    XLSX_IMPORT_ERROR = f"{type(_e).__name__}: {_e}"

# reportlab é opcional (apenas para PDF)
PDF_IMPORT_ERROR = None
try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape, portrait
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm, mm
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, Spacer, PageBreak, Image)
    from reportlab.platypus.flowables import KeepTogether
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.pdfgen import canvas as rl_canvas
    HAS_PDF = True
except Exception as _e:
    HAS_PDF = False
    PDF_IMPORT_ERROR = f"{type(_e).__name__}: {_e}"

# Log de diagnóstico ao lado do executável (ou script)
import sys as _sys
try:
    if getattr(_sys, "frozen", False):
        _log_dir = os.path.dirname(_sys.executable)
    else:
        _log_dir = os.path.dirname(os.path.abspath(__file__))
    _log_path = os.path.join(_log_dir, "calculadora_log.txt")
    with open(_log_path, "w", encoding="utf-8") as _lf:
        _lf.write(f"Python: {_sys.version}\n")
        _lf.write(f"Frozen (exe): {getattr(_sys, 'frozen', False)}\n")
        _lf.write(f"Executable: {_sys.executable}\n")
        _lf.write(f"HAS_XLSX: {HAS_XLSX}\n")
        if XLSX_IMPORT_ERROR:
            _lf.write(f"XLSX_IMPORT_ERROR: {XLSX_IMPORT_ERROR}\n")
        _lf.write(f"HAS_PDF: {HAS_PDF}\n")
        if PDF_IMPORT_ERROR:
            _lf.write(f"PDF_IMPORT_ERROR: {PDF_IMPORT_ERROR}\n")
except Exception:
    pass


# ===================== Configurações ===================== #

APP_TITLE = "Calculadora do Cidadão — Correção de Valores"
APP_VERSION  = "2.10.1"
GITHUB_REPO  = "Leobyemex/calculadora-bcb"

INDICES = {
    "IGP-M":  {"serie": 189,   "name": "IGP-M (FGV)",       "min": (1989, 6)},
    "IGP-DI": {"serie": 190,   "name": "IGP-DI (FGV)",      "min": (1944, 2)},
    "INPC":   {"serie": 188,   "name": "INPC (IBGE)",       "min": (1979, 4)},
    "IPCA":   {"serie": 433,   "name": "IPCA (IBGE)",       "min": (1980, 1)},
    "IPCA-E": {"serie": 10764, "name": "IPCA-E (IBGE)",     "min": (1992, 1)},
    "IPC-BR": {"serie": 191,   "name": "IPC-BRASIL (FGV)",  "min": (1990, 1)},
    "IPC-SP": {"serie": 193,   "name": "IPC-SP (FIPE)",     "min": (1942, 11)},
    "SELIC":  {"serie": 11,    "name": "Selic (BCB)",       "min": (1986, 6)},
}

# Paleta da interface
COLOR_BCB_BLUE = "#0f2f55"
COLOR_BCB_BLUE_LIGHT = "#0b5cad"
COLOR_BG = "#f3f5f8"
COLOR_PANEL = "#ffffff"
COLOR_RESULT_BG = "#ffffff"
COLOR_RESULT_OK = "#146c43"
COLOR_ERROR  = "#b42318"
COLOR_VERDE  = "#146c43"   # verde para valores que somam ao total
COLOR_TEXT = "#1d2939"
COLOR_SUBTLE = "#5b6675"
COLOR_TABLE_HEADER = "#eef2f7"
COLOR_TABLE_ALT = "#f7f9fb"
COLOR_LABEL = "#344054"     # rótulos de campos
COLOR_PLACEHOLDER = "#98a2b3"
COLOR_BORDA = "#d5dbe3"     # contorno de cartões, campos e botões


# ===================== Auto-update helpers =========================== #

def _versao_maior(nova: str, atual: str) -> bool:
    """Retorna True se `nova` for estritamente maior que `atual`.
    Compara segmentos inteiros separados por ponto (ex: "2.9.20" > "2.9.19").
    """
    try:
        p_nova  = [int(x) for x in nova.strip().lstrip("v").split(".")]
        p_atual = [int(x) for x in atual.strip().lstrip("v").split(".")]
        # Padeia o mais curto com zeros
        n = max(len(p_nova), len(p_atual))
        p_nova  += [0] * (n - len(p_nova))
        p_atual += [0] * (n - len(p_atual))
        return p_nova > p_atual
    except Exception:
        return False


STAMP_FILENAME = "build_version.txt"   # gravado na _internal pelo gerar-release.bat


def _localizar_pasta_app(raiz):
    """Procura, dentro de `raiz`, a pasta MAIS RASA que contém um .exe E a
    subpasta _internal (formato onedir). Retorna (pasta, nome_exe) ou
    (None, None). Diferente do 'for /r' do .bat antigo, aqui a existência do
    arquivo é realmente conferida."""
    melhor = None
    for dirpath, dirnames, filenames in os.walk(raiz):
        exes = [f for f in filenames if f.lower().endswith(".exe")]
        if not exes or not any(d.lower() == "_internal" for d in dirnames):
            continue
        nome = next((f for f in exes if f.lower() == "calculadorabcb.exe"), exes[0])
        prof = os.path.relpath(dirpath, raiz).count(os.sep)
        if melhor is None or prof < melhor[0]:
            melhor = (prof, dirpath, nome)
    return (melhor[1], melhor[2]) if melhor else (None, None)


def _ps_str(s):
    """Literal de string PowerShell (aspas simples; aspas internas duplicadas)."""
    return "'" + str(s).replace("'", "''") + "'"


def _ler_build_stamp():
    """Versão gravada na pasta _internal durante o build (None se não houver)."""
    base = getattr(_sys, "_MEIPASS", None)
    if not base:
        return None
    try:
        with open(os.path.join(base, STAMP_FILENAME), encoding="utf-8-sig") as f:
            return f.read().strip().lstrip("v") or None
    except Exception:
        return None


_PS_ATUALIZADOR = r"""$ErrorActionPreference = 'Continue'
$appPid = @@PID@@
$src    = @@SRC@@
$srcExe = @@SRCEXE@@
$dst    = @@DST@@
$dstExe = @@DSTEXE@@
$tmp    = @@TMP@@
$zip    = @@ZIP@@
$log    = @@LOG@@
$falhou = @@FALHOU@@
$reparo = @@REPARO@@
$versao = @@VERSAO@@
$scriptFile = @@SCRIPT@@
function Log([string]$m) {
    try { Add-Content -LiteralPath $log -Encoding UTF8 -Value ((Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $m) } catch {}
}
Log ('===== Atualizacao para a versao ' + $versao + ' =====')
Log ('Origem : ' + $src)
Log ('Destino: ' + $dst)
try { Wait-Process -Id $appPid -Timeout 90 -ErrorAction SilentlyContinue } catch {}
Start-Sleep -Milliseconds 800
$novoHash = ''
try { $novoHash = (Get-FileHash -LiteralPath $srcExe -Algorithm SHA256).Hash } catch { Log ('Nao consegui ler o exe novo: ' + $_.Exception.Message) }
$mesmoNome = ([IO.Path]::GetFileName($srcExe) -ieq [IO.Path]::GetFileName($dstExe))
$ok = $false
for ($i = 1; $i -le 30; $i++) {
    & robocopy $src $dst /E /IS /IT /R:1 /W:1 /NFL /NDL /NJH /NJS /NP | Out-Null
    $rc = $LASTEXITCODE
    if (-not $mesmoNome) {
        try { Copy-Item -LiteralPath $srcExe -Destination $dstExe -Force -ErrorAction Stop } catch {}
    }
    $atual = ''
    try { $atual = (Get-FileHash -LiteralPath $dstExe -Algorithm SHA256).Hash } catch {}
    $exeOk = ($novoHash -ne '') -and ($atual -eq $novoHash)
    if ($exeOk -and $rc -lt 8) {
        $ok = $true
        Log ('OK: arquivos substituidos (tentativa ' + $i + ', robocopy=' + $rc + ')')
        break
    }
    Log ('Tentativa ' + $i + ': robocopy=' + $rc + ', exe_atualizado=' + $exeOk)
    Start-Sleep -Seconds 2
}
if ($ok) {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $zip -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $falhou -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $reparo -Force -ErrorAction SilentlyContinue
} else {
    Log ('FALHA: nao foi possivel substituir os arquivos. A versao nova ficou em: ' + $src)
    try { Set-Content -LiteralPath $falhou -Encoding UTF8 -Value ($versao + '|' + $src) } catch {}
}
Start-Process -FilePath $dstExe -WorkingDirectory $dst
Remove-Item -LiteralPath $scriptFile -Force -ErrorAction SilentlyContinue
"""


def _montar_script_atualizacao(app_pid, src_dir, src_exe, exe_dir, current_exe,
                               temp_dir, zip_path, versao, script_path=""):
    """Gera o script PowerShell que troca os arquivos do app (ver _baixar_e_atualizar)."""
    subs = {
        "@@PID@@":    str(int(app_pid)),
        "@@SRC@@":    _ps_str(src_dir),
        "@@SRCEXE@@": _ps_str(src_exe),
        "@@DST@@":    _ps_str(exe_dir),
        "@@DSTEXE@@": _ps_str(current_exe),
        "@@TMP@@":    _ps_str(temp_dir),
        "@@ZIP@@":    _ps_str(zip_path),
        "@@LOG@@":    _ps_str(os.path.join(exe_dir, "_update_log.txt")),
        "@@FALHOU@@": _ps_str(os.path.join(exe_dir, "_update_falhou.txt")),
        "@@REPARO@@": _ps_str(os.path.join(exe_dir, "_reparo_tentado.txt")),
        "@@VERSAO@@": _ps_str(versao),
        "@@SCRIPT@@": _ps_str(script_path),
    }
    out = _PS_ATUALIZADOR
    for k, v in subs.items():
        out = out.replace(k, v)
    return out.replace("\r\n", "\n").replace("\n", "\r\n")


# ===================== Helpers de parsing/format ===================== #

def parse_month_year(s):
    """MM/AAAA -> (month, year) ou None"""
    if not s:
        return None
    m = re.match(r"^\s*(\d{1,2})/(\d{4})\s*$", s)
    if not m:
        return None
    mes, ano = int(m.group(1)), int(m.group(2))
    if not (1 <= mes <= 12) or not (1900 <= ano <= 2100):
        return None
    return mes, ano


def parse_date_br(s):
    """DD/MM/AAAA -> date ou None"""
    if not s:
        return None
    m = re.match(r"^\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$", s)
    if not m:
        return None
    d, mes, ano = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(ano, mes, d)
    except ValueError:
        return None


def parse_valor_br(s):
    """1.234,56 -> Decimal('1234.56'); '' -> None; inválido -> ValueError"""
    if s is None:
        return None
    s = str(s).strip()
    if not s:
        return None
    clean = s.replace(" ", "").replace("R$", "").replace(".", "").replace(",", ".")
    try:
        return Decimal(clean)
    except Exception as e:
        raise ValueError(f"Valor inválido: {s}") from e


def fmt_brl(v):
    if v is None:
        return ""
    s = f"{float(v):,.2f}"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def fmt_fator(v):
    if v is None:
        return ""
    s = f"{float(v):,.7f}"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def fmt_percent(v):
    if v is None:
        return ""
    s = f"{float(v):,.4f}"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def fmt_competencia(mes, ano):
    """(3, 2024) -> 'Março/2024'"""
    meses = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
             "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
    return f"{meses[mes-1]}/{ano}"


# ===================== API BCB (com cache) ===================== #

_api_cache = {}


def _fetch_serie_raw(serie, data_inicial, data_final, timeout=30):
    """Chama a API SGS do BCB. Retorna lista [{data, valor}]."""
    url = (
        f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.{serie}/dados"
        f"?formato=json&dataInicial={data_inicial}&dataFinal={data_final}"
    )
    req = urllib.request.Request(
        url, headers={"Accept": "application/json",
                      "User-Agent": "CalculadoraCidadao/2.0"}
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        body = resp.read().decode("utf-8", errors="replace")
    data = json.loads(body)
    return data if isinstance(data, list) else []


def fetch_serie_em_lotes(serie, data_inicial_str, data_final_str, timeout=30,
                        progress_cb=None):
    """API limita a ~10 anos; pagina em lotes. data_*_str em DD/MM/AAAA."""
    cache_key = (serie, data_inicial_str, data_final_str)
    if cache_key in _api_cache:
        return _api_cache[cache_key]

    di = datetime.strptime(data_inicial_str, "%d/%m/%Y").date()
    df = datetime.strptime(data_final_str, "%d/%m/%Y").date()

    todos = []
    cur = di
    while cur <= df:
        try:
            end = date(cur.year + 9, cur.month, min(cur.day, 28))
        except ValueError:
            end = date(cur.year + 9, cur.month, 28)
        if end > df:
            end = df

        if progress_cb:
            progress_cb(f"Consultando BCB: {cur.strftime('%m/%Y')} → {end.strftime('%m/%Y')}")

        lote = _fetch_serie_raw(
            serie,
            cur.strftime("%d/%m/%Y"),
            end.strftime("%d/%m/%Y"),
            timeout=timeout,
        )
        if lote:
            todos.extend(lote)

        cur = end + timedelta(days=1)

    # dedup preservando ordem
    seen = set()
    out = []
    for d in todos:
        key = d.get("data")
        if key in seen:
            continue
        seen.add(key)
        out.append(d)

    _api_cache[cache_key] = out
    return out


def limpar_cache_api():
    _api_cache.clear()


# ===================== Cálculos básicos ===================== #

def calcular_indice(indice_key, ini, fim, valor, progress_cb=None):
    """
    ini, fim = (mes, ano)
    valor = Decimal ou None
    Retorna dict com resultado.
    """
    cfg = INDICES[indice_key]
    ini_mes, ini_ano = ini
    fim_mes, fim_ano = fim

    min_ano, min_mes = cfg["min"]
    if (ini_ano, ini_mes) < (min_ano, min_mes):
        raise ValueError(
            f"O índice {cfg['name']} está disponível a partir de "
            f"{min_mes:02d}/{min_ano}."
        )
    if (ini_ano, ini_mes) > (fim_ano, fim_mes):
        raise ValueError("Data inicial deve ser anterior ou igual à data final.")

    last_day = monthrange(fim_ano, fim_mes)[1]
    di_str = f"01/{ini_mes:02d}/{ini_ano}"
    df_str = f"{last_day:02d}/{fim_mes:02d}/{fim_ano}"

    dados_brutos = fetch_serie_em_lotes(cfg["serie"], di_str, df_str,
                                        progress_cb=progress_cb)
    if not dados_brutos:
        raise ValueError("A API do BCB não retornou dados para o período.")

    ini_num = ini_ano * 12 + ini_mes
    fim_num = fim_ano * 12 + fim_mes

    dados_filtrados = []
    for d in dados_brutos:
        try:
            _, mes_s, ano_s = d["data"].split("/")
            num = int(ano_s) * 12 + int(mes_s)
            if ini_num <= num <= fim_num:
                dados_filtrados.append(d)
        except (KeyError, ValueError):
            continue

    if not dados_filtrados:
        raise ValueError("Não há dados publicados para o intervalo informado.")

    fator = Decimal("1")
    for d in dados_filtrados:
        v = Decimal(str(d["valor"]))
        fator *= (Decimal("1") + v / Decimal("100"))

    variacao = (fator - Decimal("1")) * Decimal("100")
    valor_corrigido = (valor * fator) if valor is not None else None

    return {
        "indice_key": indice_key,
        "indice_nome": cfg["name"],
        "periodo": f"{ini_mes:02d}/{ini_ano} a {fim_mes:02d}/{fim_ano}",
        "meses": len(dados_filtrados),
        "fator": fator,
        "variacao": variacao,
        "valor_informado": valor,
        "valor_corrigido": valor_corrigido,
    }


def calcular_selic(ini, fim, valor, progress_cb=None):
    """ini, fim = date. valor = Decimal ou None."""
    if ini > fim:
        raise ValueError("Data inicial deve ser anterior ou igual à data final.")
    if ini < date(1986, 6, 4):
        raise ValueError("Para a Selic, informe períodos a partir de 04/06/1986.")

    di_str = ini.strftime("%d/%m/%Y")
    df_str = fim.strftime("%d/%m/%Y")

    dados = fetch_serie_em_lotes(11, di_str, df_str, progress_cb=progress_cb)
    if not dados:
        raise ValueError("A API do BCB não retornou dados de Selic.")

    # IMPORTANTE: a série SGS=11 do BCB já retorna a Selic em % AO DIA
    # (taxa diária pronta), NÃO em % ao ano. Por isso o fator é apenas
    # (1 + selic_dia/100), sem elevar a 1/252.
    # O fator acumulado é arredondado a 8 casas decimais a cada passo,
    # seguindo a metodologia da Calculadora do Cidadão (BCB).
    fator = Decimal("1")
    quant_8 = Decimal("0.00000001")
    dias_processados = 0
    for d in dados:
        try:
            val_str = str(d["valor"]).strip().replace(",", ".")
            selic_dia = Decimal(val_str)
            fator_dia = Decimal("1") + selic_dia / Decimal("100")
            fator = (fator * fator_dia).quantize(quant_8,
                                                rounding=ROUND_HALF_UP)
            dias_processados += 1
        except (KeyError, ValueError, ArithmeticError):
            continue

    variacao = (fator - Decimal("1")) * Decimal("100")
    valor_corrigido = (valor * fator) if valor is not None else None

    return {
        "indice_key": "SELIC",
        "indice_nome": "Selic (BCB)",
        "periodo": f"{di_str} a {df_str}",
        "meses": dias_processados,  # dias úteis efetivamente processados
        "fator": fator,
        "variacao": variacao,
        "valor_informado": valor,
        "valor_corrigido": valor_corrigido,
    }


def calcular_unificado(indice_key, ini_mes, ini_ano, fim_mes, fim_ano,
                      valor, progress_cb=None):
    """
    Calcula tanto índice quanto Selic usando MM/AAAA como entrada.
    Para Selic, usa o primeiro dia do mês inicial e último dia do mês final.
    """
    if indice_key == "SELIC":
        ini = date(ini_ano, ini_mes, 1)
        last = monthrange(fim_ano, fim_mes)[1]
        fim = date(fim_ano, fim_mes, last)
        return calcular_selic(ini, fim, valor, progress_cb=progress_cb)
    else:
        return calcular_indice(indice_key, (ini_mes, ini_ano),
                              (fim_mes, fim_ano), valor, progress_cb=progress_cb)


# ===================== Cálculo do Demonstrativo Previdenciário ===================== #

def _produtorio_indice_meses(dados, mes_ini, ano_ini, mes_fim, ano_fim):
    """Calcula produtório do índice entre dois meses (inclusive)."""
    ini_num = ano_ini * 12 + mes_ini
    fim_num = ano_fim * 12 + mes_fim
    if ini_num > fim_num:
        return Decimal("1"), 0

    fator = Decimal("1")
    meses_contados = 0
    for d in dados:
        try:
            _, mes_s, ano_s = d["data"].split("/")
            num = int(ano_s) * 12 + int(mes_s)
            if ini_num <= num <= fim_num:
                v = Decimal(str(d["valor"]))
                fator *= (Decimal("1") + v / Decimal("100"))
                meses_contados += 1
        except (KeyError, ValueError):
            continue
    return fator, meses_contados


def _produtorio_selic_dias(dados, data_ini, data_fim):
    """Calcula produtório da Selic diária entre datas (inclusive).
    Retorna (fator, dias_processados).

    IMPORTANTE: a série SGS=11 do BCB já retorna a Selic em % AO DIA
    (taxa diária pronta), NÃO em % ao ano. Então o fator de cada dia é
    simplesmente (1 + selic_dia/100), sem elevar a 1/252.

    O fator acumulado é arredondado a 8 casas decimais a cada passo,
    seguindo a metodologia da Calculadora do Cidadão (BCB)."""
    if data_ini > data_fim:
        return Decimal("1"), 0

    fator = Decimal("1")
    quant_8 = Decimal("0.00000001")  # 8 casas decimais
    dias = 0
    for d in dados:
        try:
            day_s, mes_s, ano_s = d["data"].split("/")
            dt = date(int(ano_s), int(mes_s), int(day_s))
            if data_ini <= dt <= data_fim:
                val_str = str(d["valor"]).strip().replace(",", ".")
                selic_dia = Decimal(val_str)
                fator_dia = Decimal("1") + selic_dia / Decimal("100")
                fator = (fator * fator_dia).quantize(quant_8,
                                                    rounding=ROUND_HALF_UP)
                dias += 1
        except (KeyError, ValueError, ArithmeticError):
            continue
    return fator, dias



def _aliquota_para_data(periodos, data):
    """Retorna (aliq_seg, aliq_pat) para a data, baseado na lista de períodos.
    Retorna (None, None) se não encontrar período compatível."""
    for p in sorted(periodos, key=lambda x: x["data_ini"]):
        fim = p.get("data_fim")
        if data >= p["data_ini"] and (fim is None or data <= fim):
            return p["aliq_seg"], p["aliq_pat"]
    return None, None


def _aliquota_proporcional_mes(periodos, mes, ano):
    """Retorna (aliq_seg, aliq_pat) para o mês/ano da competência.
    Quando um período termina ou começa no meio do mês (ex: ago/2005, mar/2019),
    calcula a alíquota proporcional pelos dias de cada vigência no mês."""
    dias_mes = monthrange(ano, mes)[1]
    d_ini_mes = date(ano, mes, 1)
    d_fim_mes = date(ano, mes, dias_mes)

    periodos_sorted = sorted(periodos, key=lambda x: x["data_ini"])

    total_seg_dias = Decimal("0")
    total_pat_dias = Decimal("0")
    dias_cobertos = 0

    for p in periodos_sorted:
        p_ini = p["data_ini"]
        p_fim = p.get("data_fim")

        inicio = max(p_ini, d_ini_mes)
        fim    = min(p_fim, d_fim_mes) if p_fim else d_fim_mes

        if inicio > d_fim_mes or fim < d_ini_mes:
            continue

        dias = (fim - inicio).days + 1
        total_seg_dias += p["aliq_seg"] * Decimal(dias)
        total_pat_dias += p["aliq_pat"] * Decimal(dias)
        dias_cobertos  += dias

    if dias_cobertos == 0:
        return None, None

    return (total_seg_dias / Decimal(dias_cobertos),
            total_pat_dias / Decimal(dias_cobertos))


def calcular_demonstrativo(config, competencias, progress_cb=None):
    """
    config:
      - indice_key: 'IPCA' ou 'SELIC' (ou outro índice)
      - data_atualizacao: date
      - aliquota_seg: Decimal (ex: 0.14)
      - aliquota_pat: Decimal (ex: 0.28)
      - dia_vencimento: int (ex: 5)
      - juros_pagamento_pct: Decimal (ex: 0.01) [só usado se Selic]
      - multa_limite_pct: Decimal (ex: 0.20) [só usado se Selic]
      - juros_mora_pct: Decimal (ex: 0.01) [só usado para IPCA - 1% ao mês]
      - moeda: str (padrão 'R$')

    competencias: list of dicts:
      - mes, ano
      - base_calculo: Decimal
      - descricao (opcional)
      - vencimento_custom (opcional): date - se ausente, usa dia X do mês seguinte

    Retorna:
      - linhas: list of dicts com tudo calculado
      - totais: dict com totais
    """
    indice_key = config["indice_key"]
    data_atual = config["data_atualizacao"]
    aliq_seg = Decimal(str(config.get("aliquota_seg", "0.14")))
    aliq_pat = Decimal(str(config.get("aliquota_pat", "0.28")))
    periodos_aliq = config.get("periodos_aliquota") or []
    dia_venc = int(config.get("dia_vencimento", 5))
    # juros mensais (1% padrão) - editável; mesma taxa para IPCA (juros de mora ao mês)
    # e Selic (1% no mês do pagamento). Retrocompat: aceita juros_mora_pct ou juros_pagamento_pct.
    juros_mes = config.get("juros_mensais_pct")
    if juros_mes is None:
        juros_mes = config.get("juros_mora_pct",
                              config.get("juros_pagamento_pct", "0.01"))
    juros_mes = Decimal(str(juros_mes))
    # Multa Selic - 0,33% por dia de atraso, limitada por multa_limite_pct
    multa_dia = Decimal(str(config.get("multa_diaria_pct", "0.0033")))
    multa_limite = Decimal(str(config.get("multa_limite_pct", "0.20")))

    # 1) Determinar o range completo de meses/datas necessários
    vencimentos = []
    for c in competencias:
        mes, ano = c["mes"], c["ano"]
        if c.get("vencimento_custom"):
            v = c["vencimento_custom"]
        else:
            # dia X do mês seguinte ao da competência
            if mes == 12:
                mes_venc, ano_venc = 1, ano + 1
            else:
                mes_venc, ano_venc = mes + 1, ano
            ult_dia = monthrange(ano_venc, mes_venc)[1]
            v = date(ano_venc, mes_venc, min(dia_venc, ult_dia))
        vencimentos.append(v)

    venc_min = min(vencimentos)
    venc_max = max(vencimentos)

    # 2) Buscar TODA a série uma única vez
    if indice_key == "SELIC":
        # Selic é diária - precisa do primeiro vencimento até a data de atualização
        di_str = venc_min.strftime("%d/%m/%Y")
        df_str = data_atual.strftime("%d/%m/%Y")
        if progress_cb:
            progress_cb(f"Buscando série Selic ({di_str} → {df_str})...")
        dados = fetch_serie_em_lotes(11, di_str, df_str, progress_cb=progress_cb)
        # Diagnóstico em arquivo de log
        try:
            import sys as _sys
            _ld = (os.path.dirname(_sys.executable) if getattr(_sys, "frozen", False)
                  else os.path.dirname(os.path.abspath(__file__)))
            with open(os.path.join(_ld, "calculo_log.txt"), "a", encoding="utf-8") as _lf:
                _lf.write(f"\n=== {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ===\n")
                _lf.write(f"Selic chamada: {di_str} a {df_str}\n")
                _lf.write(f"Dias retornados pela API: {len(dados) if dados else 0}\n")
                if dados:
                    _lf.write(f"  Primeiro: {dados[0].get('data')} -> {dados[0].get('valor')}\n")
                    _lf.write(f"  Último:   {dados[-1].get('data')} -> {dados[-1].get('valor')}\n")
        except Exception:
            pass
        if not dados:
            raise ValueError("A API do BCB não retornou dados de Selic.")
        if progress_cb:
            progress_cb(f"Selic recebida: {len(dados)} dias úteis. Calculando...")
    else:
        cfg = INDICES[indice_key]
        # Índice mensal - precisa do mês do vencimento mais antigo até o mês de atualização
        ini_mes_busca, ini_ano_busca = venc_min.month, venc_min.year
        fim_mes_busca, fim_ano_busca = data_atual.month, data_atual.year
        last_day = monthrange(fim_ano_busca, fim_mes_busca)[1]
        di_str = f"01/{ini_mes_busca:02d}/{ini_ano_busca}"
        df_str = f"{last_day:02d}/{fim_mes_busca:02d}/{fim_ano_busca}"
        if progress_cb:
            progress_cb(f"Buscando série {cfg['name']} ({di_str} → {df_str})...")
        dados = fetch_serie_em_lotes(cfg["serie"], di_str, df_str,
                                    progress_cb=progress_cb)
        if not dados:
            raise ValueError(f"A API do BCB não retornou dados de {cfg['name']}.")

    # 3) Para cada competência, calcular tudo
    linhas = []
    for i, c in enumerate(competencias):
        mes, ano = c["mes"], c["ano"]
        base = Decimal(str(c["base_calculo"]))
        venc = vencimentos[i]
        desc = c.get("descricao") or fmt_competencia(mes, ano)

        # Valor devido (Segurado e Patronal)
        # Se houver períodos de alíquota, busca a alíquota correta para a data do vencimento
        if periodos_aliq:
            _as, _ap = _aliquota_proporcional_mes(periodos_aliq, mes, ano)
            aliq_seg_c = _as if _as is not None else aliq_seg
            aliq_pat_c = _ap if _ap is not None else aliq_pat
        else:
            aliq_seg_c = aliq_seg
            aliq_pat_c = aliq_pat
        valor_seg = (base * aliq_seg_c).quantize(Decimal("0.01"))
        valor_pat = (base * aliq_pat_c).quantize(Decimal("0.01"))

        # Fator de correção entre vencimento e atualização
        if indice_key == "SELIC":
            fator, _qtd = _produtorio_selic_dias(dados, venc, data_atual)
            dias_atraso = max(0, (data_atual - venc).days)
            meses_atraso = Decimal(dias_atraso) / Decimal("30")
        else:
            # Da competência (do mês do vencimento) até o mês da atualização
            fator, _qtd = _produtorio_indice_meses(
                dados,
                venc.month, venc.year,
                data_atual.month, data_atual.year,
            )
            dias_atraso = max(0, (data_atual - venc).days)
            # Demonstrativo Previdenciário (via IPCA): a contagem de meses
            # para os juros de mora segue a base 30/360:
            #   meses = (Y2−Y1)*12 + (M2−M1) + (D2 − D1)/30
            # com dias limitados a 30 (final do mês).
            if data_atual >= venc:
                d1 = min(venc.day, 30)
                d2 = min(data_atual.day, 30)
                meses_atraso = (
                    Decimal(data_atual.year - venc.year) * Decimal("12")
                    + Decimal(data_atual.month - venc.month)
                    + Decimal(d2 - d1) / Decimal("30")
                )
                if meses_atraso < 0:
                    meses_atraso = Decimal("0")
            else:
                meses_atraso = Decimal("0")

        # Valor atualizado
        atual_seg = (valor_seg * fator).quantize(Decimal("0.0001"))
        atual_pat = (valor_pat * fator).quantize(Decimal("0.0001"))

        # Juros / multa
        if indice_key == "SELIC":
            # Juros 1% (configurável) sobre o valor devido, no mês do pagamento
            juros_seg = (valor_seg * juros_mes).quantize(Decimal("0.0001"))
            juros_pat = (valor_pat * juros_mes).quantize(Decimal("0.0001"))
            # Multa: 0,33% por dia de atraso (configurável), com teto
            taxa_multa = multa_dia * Decimal(dias_atraso)
            if taxa_multa > multa_limite:
                taxa_multa = multa_limite
            multa_seg = (valor_seg * taxa_multa).quantize(Decimal("0.0001"))
            multa_pat = (valor_pat * taxa_multa).quantize(Decimal("0.0001"))
            total_seg = (atual_seg + juros_seg + multa_seg).quantize(Decimal("0.01"))
            total_pat = (atual_pat + juros_pat + multa_pat).quantize(Decimal("0.01"))
        else:
            # Juros mensais (configurável, default 1%) × meses de atraso, sobre o valor atualizado
            juros_seg = (atual_seg * juros_mes * meses_atraso).quantize(Decimal("0.0001"))
            juros_pat = (atual_pat * juros_mes * meses_atraso).quantize(Decimal("0.0001"))
            multa_seg = Decimal("0")
            multa_pat = Decimal("0")
            total_seg = (atual_seg + juros_seg).quantize(Decimal("0.01"))
            total_pat = (atual_pat + juros_pat).quantize(Decimal("0.01"))

        situacao = "EM ATRASO" if venc < data_atual else "A REPASSAR"

        linhas.append({
            "descricao": desc,
            "competencia": fmt_competencia(mes, ano),
            "base": base,
            "vencimento": venc,
            "data_atualizacao": data_atual,
            "fator": fator,
            "meses_atraso": meses_atraso,
            # Segurado
            "valor_devido_seg": valor_seg,
            "valor_atual_seg": atual_seg,
            "juros_seg": juros_seg,
            "multa_seg": multa_seg,
            "total_seg": total_seg,
            # Patronal
            "valor_devido_pat": valor_pat,
            "valor_atual_pat": atual_pat,
            "juros_pat": juros_pat,
            "multa_pat": multa_pat,
            "total_pat": total_pat,
            # Geral
            "total_geral": (total_seg + total_pat).quantize(Decimal("0.01")),
            "situacao": situacao,
        })

    # 4) Totais
    totais = {
        "qtd_competencias": len(linhas),
        "base_total": sum((l["base"] for l in linhas), Decimal("0")),
        "valor_devido_seg": sum((l["valor_devido_seg"] for l in linhas), Decimal("0")),
        "valor_atual_seg": sum((l["valor_atual_seg"] for l in linhas), Decimal("0")),
        "juros_seg": sum((l["juros_seg"] for l in linhas), Decimal("0")),
        "multa_seg": sum((l["multa_seg"] for l in linhas), Decimal("0")),
        "total_seg": sum((l["total_seg"] for l in linhas), Decimal("0")),
        "valor_devido_pat": sum((l["valor_devido_pat"] for l in linhas), Decimal("0")),
        "valor_atual_pat": sum((l["valor_atual_pat"] for l in linhas), Decimal("0")),
        "juros_pat": sum((l["juros_pat"] for l in linhas), Decimal("0")),
        "multa_pat": sum((l["multa_pat"] for l in linhas), Decimal("0")),
        "total_pat": sum((l["total_pat"] for l in linhas), Decimal("0")),
        "total_geral": sum((l["total_geral"] for l in linhas), Decimal("0")),
    }

    # 5) Honorários (sobre o total geral atualizado)
    aplicar_honor = bool(config.get("aplicar_honorarios", False))
    honor_pct = Decimal(str(config.get("honorarios_pct", "0")))
    if aplicar_honor and honor_pct > 0:
        honorarios = (totais["total_geral"] * honor_pct).quantize(Decimal("0.01"))
    else:
        honorarios = Decimal("0.00")
    totais["aplicar_honorarios"] = aplicar_honor
    totais["honorarios_pct"] = honor_pct
    totais["honorarios"] = honorarios
    totais["total_com_honorarios"] = (totais["total_geral"] + honorarios).quantize(Decimal("0.01"))

    return {
        "config": config,
        "linhas": linhas,
        "totais": totais,
        "indice_nome": (INDICES[indice_key]["name"] if indice_key in INDICES
                       else indice_key),
    }


def calcular_patronais_esp_ext(config, competencias, progress_cb=None):
    """Calcula demonstrativo das contribuições PATRONAIS Especial (6%) e
    Extraordinária (alíquota variável por ano/período).

    Reaproveita integralmente calcular_demonstrativo(): a coluna 'Segurado'
    representa a patronal ESPECIAL e a coluna 'Patronal' representa a
    EXTRAORDINÁRIA. Nada da função do Demonstrativo é alterado.

    config (além dos aceitos por calcular_demonstrativo):
      - aliquota_especial: Decimal (ex: 0.06) — alíquota da Especial (constante)
      - aliquota_extraordinaria: Decimal — alíquota fixa da Extraordinária
            (usada quando não há período cobrindo a competência)
      - incluir_especial: bool (default True)
      - incluir_extraordinaria: bool (default True)
      - usar_ultimo_dia_venc: bool — vencimento no ÚLTIMO dia do mês seguinte
      - dia_vencimento: int (1..31) — usado quando usar_ultimo_dia_venc é False
      - periodos_aliquota: lista de períodos da EXTRAORDINÁRIA no formato
            {data_ini, data_fim, aliq_pat} (aliq_seg é opcional; se ausente,
            usa a alíquota da Especial). Mantém compat com {aliq_seg, aliq_pat}.
    """
    incluir_esp = bool(config.get("incluir_especial", True))
    incluir_ext = bool(config.get("incluir_extraordinaria", True))

    aliq_esp = Decimal(str(config.get("aliquota_especial", "0.06")))
    aliq_ext_fixa = Decimal(str(config.get("aliquota_extraordinaria", "0")))
    if not incluir_esp:
        aliq_esp = Decimal("0")
    if not incluir_ext:
        aliq_ext_fixa = Decimal("0")

    dia_venc = int(config.get("dia_vencimento", 5))
    usar_ultimo = bool(config.get("usar_ultimo_dia_venc", False))

    # Mapear períodos: aliq_seg = Especial (constante), aliq_pat = Extraordinária
    periodos = []
    for pr in (config.get("periodos_aliquota") or []):
        seg_val = pr.get("aliq_seg", aliq_esp)
        seg_val = Decimal(str(seg_val)) if incluir_esp else Decimal("0")
        pat_val = Decimal(str(pr["aliq_pat"])) if incluir_ext else Decimal("0")
        periodos.append({
            "data_ini": pr["data_ini"],
            "data_fim": pr.get("data_fim"),
            "aliq_seg": seg_val,
            "aliq_pat": pat_val,
        })

    # Vencimento por competência (dia N ou último dia do mês SEGUINTE), passado
    # como vencimento_custom — calcular_demonstrativo já respeita esse campo.
    comps2 = []
    for c in competencias:
        mes, ano = c["mes"], c["ano"]
        if mes == 12:
            mes_venc, ano_venc = 1, ano + 1
        else:
            mes_venc, ano_venc = mes + 1, ano
        ult_dia = monthrange(ano_venc, mes_venc)[1]
        if usar_ultimo:
            v = date(ano_venc, mes_venc, ult_dia)
        else:
            v = date(ano_venc, mes_venc, min(max(dia_venc, 1), ult_dia))
        c2 = dict(c)
        c2["vencimento_custom"] = v
        comps2.append(c2)

    demo_cfg = dict(config)
    demo_cfg["aliquota_seg"] = aliq_esp
    demo_cfg["aliquota_pat"] = aliq_ext_fixa
    demo_cfg["periodos_aliquota"] = periodos
    demo_cfg["dia_vencimento"] = dia_venc
    demo_cfg["venc_descricao"] = ("último dia do mês seguinte" if usar_ultimo
                                  else f"dia {dia_venc} do mês seguinte")
    # Rótulos para os exportadores (defaults preservam o Demonstrativo original)
    demo_cfg["label_seg_abrev"] = "Esp."
    demo_cfg["label_pat_abrev"] = "Extr."
    demo_cfg["label_seg_full"] = "Especial"
    demo_cfg["label_pat_full"] = "Extraordinária"
    demo_cfg["titulo_relatorio"] = ("Demonstrativo das Contribuições Patronais "
                                    "Especial e Extraordinária")
    demo_cfg["incluir_especial"] = incluir_esp
    demo_cfg["incluir_extraordinaria"] = incluir_ext

    return calcular_demonstrativo(demo_cfg, comps2, progress_cb=progress_cb)


# ===================== Cobrança Amigável ===================== #
#
# Atualização de um débito ÚNICO (valor cheio do termo) por IPCA, com:
# - Multa 10% (configurável: sobre valor atualizado ou original)
# - Juros 1% a.m. a partir da data de notificação (configurável)
# - Honorários 10% (sobre o total atualizado + multa + juros)
# - Abatimento de parcelas pagas (com ou sem correção)
# - Abatimento de 13º como crédito (corrigido pelo mesmo índice do débito)

def _meses_completos(inicio, fim):
    """Quantidade de MESES COMPLETOS entre `inicio` e `fim` (data a data).
    Ex.: 13/11/2026 -> 12/12/2026 = 0 ; 13/12/2026 = 1 ; 13/01/2027 = 2.
    Se o dia não existe no mês final (ex.: notificação em 31/01), o mês se
    completa no último dia desse mês (28/02 ou 29/02)."""
    if fim <= inicio:
        return 0
    meses = (fim.year - inicio.year) * 12 + (fim.month - inicio.month)
    dia_aniv = min(inicio.day, monthrange(fim.year, fim.month)[1])
    if fim.day < dia_aniv:
        meses -= 1
    return max(meses, 0)


def calcular_cobranca_amigavel(config, progress_cb=None):
    """
    config:
      - data_origem: date (data do débito original)
      - valor_origem: Decimal
      - data_atualizacao: date
      - indice_key: 'IPCA' (padrão) ou outro
      - aplicar_multa: bool
      - multa_pct: Decimal (padrão 0.10)
      - multa_sobre: 'atualizado' ou 'original'
      - aplicar_juros: bool
      - juros_mensais_pct: Decimal (padrão 0.01)
      - data_notificacao: date | None (origem dos juros)
      - juros_desde: 'notificacao' ou 'origem'
      - aplicar_honorarios: bool
      - honorarios_pct: Decimal (padrão 0.10)
      - parcelas_pagas: list of {data: date, valor: Decimal} | []
      - parcelas_corrigir: bool (True = trazer cada parcela por IPCA da data
                                  de pagamento → data_atualizacao; False = soma simples)
      - credito_13: dict | None: {data_fato_gerador: date, valor: Decimal} (IPC-FIPE)

    Retorna dict completo do cálculo.
    """
    data_origem = config["data_origem"]
    valor_origem = Decimal(str(config["valor_origem"]))
    data_atual = config["data_atualizacao"]
    indice_key = config.get("indice_key", "IPCA")

    # --- Modo "várias competências" (opcional) ---------------------------
    # Se vier uma lista de competências (cada uma com data + valor), o débito
    # passa a ser a soma delas; cada competência é corrigida pelo IPCA da sua
    # própria data até a data de atualização. Caso contrário, mantém o modo
    # de débito único de sempre (data_origem + valor_origem).
    competencias_in = config.get("competencias") or []
    usar_competencias = len(competencias_in) > 0
    if usar_competencias:
        # data_origem efetiva = a competência mais antiga (para buscar a série
        # e validar abatimentos); valor_origem = soma nominal das competências.
        datas_comp = [c["data"] for c in competencias_in]
        data_origem = min(datas_comp)
        valor_origem = sum(
            (Decimal(str(c["valor"])) for c in competencias_in), Decimal("0")
        ).quantize(Decimal("0.01"))

    if data_atual < data_origem:
        raise ValueError("Data de Atualização deve ser igual ou posterior à Data Origem.")

    # 1) Fator de correção principal (IPCA) data_origem → data_atualizacao
    cfg_idx = INDICES[indice_key]
    last_day = monthrange(data_atual.year, data_atual.month)[1]
    di_str = f"01/{data_origem.month:02d}/{data_origem.year}"
    df_str = f"{last_day:02d}/{data_atual.month:02d}/{data_atual.year}"
    if progress_cb:
        progress_cb(f"Buscando {cfg_idx['name']}...")
    dados_idx = fetch_serie_em_lotes(cfg_idx["serie"], di_str, df_str,
                                    progress_cb=progress_cb)
    if not dados_idx:
        raise ValueError(f"A API do BCB não retornou dados de {cfg_idx['name']}.")

    detalhe_competencias = []
    if usar_competencias:
        # Corrige cada competência a partir do mês do VENCIMENTO (= mês seguinte
        # ao da competência), alinhando com a lógica do Demonstrativo Previdenciário.
        # Ex.: competência jul/23 → vencimento ago/23; IPCA começa em ago/23.
        valor_atualizado = Decimal("0.00")
        for c in competencias_in:
            c_data = c["data"]
            c_valor = Decimal(str(c["valor"]))
            if c_data > data_atual:
                raise ValueError(
                    f"A competência {c_data.strftime('%m/%Y')} é posterior à "
                    f"Data de Atualização. Verifique as datas.")
            # Mês do vencimento = mês seguinte ao da competência
            if c_data.month == 12:
                venc_month, venc_year = 1, c_data.year + 1
            else:
                venc_month, venc_year = c_data.month + 1, c_data.year
            f_c, _ = _produtorio_indice_meses(
                dados_idx,
                venc_month, venc_year,
                data_atual.month, data_atual.year,
            )
            c_corrigido = (c_valor * f_c).quantize(Decimal("0.01"))
            detalhe_competencias.append({
                "data": c_data,
                "venc_month": venc_month,
                "venc_year": venc_year,
                "descricao": c.get("descricao", ""),
                "valor": c_valor,
                "fator": f_c,
                "valor_corrigido": c_corrigido,
            })
            valor_atualizado += c_corrigido
        valor_atualizado = valor_atualizado.quantize(Decimal("0.01"))
        # Fator "médio" só para exibição (valor atualizado / valor nominal)
        if valor_origem > 0:
            fator = (valor_atualizado / valor_origem)
        else:
            fator = Decimal("1")
        qtd_meses = len(competencias_in)
    else:
        fator, qtd_meses = _produtorio_indice_meses(
            dados_idx,
            data_origem.month, data_origem.year,
            data_atual.month, data_atual.year,
        )
        valor_atualizado = (valor_origem * fator).quantize(Decimal("0.01"))

    # 2) Multa
    aplicar_multa = bool(config.get("aplicar_multa", False))
    multa_pct = Decimal(str(config.get("multa_pct", "0.10")))
    multa_sobre = config.get("multa_sobre", "atualizado")
    if aplicar_multa:
        base_multa = valor_atualizado if multa_sobre == "atualizado" else valor_origem
        multa = (base_multa * multa_pct).quantize(Decimal("0.01"))
    else:
        multa = Decimal("0.00")
        base_multa = Decimal("0.00")

    # 3) Juros
    aplicar_juros = bool(config.get("aplicar_juros", False))
    juros_mes = Decimal(str(config.get("juros_mensais_pct", "0.01")))
    juros_desde = config.get("juros_desde", "notificacao")
    data_notif = config.get("data_notificacao")
    if aplicar_juros:
        if juros_desde == "notificacao":
            if not data_notif:
                raise ValueError(
                    "Para aplicar juros a partir da notificação, "
                    "informe a Data de Notificação.")
            data_inicio_juros = data_notif
        else:
            data_inicio_juros = data_origem

        if usar_competencias:
            # Modo "várias competências": cada competência tem seu próprio
            # cálculo de juros em MESES INTEIROS.
            #
            # Quando juros_desde == "notificacao":
            #   meses = (y_atual - y_notif)*12 + (m_atual - m_notif)
            #   se day_atual < day_notif → meses -= 1  (BCB não conta o mês
            #   incompleto quando o dia de atualização ainda não atingiu o dia
            #   da notificação no mês corrente).
            #
            # Quando juros_desde == "origem":
            #   meses = (y_atual - y_comp)*12 + (m_atual - m_comp)
            #   (usa o mês da competência — sem correção por dia)
            juros = Decimal("0.00")
            total_meses = Decimal("0")
            qtd = Decimal(len(detalhe_competencias))
            for det in detalhe_competencias:
                # Base: SEMPRE o mês da competência (igual ao BCB).
                # A data de notificação não substitui a base — serve apenas
                # para a correção pelo dia quando o dia de atualização ainda
                # não atingiu o dia da notificação no mês corrente.
                if juros_desde == "notificacao":
                    # v2.9.39: juros correm da NOTIFICAÇÃO, só por mês
                    # COMPLETO (notif 13/11 -> 1% a partir de 13/12).
                    meses_c = _meses_completos(data_notif, data_atual)
                else:
                    # "origem": mantém a regra anterior (mês da competência)
                    ref_month = det["data"].month
                    ref_year  = det["data"].year
                    meses_c   = (data_atual.year - ref_year) * 12 + \
                                (data_atual.month - ref_month)
                    if meses_c < 0:
                        meses_c = 0
                meses_c_dec = Decimal(meses_c)
                juros_c = (det["valor_corrigido"] * juros_mes *
                          meses_c_dec).quantize(Decimal("0.01"))
                det["meses_juros"] = meses_c_dec
                det["juros"] = juros_c
                juros += juros_c
                total_meses += meses_c_dec
            meses_atraso_juros = (
                (total_meses / qtd) if qtd > 0 else Decimal("0")
            )
        else:
            # Modo "débito único" (comportamento original, com dias/30)
            if juros_desde == "notificacao":
                # v2.9.39: só meses COMPLETOS desde a notificação
                meses_atraso_juros = Decimal(
                    _meses_completos(data_inicio_juros, data_atual))
            elif data_atual < data_inicio_juros:
                meses_atraso_juros = Decimal("0")
            else:
                dias_atraso = (data_atual - data_inicio_juros).days
                meses_atraso_juros = Decimal(dias_atraso) / Decimal("30")
            juros = (valor_atualizado * juros_mes * meses_atraso_juros).quantize(Decimal("0.01"))
    else:
        juros = Decimal("0.00")
        meses_atraso_juros = Decimal("0")
        data_inicio_juros = None

    # 4) Subtotal antes de honorários e abatimentos
    subtotal = (valor_atualizado + multa + juros).quantize(Decimal("0.01"))

    # 5) Honorários
    aplicar_honor = bool(config.get("aplicar_honorarios", False))
    honor_pct = Decimal(str(config.get("honorarios_pct", "0.10")))
    if aplicar_honor:
        honorarios = (subtotal * honor_pct).quantize(Decimal("0.01"))
    else:
        honorarios = Decimal("0.00")

    # 6) Parcelas pagas (abatimento)
    parcelas_pagas = config.get("parcelas_pagas") or []
    parcelas_corrigir = bool(config.get("parcelas_corrigir", True))
    detalhe_parcelas = []
    total_parcelas_corrigido = Decimal("0.00")
    for p in parcelas_pagas:
        p_data = p["data"]
        p_valor = Decimal(str(p["valor"]))
        # Validações: parcela não pode ser depois da atualização nem antes da origem
        if p_data > data_atual:
            raise ValueError(
                f"Parcela paga em {p_data.strftime('%d/%m/%Y')} é "
                f"posterior à Data de Atualização "
                f"({data_atual.strftime('%d/%m/%Y')}). Verifique a data.")
        if p_data < data_origem:
            raise ValueError(
                f"Parcela paga em {p_data.strftime('%d/%m/%Y')} é "
                f"anterior à Data de Origem do débito "
                f"({data_origem.strftime('%d/%m/%Y')}). Verifique a data.")
        if parcelas_corrigir:
            # Corrige cada parcela: do mês de pagamento até o mês da atualização
            f_p, _ = _produtorio_indice_meses(
                dados_idx,
                p_data.month, p_data.year,
                data_atual.month, data_atual.year,
            )
            p_corrigido = (p_valor * f_p).quantize(Decimal("0.01"))
        else:
            f_p = Decimal("1")
            p_corrigido = p_valor
        detalhe_parcelas.append({
            "data": p_data,
            "valor": p_valor,
            "fator": f_p,
            "valor_corrigido": p_corrigido,
        })
        total_parcelas_corrigido += p_corrigido
    total_parcelas_corrigido = total_parcelas_corrigido.quantize(Decimal("0.01"))

    # 7) 13º Salário (mesmo índice do débito) — pode somar ou subtrair
    credito_13 = config.get("credito_13")
    credito_13_corrigido = Decimal("0.00")
    credito_13_fator = Decimal("1")
    credito_13_op = "subtrair"
    credito_13_juros = Decimal("0.00")
    credito_13_meses_juros = Decimal("0")
    credito_13_indice = ""
    if credito_13 and credito_13.get("valor"):
        c13_data = credito_13["data_fato_gerador"]
        c13_valor = Decimal(str(credito_13["valor"]))
        credito_13_op = credito_13.get("operacao", "subtrair")
        # Índice do 13º conforme a operação: SOMAR (+) usa o mesmo índice do
        # débito (ex.: IPCA); SUBTRAIR (−) usa IPC-FIPE. Busca a série no
        # período próprio do 13º (fato gerador → atualização).
        if credito_13_op == "somar":
            cfg_c13 = cfg_idx
        else:
            cfg_c13 = INDICES["IPC-SP"]
        credito_13_indice = cfg_c13["name"]
        last_d = monthrange(data_atual.year, data_atual.month)[1]
        di_c13 = f"01/{c13_data.month:02d}/{c13_data.year}"
        df_c13 = f"{last_d:02d}/{data_atual.month:02d}/{data_atual.year}"
        if progress_cb:
            progress_cb(f"Buscando {cfg_c13['name']} para o 13º...")
        dados_c13 = fetch_serie_em_lotes(cfg_c13["serie"], di_c13, df_c13,
                                        progress_cb=progress_cb)
        if not dados_c13:
            raise ValueError(
                f"A API do BCB não retornou dados de {cfg_c13['name']} "
                f"para o 13º.")
        credito_13_fator, _ = _produtorio_indice_meses(
            dados_c13,
            c13_data.month, c13_data.year,
            data_atual.month, data_atual.year,
        )
        credito_13_corrigido = (c13_valor * credito_13_fator).quantize(Decimal("0.01"))
        # Juros do 13º: SÓ quando for SOMAR (+) e os juros do débito estiverem
        # ligados. Base dos meses: do mês SUBSEQUENTE ao pagamento (Data do
        # Fato Gerador) até a data de atualização, em meses inteiros; taxa igual
        # à do débito, sobre o 13º já corrigido pelo índice do débito. No "subtrair"
        # fica sem juros. Ex.: fato gerador 12/2023 -> inicia 01/2024; ate
        # 07/2026 = 30 meses.
        if aplicar_juros and credito_13_op == "somar":
            if c13_data.month == 12:
                _m13i, _y13i = 1, c13_data.year + 1
            else:
                _m13i, _y13i = c13_data.month + 1, c13_data.year
            _meses13 = ((data_atual.year - _y13i) * 12
                        + (data_atual.month - _m13i))
            if _meses13 < 0:
                _meses13 = 0
            credito_13_meses_juros = Decimal(_meses13)
            credito_13_juros = (
                credito_13_corrigido * juros_mes * credito_13_meses_juros
            ).quantize(Decimal("0.01"))

    # 8) Total final
    sinal_c13 = Decimal("1") if credito_13_op == "somar" else Decimal("-1")
    total = (subtotal + honorarios
            - total_parcelas_corrigido
            + sinal_c13 * credito_13_corrigido
            + credito_13_juros).quantize(Decimal("0.01"))

    return {
        "config": config,
        "indice_nome": cfg_idx["name"],
        "data_origem": data_origem,
        "valor_origem": valor_origem,
        "data_atualizacao": data_atual,
        "fator": fator,
        "meses_corrigidos": qtd_meses,
        "valor_atualizado": valor_atualizado,
        "usar_competencias": usar_competencias,
        "competencias": detalhe_competencias,
        "aplicar_multa": aplicar_multa,
        "multa": multa,
        "multa_pct": multa_pct,
        "multa_sobre": multa_sobre,
        "aplicar_juros": aplicar_juros,
        "juros": juros,
        "juros_mensais_pct": juros_mes,
        "juros_desde": juros_desde,
        "data_inicio_juros": data_inicio_juros,
        "meses_atraso_juros": meses_atraso_juros,
        "subtotal": subtotal,
        "aplicar_honorarios": aplicar_honor,
        "honorarios": honorarios,
        "honorarios_pct": honor_pct,
        "parcelas_pagas": detalhe_parcelas,
        "parcelas_corrigir": parcelas_corrigir,
        "total_parcelas_corrigido": total_parcelas_corrigido,
        "credito_13": (None if not credito_13 or not credito_13.get("valor")
                      else {
                          "data": credito_13["data_fato_gerador"],
                          "valor": Decimal(str(credito_13["valor"])),
                          "fator": credito_13_fator,
                          "valor_corrigido": credito_13_corrigido,
                          "operacao": credito_13_op,
                          "juros": credito_13_juros,
                          "meses_juros": credito_13_meses_juros,
                          "indice": credito_13_indice,
                      }),
        "total": total,
    }


# ===================== Atraso de Parcela ===================== #
#
# Para UMA única parcela atrasada, cláusula contratual (Lei 13.275/2002):
# - Correção monetária IPCA do vencimento até o pagamento
# - Multa 10% sobre o valor atualizado
# - Juros 1% a.m. sobre o valor atualizado × meses de atraso

def calcular_atraso_parcela(config, progress_cb=None):
    """
    config:
      - data_vencimento: date
      - data_pagamento: date  (efetivo ou atualização)
      - valor_parcela: Decimal
      - multa_pct: Decimal (padrão 0.10)
      - juros_mensais_pct: Decimal (padrão 0.01)
      - indice_key: 'IPCA' (padrão)
    """
    data_venc = config["data_vencimento"]
    data_pag = config["data_pagamento"]
    valor = Decimal(str(config["valor_parcela"]))
    multa_pct = Decimal(str(config.get("multa_pct", "0.10")))
    juros_mes = Decimal(str(config.get("juros_mensais_pct", "0.01")))
    indice_key = config.get("indice_key", "IPCA")

    if data_pag < data_venc:
        raise ValueError("Data de Pagamento deve ser igual ou posterior ao Vencimento.")

    # Se foi pago no mesmo dia do vencimento, é "pago no prazo":
    # sem multa, sem juros, sem correção monetária (fator = 1).
    dias_atraso = (data_pag - data_venc).days
    if dias_atraso == 0:
        cfg_idx = INDICES[indice_key]
        return {
            "config": config,
            "indice_nome": cfg_idx["name"],
            "data_vencimento": data_venc,
            "data_pagamento": data_pag,
            "valor_parcela": valor,
            "fator": Decimal("1"),
            "meses_corrigidos": 0,
            "meses_atraso": Decimal("0"),
            "dias_atraso": 0,
            "valor_atualizado": valor,
            "multa_pct": multa_pct,
            "multa": Decimal("0.00"),
            "juros_mensais_pct": juros_mes,
            "juros": Decimal("0.00"),
            "total": valor,
        }

    # Correção pelo IPCA
    cfg_idx = INDICES[indice_key]
    last_day = monthrange(data_pag.year, data_pag.month)[1]
    di_str = f"01/{data_venc.month:02d}/{data_venc.year}"
    df_str = f"{last_day:02d}/{data_pag.month:02d}/{data_pag.year}"
    if progress_cb:
        progress_cb(f"Buscando {cfg_idx['name']}...")
    dados = fetch_serie_em_lotes(cfg_idx["serie"], di_str, df_str,
                                progress_cb=progress_cb)
    if not dados:
        raise ValueError(f"A API do BCB não retornou dados de {cfg_idx['name']}.")

    fator, qtd_meses = _produtorio_indice_meses(
        dados,
        data_venc.month, data_venc.year,
        data_pag.month, data_pag.year,
    )
    valor_atualizado = (valor * fator).quantize(Decimal("0.01"))

    # Multa 10% sobre valor atualizado
    multa = (valor_atualizado * multa_pct).quantize(Decimal("0.01"))

    # Juros 1% a.m. × meses de atraso, sobre valor atualizado
    meses_atraso = Decimal(dias_atraso) / Decimal("30")
    juros = (valor_atualizado * juros_mes * meses_atraso).quantize(Decimal("0.01"))

    total = (valor_atualizado + multa + juros).quantize(Decimal("0.01"))

    return {
        "config": config,
        "indice_nome": cfg_idx["name"],
        "data_vencimento": data_venc,
        "data_pagamento": data_pag,
        "valor_parcela": valor,
        "fator": fator,
        "meses_corrigidos": qtd_meses,
        "meses_atraso": meses_atraso,
        "dias_atraso": dias_atraso,
        "valor_atualizado": valor_atualizado,
        "multa_pct": multa_pct,
        "multa": multa,
        "juros_mensais_pct": juros_mes,
        "juros": juros,
        "total": total,
    }


# ===================== Simulador IRPF (Receita Federal) ===================== #
#
# Tabelas progressivas mensais oficiais da Receita Federal.
# Cada entrada é uma vigência com a lista de faixas:
# (limite_superior, aliquota_decimal, parcela_a_deduzir)
# A última faixa usa limite_superior=None (sem teto).
# Fonte: Lei 11.482/2007, MP 1.171/2023, Lei 14.663/2023, MP 1.294/2025.

IRPF_TABELAS = [
    # (data_inicio_vigencia, faixas, desconto_simplificado_mensal)
    (date(2015, 4, 1), [
        (Decimal("1903.98"),  Decimal("0.000"), Decimal("0.00")),
        (Decimal("2826.65"),  Decimal("0.075"), Decimal("142.80")),
        (Decimal("3751.05"),  Decimal("0.150"), Decimal("354.80")),
        (Decimal("4664.68"),  Decimal("0.225"), Decimal("636.13")),
        (None,                Decimal("0.275"), Decimal("869.36")),
    ], None),  # antes de mai/2023 não havia desconto simplificado mensal

    (date(2023, 5, 1), [
        (Decimal("2112.00"),  Decimal("0.000"), Decimal("0.00")),
        (Decimal("2826.65"),  Decimal("0.075"), Decimal("158.40")),
        (Decimal("3751.05"),  Decimal("0.150"), Decimal("370.40")),
        (Decimal("4664.68"),  Decimal("0.225"), Decimal("651.73")),
        (None,                Decimal("0.275"), Decimal("884.96")),
    ], Decimal("528.00")),

    (date(2024, 2, 1), [
        (Decimal("2259.20"),  Decimal("0.000"), Decimal("0.00")),
        (Decimal("2826.65"),  Decimal("0.075"), Decimal("169.44")),
        (Decimal("3751.05"),  Decimal("0.150"), Decimal("381.44")),
        (Decimal("4664.68"),  Decimal("0.225"), Decimal("662.77")),
        (None,                Decimal("0.275"), Decimal("896.00")),
    ], Decimal("564.80")),

    (date(2025, 5, 1), [
        (Decimal("2428.80"),  Decimal("0.000"), Decimal("0.00")),
        (Decimal("2826.65"),  Decimal("0.075"), Decimal("182.16")),
        (Decimal("3751.05"),  Decimal("0.150"), Decimal("394.16")),
        (Decimal("4664.68"),  Decimal("0.225"), Decimal("675.49")),
        (None,                Decimal("0.275"), Decimal("908.73")),
    ], Decimal("607.20")),

    # Tabela 2026: mesma da MP 1.294/2025 (alíquotas e faixas mantidas pela
    # Lei 15.270/2025). Os redutores de IR para faixas até R$ 7.350 da
    # Reforma da Renda NÃO estão aplicados nesta calculadora — quem precisar
    # deve usar o simulador oficial da Receita.
    (date(2026, 1, 1), [
        (Decimal("2428.80"),  Decimal("0.000"), Decimal("0.00")),
        (Decimal("2826.65"),  Decimal("0.075"), Decimal("182.16")),
        (Decimal("3751.05"),  Decimal("0.150"), Decimal("394.16")),
        (Decimal("4664.68"),  Decimal("0.225"), Decimal("675.49")),
        (None,                Decimal("0.275"), Decimal("908.73")),
    ], Decimal("607.20")),
]

# Dedução mensal por dependente (fixa desde 2015)
IRPF_DEDUCAO_DEPENDENTE = Decimal("189.59")


def _irpf_tabela_vigente(competencia):
    """Retorna (faixas, desconto_simplificado) vigentes no mês/ano."""
    vigente = IRPF_TABELAS[0]
    for entry in IRPF_TABELAS:
        if competencia >= entry[0]:
            vigente = entry
        else:
            break
    return vigente[1], vigente[2]


def _irpf_imposto_pela_tabela(base_calculo, faixas):
    """Aplica a tabela progressiva sobre a base de cálculo.
    Usa fórmula simplificada: alíquota da faixa × base − parcela a deduzir."""
    if base_calculo <= 0:
        return Decimal("0.00"), Decimal("0.000"), Decimal("0.00")
    for limite, aliquota, deducao in faixas:
        if limite is None or base_calculo <= limite:
            imposto = (base_calculo * aliquota - deducao).quantize(Decimal("0.01"))
            if imposto < 0:
                imposto = Decimal("0.00")
            return imposto, aliquota, deducao
    return Decimal("0.00"), Decimal("0.000"), Decimal("0.00")


def _irpf_redutor_lei_15270(base_calculo, competencia):
    """Redutor da Lei 15.270/2025 (Reforma da Renda), válido a partir de
    janeiro/2026. Aplicado sobre o imposto devido na base mensal.

    Fórmula (Receita Federal):
    - Base ≤ R$ 5.000,00: redutor fixo de R$ 312,89 (limitado ao imposto)
    - Base entre R$ 5.000,01 e R$ 7.350,00: R$ 978,62 − (0,133145 × base)
    - Base > R$ 7.350,00: sem redutor (R$ 0,00)

    O redutor nunca pode ser maior que o imposto devido (não há restituição).
    """
    if competencia < date(2026, 1, 1):
        return Decimal("0.00")

    if base_calculo <= Decimal("5000.00"):
        return Decimal("312.89")
    elif base_calculo <= Decimal("7350.00"):
        redutor = (Decimal("978.62") - Decimal("0.133145") * base_calculo)
        if redutor < 0:
            redutor = Decimal("0.00")
        return redutor.quantize(Decimal("0.01"))
    else:
        return Decimal("0.00")


def calcular_irpf(config):
    """
    config:
      - ano: int (ano-calendário, 2015..2026)
      - mes: int (1..12)
      - rendimentos: Decimal (rendimentos tributáveis no mês)
      - previdencia_oficial: Decimal (INSS / Funprev / Funfin)
      - dependentes: int (quantidade)
      - pensao_alimenticia: Decimal
      - outras_deducoes: Decimal (Funpresp, FAPI, Carnê-Leão, Livro Caixa)

    Aplica a regra "mais benéfico ao contribuinte" entre deduções totais e
    desconto simplificado (quando disponível na vigência).
    Retorna dict com detalhes e imposto devido.
    """
    ano = int(config["ano"])
    mes = int(config["mes"])
    rendimentos = Decimal(str(config.get("rendimentos", "0")))
    prev_oficial = Decimal(str(config.get("previdencia_oficial", "0")))
    deps = int(config.get("dependentes", 0))
    pensao = Decimal(str(config.get("pensao_alimenticia", "0")))
    outras = Decimal(str(config.get("outras_deducoes", "0")))

    if ano < 2015 or ano > 2026:
        raise ValueError("Ano-calendário deve estar entre 2015 e 2026.")
    if mes < 1 or mes > 12:
        raise ValueError("Mês deve estar entre 1 e 12.")
    if rendimentos < 0:
        raise ValueError("Rendimentos não podem ser negativos.")

    competencia = date(ano, mes, 1)
    faixas, desc_simpl = _irpf_tabela_vigente(competencia)

    # Deduções legais
    ded_dep = (IRPF_DEDUCAO_DEPENDENTE * deps).quantize(Decimal("0.01"))
    ded_total = (prev_oficial + ded_dep + pensao + outras).quantize(Decimal("0.01"))

    # Desconto simplificado (se disponível)
    if desc_simpl is not None:
        # No regime atual o desconto simplificado limita o teto da isenção,
        # equivalente a 25% do limite da faixa isenta. Aplica-se diretamente
        # como dedução alternativa, comparando com ded_total.
        if desc_simpl > ded_total:
            deducao_utilizada = desc_simpl
            regime = "simplificado"
        else:
            deducao_utilizada = ded_total
            regime = "completo"
    else:
        deducao_utilizada = ded_total
        regime = "completo"

    base_calculo = (rendimentos - deducao_utilizada).quantize(Decimal("0.01"))
    if base_calculo < 0:
        base_calculo = Decimal("0.00")

    imposto_bruto, aliquota_faixa, parcela_deduzir = _irpf_imposto_pela_tabela(
        base_calculo, faixas)

    # Redutor da Lei 15.270/2025 (somente a partir de jan/2026)
    redutor = _irpf_redutor_lei_15270(base_calculo, competencia)
    if redutor > imposto_bruto:
        redutor = imposto_bruto  # nunca devolve mais do que devido

    imposto = (imposto_bruto - redutor).quantize(Decimal("0.01"))
    if imposto < 0:
        imposto = Decimal("0.00")

    # Demonstrativo por faixa: para cada uma das 5 faixas, mostra a parcela
    # da base que se encaixa nela, a alíquota e o valor calculado.
    demonstrativo_faixas = []
    limite_anterior = Decimal("0.00")
    for limite, aliquota, _ded in faixas:
        if limite is None:
            base_faixa = (base_calculo - limite_anterior).quantize(Decimal("0.01"))
        else:
            limite_efetivo = min(base_calculo, limite)
            base_faixa = (limite_efetivo - limite_anterior).quantize(Decimal("0.01"))
        if base_faixa < 0:
            base_faixa = Decimal("0.00")
        valor_faixa = (base_faixa * aliquota).quantize(Decimal("0.0001"))
        demonstrativo_faixas.append({
            "limite": limite,
            "limite_anterior": limite_anterior,
            "base_faixa": base_faixa,
            "aliquota": aliquota,
            "valor_imposto": valor_faixa,
        })
        if limite is not None:
            limite_anterior = limite

    if rendimentos > 0:
        # Simulador da Receita trunca em 2 casas (ROUND_DOWN), não arredonda
        from decimal import ROUND_DOWN as _RD
        aliquota_efetiva = (imposto / rendimentos * Decimal("100")).quantize(
            Decimal("0.01"), rounding=_RD)
    else:
        aliquota_efetiva = Decimal("0.00")

    return {
        "ano": ano,
        "mes": mes,
        "competencia": competencia,
        "rendimentos": rendimentos,
        "previdencia_oficial": prev_oficial,
        "dependentes": deps,
        "deducao_dependentes": ded_dep,
        "pensao_alimenticia": pensao,
        "outras_deducoes": outras,
        "deducoes_completas": ded_total,
        "desconto_simplificado_disponivel": desc_simpl or Decimal("0.00"),
        "regime": regime,
        "deducao_utilizada": deducao_utilizada,
        "base_calculo": base_calculo,
        "aliquota_faixa": aliquota_faixa,
        "parcela_a_deduzir": parcela_deduzir,
        "imposto_bruto": imposto_bruto,
        "redutor_lei_15270": redutor,
        "imposto": imposto,
        "aliquota_efetiva_pct": aliquota_efetiva,
        "faixas": faixas,
        "demonstrativo_faixas": demonstrativo_faixas,
    }


# ===================== Cálculo em Lote Simples ===================== #

def calcular_lote(linhas, progress_cb=None):
    """
    linhas: list of dicts:
      - indice_key
      - mes_ini, ano_ini, mes_fim, ano_fim
      - valor: Decimal ou None
      - descricao (opcional)

    Retorna list of dicts com resultado por linha.
    """
    resultados = []
    total = len(linhas)
    for i, linha in enumerate(linhas):
        if progress_cb:
            progress_cb(f"Calculando linha {i+1}/{total}...")
        try:
            res = calcular_unificado(
                linha["indice_key"],
                linha["mes_ini"], linha["ano_ini"],
                linha["mes_fim"], linha["ano_fim"],
                linha.get("valor"),
                progress_cb=None,  # silencia para não inundar UI
            )
            resultados.append({
                "ok": True,
                "descricao": linha.get("descricao", ""),
                "indice_key": linha["indice_key"],
                "indice_nome": res["indice_nome"],
                "periodo": res["periodo"],
                "meses": res["meses"],
                "fator": res["fator"],
                "variacao": res["variacao"],
                "valor_informado": res["valor_informado"],
                "valor_corrigido": res["valor_corrigido"],
                "erro": None,
            })
        except Exception as e:
            resultados.append({
                "ok": False,
                "descricao": linha.get("descricao", ""),
                "indice_key": linha.get("indice_key"),
                "indice_nome": "",
                "periodo": "",
                "meses": 0,
                "fator": None,
                "variacao": None,
                "valor_informado": linha.get("valor"),
                "valor_corrigido": None,
                "erro": str(e),
            })
    return resultados


# ===================== Import/Export CSV ===================== #

def exportar_csv_lote(filepath, resultados):
    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Descrição", "Índice", "Período", "Meses/Dias",
                   "Fator", "Variação (%)", "Valor Informado", "Valor Corrigido",
                   "Erro"])
        for r in resultados:
            w.writerow([
                r.get("descricao", ""),
                r.get("indice_nome", "") or r.get("indice_key", ""),
                r.get("periodo", ""),
                str(r.get("meses", "")),
                fmt_fator(r.get("fator")) if r.get("fator") else "",
                fmt_percent(r.get("variacao")) if r.get("variacao") else "",
                fmt_brl(r.get("valor_informado")) if r.get("valor_informado") else "",
                fmt_brl(r.get("valor_corrigido")) if r.get("valor_corrigido") else "",
                r.get("erro") or "",
            ])


def importar_csv_lote(filepath):
    """Lê CSV no formato (delimitador ; ou ,): Descrição; Índice; DataIni; DataFim; Valor"""
    linhas = []
    with open(filepath, "r", encoding="utf-8-sig") as f:
        # autodetect delim
        sample = f.read(2048)
        f.seek(0)
        delim = ";" if sample.count(";") > sample.count(",") else ","
        reader = csv.reader(f, delimiter=delim)
        header = None
        for row in reader:
            if not row or all(not c.strip() for c in row):
                continue
            if header is None:
                header = [c.strip().lower() for c in row]
                continue
            # row: tentar mapear
            d = {}
            for i, val in enumerate(row):
                if i < len(header):
                    d[header[i]] = val.strip()
            # encontrar campos por nome aproximado
            desc = d.get("descrição") or d.get("descricao") or ""
            indice = (d.get("índice") or d.get("indice") or "IPCA").upper().strip()
            data_ini = d.get("data inicial") or d.get("data ini") or d.get("inicial") or ""
            data_fim = d.get("data final") or d.get("data fim") or d.get("final") or ""
            valor = d.get("valor") or ""
            linhas.append({
                "descricao": desc, "indice": indice,
                "data_ini": data_ini, "data_fim": data_fim, "valor": valor,
            })
    return linhas


def exportar_csv_demo(filepath, resultado):
    """Exporta o demonstrativo para CSV no formato estendido."""
    linhas = resultado["linhas"]
    totais = resultado["totais"]
    config = resultado["config"]
    eh_selic = config["indice_key"] == "SELIC"
    _lsa = config.get("label_seg_abrev", "Seg.")
    _lpa = config.get("label_pat_abrev", "Pat.")
    _lsf = config.get("label_seg_full", "Segurado")
    _lpf = config.get("label_pat_full", "Patronal")
    _rtit = config.get("titulo_relatorio")

    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([(_rtit + f" — Correção por {resultado['indice_nome']}") if _rtit else f"Demonstrativo - Correção por {resultado['indice_nome']}"])
        w.writerow([f"Data de Atualização: {config['data_atualizacao'].strftime('%d/%m/%Y')}"])
        w.writerow([f"Alíquota {_lsf}: {config['aliquota_seg']*100:.0f}% | {_lpf}: {config['aliquota_pat']*100:.0f}%"])
        w.writerow([])

        if eh_selic:
            w.writerow([
                "Competência", "Descrição", "Base de Cálculo", "Vencimento",
                "Fator Selic",
                f"Devido {_lsa}", f"Atualizado {_lsa}", f"1% {_lsa}", f"Multa {_lsa}", f"Total {_lsa}",
                f"Devido {_lpa}", f"Atualizado {_lpa}", f"1% {_lpa}", f"Multa {_lpa}", f"Total {_lpa}",
                "Total Geral", "Situação",
            ])
            for l in linhas:
                w.writerow([
                    l["competencia"], l["descricao"], fmt_brl(l["base"]),
                    l["vencimento"].strftime("%d/%m/%Y"),
                    fmt_fator(l["fator"]),
                    fmt_brl(l["valor_devido_seg"]), fmt_brl(l["valor_atual_seg"]),
                    fmt_brl(l["juros_seg"]), fmt_brl(l["multa_seg"]),
                    fmt_brl(l["total_seg"]),
                    fmt_brl(l["valor_devido_pat"]), fmt_brl(l["valor_atual_pat"]),
                    fmt_brl(l["juros_pat"]), fmt_brl(l["multa_pat"]),
                    fmt_brl(l["total_pat"]),
                    fmt_brl(l["total_geral"]), l["situacao"],
                ])
        else:
            w.writerow([
                "Competência", "Descrição", "Base de Cálculo", "Vencimento",
                "Fator Índice", "Meses",
                f"Devido {_lsa}", f"Atualizado {_lsa}", f"Juros {_lsa}", f"Total {_lsa}",
                f"Devido {_lpa}", f"Atualizado {_lpa}", f"Juros {_lpa}", f"Total {_lpa}",
                "Total Geral", "Situação",
            ])
            for l in linhas:
                w.writerow([
                    l["competencia"], l["descricao"], fmt_brl(l["base"]),
                    l["vencimento"].strftime("%d/%m/%Y"),
                    fmt_fator(l["fator"]),
                    f"{float(l['meses_atraso']):.2f}".replace(".", ","),
                    fmt_brl(l["valor_devido_seg"]), fmt_brl(l["valor_atual_seg"]),
                    fmt_brl(l["juros_seg"]), fmt_brl(l["total_seg"]),
                    fmt_brl(l["valor_devido_pat"]), fmt_brl(l["valor_atual_pat"]),
                    fmt_brl(l["juros_pat"]), fmt_brl(l["total_pat"]),
                    fmt_brl(l["total_geral"]), l["situacao"],
                ])

        w.writerow([])
        w.writerow([
            "TOTAIS:", "", fmt_brl(totais["base_total"]), "", "", "",
            fmt_brl(totais["valor_devido_seg"]),
            fmt_brl(totais["valor_atual_seg"]),
            fmt_brl(totais["juros_seg"]),
            fmt_brl(totais["total_seg"]),
            fmt_brl(totais["valor_devido_pat"]),
            fmt_brl(totais["valor_atual_pat"]),
            fmt_brl(totais["juros_pat"]),
            fmt_brl(totais["total_pat"]),
            fmt_brl(totais["total_geral"]),
        ])
        # Honorários (se aplicável)
        if totais.get("aplicar_honorarios") and totais.get("honorarios", Decimal("0")) > 0:
            pct_str = f"{float(totais['honorarios_pct'])*100:.1f}".replace(".", ",")
            w.writerow([])
            w.writerow([f"HONORÁRIOS ({pct_str}% sobre o total):", "", "", "", "", "",
                       "", "", "", "", "", "", "", "",
                       fmt_brl(totais["honorarios"])])
            w.writerow(["TOTAL + HONORÁRIOS:", "", "", "", "", "",
                       "", "", "", "", "", "", "", "",
                       fmt_brl(totais["total_com_honorarios"])])


_MESES_PT = {
    "janeiro": "01", "fevereiro": "02", "março": "03", "marco": "03",
    "abril": "04", "maio": "05", "junho": "06", "julho": "07",
    "agosto": "08", "setembro": "09", "outubro": "10",
    "novembro": "11", "dezembro": "12",
    "jan": "01", "fev": "02", "mar": "03", "abr": "04",
    "mai": "05", "jun": "06", "jul": "07", "ago": "08",
    "set": "09", "out": "10", "nov": "11", "dez": "12",
}

def _normalizar_competencia_import(s):
    """Converte competência importada para MM/AAAA.
    Aceita: 'Março/2015', 'março/2015', 'Mar/2015', '3/2015', '03/2015', '2015-03'.
    Retorna a string original se não reconhecer.
    """
    if not s:
        return s
    s = str(s).strip()
    # Já está no formato MM/AAAA
    if re.match(r"^\d{2}/\d{4}$", s):
        return s
    # Formato AAAA-MM (ISO)
    m = re.match(r"^(\d{4})[-/](\d{1,2})$", s)
    if m:
        return f"{int(m.group(2)):02d}/{m.group(1)}"
    # Formato M/AAAA ou MM/AAAA numérico
    m = re.match(r"^(\d{1,2})[/\-](\d{4})$", s)
    if m:
        return f"{int(m.group(1)):02d}/{m.group(2)}"
    # Formato "Nome/AAAA" ou "Nome AAAA"
    m = re.match(r"^([A-Za-zçÇãÃõÕêÊéÉáÁóÓúÚíÍ]+)[/\s\-]+(\d{2,4})$", s)
    if m:
        nome = m.group(1).lower()
        ano = m.group(2)
        # Expande ano com 2 dígitos: 00-99 → 2000-2099
        if len(ano) == 2:
            ano = "20" + ano
        # Remove acentos simples para lookup
        nome = nome.replace("ç", "c").replace("ã", "a").replace("õ", "o")
        num = _MESES_PT.get(nome) or _MESES_PT.get(nome[:3])
        if num:
            return f"{num}/{ano}"
    return s


def _normalizar_valor_import(v):
    """Normaliza valores numéricos para o formato brasileiro 'x.xxx,xx'.
    - float/int do openpyxl → formata diretamente
    - '1.234,56' → '1.234,56' (já OK)
    - '1234.56'  → '1.234,56' (ponto decimal internacional)
    - '1234,56'  → '1.234,56'
    - '1.234'    → '1.234,00' (ponto como milhar)
    """
    if v is None or v == "":
        return ""
    # Valor numérico do openpyxl
    if isinstance(v, (int, float)):
        return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    s = str(v).strip().replace("R$", "").replace(" ", "")
    if not s:
        return ""
    # Já tem vírgula → formato brasileiro
    if "," in s:
        # remove pontos de milhar e deixa a vírgula decimal
        s = s.replace(".", "").replace(",", ",")
        return s
    # Só tem ponto
    if "." in s:
        partes = s.split(".")
        decimais = partes[-1]
        if len(decimais) == 2:
            # ponto decimal: "1234.56" → "1234,56"
            inteiro = "".join(partes[:-1])
            return inteiro + "," + decimais
        else:
            # ponto de milhar: "1.234" → "1234"
            return s.replace(".", "")
    return s


def importar_csv_demo(filepath):
    """Lê CSV de competências: Competência (MM/AAAA); Descrição; Base"""
    linhas = []
    with open(filepath, "r", encoding="utf-8-sig") as f:
        sample = f.read(2048)
        f.seek(0)
        delim = ";" if sample.count(";") > sample.count(",") else ","
        reader = csv.reader(f, delimiter=delim)
        header = None
        for row in reader:
            if not row or all(not c.strip() for c in row):
                continue
            if header is None:
                header = [c.strip().lower() for c in row]
                continue
            d = {}
            for i, val in enumerate(row):
                if i < len(header):
                    d[header[i]] = val.strip()
            comp = d.get("competência") or d.get("competencia") or ""
            desc = d.get("descrição") or d.get("descricao") or ""
            base = d.get("base de cálculo") or d.get("base de calculo") or d.get("base") or ""
            linhas.append({
                "competencia": _normalizar_competencia_import(comp),
                "descricao": desc,
                "base": _normalizar_valor_import(base),
            })
    return linhas


# ===================== Import/Export XLSX (opcional) ===================== #
#
# Estilização profissional: cabeçalho azul institucional, zebra colorida,
# totais destacados, situação colorida (verde/vermelho), formato de moeda
# brasileira, freeze panes, larguras otimizadas, altura generosa.

# Paleta XLSX
_XL_AZUL = "003366"
_XL_AZUL_CLARO = "DDE7F0"
_XL_AZUL_MEDIO = "5A85B5"
_XL_VERDE = "1F6F3F"
_XL_VERDE_CLARO = "E8F4ED"
_XL_VERMELHO = "9E2C1E"
_XL_VERMELHO_CLARO = "FCEAE7"
_XL_CINZA = "F4F6F8"
_XL_BORDA = "B8C2CC"
_XL_AMARELO = "FFF6D5"
_XL_TEXTO = "1A2733"

_MONEY_FMT_BR = '_-"R$ "* #,##0.00_-;-"R$ "* #,##0.00_-;_-"R$ "* "-"??_-;_-@_-'
_FATOR_FMT = "#,##0.0000000"
_PERCENT_FMT = '#,##0.0000"%"'
_NUM_FMT = "#,##0.00"


def _xl_border_thin(color=_XL_BORDA):
    s = Side(border_style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _xl_apply_borders(ws, row_ini, row_fim, col_ini, col_fim, color=_XL_BORDA):
    b = _xl_border_thin(color)
    for r in range(row_ini, row_fim + 1):
        for c in range(col_ini, col_fim + 1):
            ws.cell(row=r, column=c).border = b


def _xl_title_block(ws, num_cols, title, subtitle="", info="", start_row=1):
    """Bloco de título estilizado em 3 linhas (mais 1 vazia).
    start_row permite posicionar o bloco após o cabeçalho institucional."""
    last_col_letter = get_column_letter(num_cols)
    r = start_row

    # Linha r - faixa azul com título
    ws.row_dimensions[r].height = 36
    ws.merge_cells(f"A{r}:{last_col_letter}{r}")
    c = ws.cell(row=r, column=1)
    c.value = title
    c.font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=_XL_AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center")

    # Linha r+1 - subtítulo
    if subtitle:
        ws.row_dimensions[r + 1].height = 22
        ws.merge_cells(f"A{r+1}:{last_col_letter}{r+1}")
        c2 = ws.cell(row=r + 1, column=1)
        c2.value = subtitle
        c2.font = Font(name="Calibri", size=11, bold=True, color=_XL_AZUL)
        c2.fill = PatternFill("solid", fgColor=_XL_AZUL_CLARO)
        c2.alignment = Alignment(horizontal="center", vertical="center")

    # Linha r+2 - info
    if info:
        ws.row_dimensions[r + 2].height = 20
        ws.merge_cells(f"A{r+2}:{last_col_letter}{r+2}")
        c3 = ws.cell(row=r + 2, column=1)
        c3.value = info
        c3.font = Font(name="Calibri", size=9, italic=True, color="555555")
        c3.alignment = Alignment(horizontal="center", vertical="center")

    # Linha r+3 - faixa fina para "respirar"
    ws.row_dimensions[r + 3].height = 6

    return r + 4  # próxima linha disponível


def _xl_processo_block(ws, num_cols, dados, start_row):
    """Cabeçalho institucional do IPREM + dados do processo em formato de
    tabela profissional (label | valor | label | valor), com faixas
    coloridas para o cabeçalho institucional."""
    if not dados:
        return start_row

    last_col_letter = get_column_letter(num_cols)

    # Divide as colunas em 4 regiões: label-e, valor-e, label-d, valor-d.
    # As proporções dependem de num_cols (9 no Lote, 16/17 no Demo).
    if num_cols >= 12:
        label_e_end = 2          # A:B
        valor_e_end = num_cols // 2     # C:meio
        label_d_start = (num_cols // 2) + 1
        label_d_end = (num_cols // 2) + 2
        valor_d_start = (num_cols // 2) + 3
    else:
        # Tabelas mais estreitas (Lote, 9 cols)
        label_e_end = 2          # A:B
        valor_e_end = 4          # C:D
        label_d_start = 5        # E
        label_d_end = 6          # E:F
        valor_d_start = 7        # G

    LE_END = get_column_letter(label_e_end)
    VE_END = get_column_letter(valor_e_end)
    LD_START = get_column_letter(label_d_start)
    LD_END = get_column_letter(label_d_end)
    VD_START = get_column_letter(valor_d_start)

    # Cores e bordas
    BG_BRANCO = "FFFFFF"
    BG_LINHA  = "F8F9FB"  # branco ligeiramente cinzento para alternar
    side_top  = Side(border_style="thin", color="C5CDD6")
    side_sep  = Side(border_style="thin", color="C5CDD6")
    side_strong = Side(border_style="medium", color="003366")

    def _aplicar_estilo_row(row, fill_color):
        """Pinta o fundo de todas as células da row com a cor dada, sem
        bordas internas. Isso garante que o XLSX não renderize 'gaps'
        cinzas em colunas vazias dentro do merge."""
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.fill = PatternFill("solid", fgColor=fill_color)
            cell.border = Border()

    def _faixa(row, text, *, fill, font_color, font_size=11, height=22, bold=True):
        """Faixa inteira A:last, com fundo colorido e texto centralizado."""
        ws.row_dimensions[row].height = height
        _aplicar_estilo_row(row, fill)
        # Texto e fonte só na primeira célula (Excel respeita merge)
        c = ws.cell(row=row, column=1, value=text)
        c.font = Font(name="Calibri", size=font_size, bold=bold, color=font_color)
        c.alignment = Alignment(horizontal="center", vertical="center")
        # Aplica fonte/alignment também na linha toda (defensivo)
        for col in range(2, num_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = Font(name="Calibri", size=font_size, bold=bold,
                            color=font_color)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(f"A{row}:{last_col_letter}{row}")

    def _campo_duplo(row, label_e, valor_e, label_d, valor_d, *,
                     alt=False, height=20):
        """Linha de tabela com 4 colunas mescladas:
           [LABEL_E] [VALOR_E]  [LABEL_D] [VALOR_D]
        Labels em negrito azul, valores em texto normal preto."""
        ws.row_dimensions[row].height = height
        bg = BG_LINHA if alt else BG_BRANCO
        _aplicar_estilo_row(row, bg)

        thin_bord = Border(top=side_sep, bottom=side_sep)
        for col in range(1, num_cols + 1):
            ws.cell(row=row, column=col).border = thin_bord

        cL1 = ws.cell(row=row, column=1, value=label_e)
        cL1.font = Font(name="Calibri", size=10, bold=True, color="003366")
        cL1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cV1 = ws.cell(row=row, column=3, value=valor_e)
        cV1.font = Font(name="Calibri", size=10, color="1A2733")
        cV1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cL2 = ws.cell(row=row, column=label_d_start, value=label_d)
        cL2.font = Font(name="Calibri", size=10, bold=True, color="003366")
        cL2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cV2 = ws.cell(row=row, column=valor_d_start, value=valor_d)
        cV2.font = Font(name="Calibri", size=10, color="1A2733")
        cV2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws.merge_cells(f"A{row}:{LE_END}{row}")
        ws.merge_cells(f"C{row}:{VE_END}{row}")
        ws.merge_cells(f"{LD_START}{row}:{LD_END}{row}")
        ws.merge_cells(f"{VD_START}{row}:{last_col_letter}{row}")

    def _campo_triplo(row, lbl1, val1, lbl2, val2, lbl3, val3, *,
                      alt=False, height=20):
        """Linha com 3 grupos: [LBL1 2col][VAL1] | [LBL2 2col][VAL2] | [LBL3 2col][VAL3]
        Cada label recebe 2 colunas (igual ao _campo_duplo), resto é valor."""
        ws.row_dimensions[row].height = height
        bg = BG_LINHA if alt else BG_BRANCO
        _aplicar_estilo_row(row, bg)

        thin_bord = Border(top=side_sep, bottom=side_sep)
        for col in range(1, num_cols + 1):
            ws.cell(row=row, column=col).border = thin_bord

        # Divide num_cols em 3 terços; cada terço: label=2 cols, valor=resto
        third = num_cols // 3          # tamanho de cada terço
        # Seção 1 (cols 1 .. third)
        L1s, L1e = 1, 2
        V1s, V1e = 3, third
        # Seção 2 (cols third+1 .. 2*third)
        L2s, L2e = third + 1, third + 2
        V2s, V2e = third + 3, 2 * third
        # Seção 3 (cols 2*third+1 .. num_cols)
        L3s, L3e = 2 * third + 1, 2 * third + 2
        V3s, V3e = 2 * third + 3, num_cols

        def _celula(col_s, col_e, texto, bold=False):
            c = ws.cell(row=row, column=col_s, value=texto)
            c.font = Font(name="Calibri", size=10, bold=bold,
                          color="003366" if bold else "1A2733")
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            if col_e > col_s:
                ws.merge_cells(
                    f"{get_column_letter(col_s)}{row}:{get_column_letter(col_e)}{row}"
                )

        _celula(L1s, L1e, lbl1, bold=True)
        _celula(V1s, V1e, val1)
        _celula(L2s, L2e, lbl2, bold=True)
        _celula(V2s, V2e, val2)
        _celula(L3s, L3e, lbl3, bold=True)
        _celula(V3s, V3e, val3)

    r = start_row

    # 1) Cabeçalho azul escuro - INSTITUTO
    _faixa(r,
           "INSTITUTO DE PREVIDÊNCIA MUNICIPAL DE SÃO PAULO - IPREM  |  "
           "CNPJ: 47.109.087/0001-01",
           fill=_XL_AZUL, font_color="FFFFFF", font_size=12, height=26)
    r += 1
    # 2) Subfaixa azul clara - divisão
    _faixa(r, "IPREM/CGB/DRFPB/Divisão de Arrecadação",
           fill=_XL_AZUL_CLARO, font_color="003366",
           font_size=10, height=20)
    r += 1
    # 3) Servidor(a) | Registro Funcional | Data de Nascimento  ← mesma linha
    _campo_triplo(r,
                  "Servidor(a):",        dados.get("servidor", ""),
                  "Registro Funcional:", dados.get("registro_funcional", ""),
                  "Data de Nascimento:", dados.get("data_nascimento", ""))
    r += 1
    # 4) RG | CPF
    _campo_duplo(r,
                 "RG:",  dados.get("rg", ""),
                 "CPF:", dados.get("cpf", ""), alt=True)
    r += 1
    # 5) Faixa FUNFIN
    _faixa(r, "Fundo Financeiro (FUNFIN) - CNPJ: 46.252.639/0001-65",
           fill=_XL_AZUL_CLARO, font_color="003366",
           font_size=10, height=20)
    r += 1
    # 6) Órgão de Origem | Órgão Cessionário
    _campo_duplo(r,
                 "Órgão de Origem:",    dados.get("orgao_origem", ""),
                 "Órgão Cessionário:", dados.get("orgao_cessionario", ""))
    r += 1
    # 7) Período de Licença | Processo SEI
    _campo_duplo(r,
                 "Período de Licença:", dados.get("periodo_afastamento", ""),
                 "Processo SEI nº:",    dados.get("processo_sei", ""), alt=True)
    r += 1
    # Linha em branco fina pra separar da tabela
    ws.row_dimensions[r].height = 8
    _aplicar_estilo_row(r, BG_BRANCO)
    return r + 1


def _xl_table_header(ws, row, headers):
    """Cabeçalho da tabela estilizado com gradiente visual (cor + borda inferior mais escura)."""
    ws.row_dimensions[row].height = 38
    head_fill = PatternFill("solid", fgColor=_XL_AZUL)
    head_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    head_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_white = Side(border_style="thin", color="FFFFFF")
    thick_bot = Side(border_style="medium", color="001F3F")
    head_border = Border(left=thin_white, right=thin_white,
                        top=thin_white, bottom=thick_bot)
    for i, h in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=i, value=h)
        cell.fill = head_fill
        cell.font = head_font
        cell.alignment = head_align
        cell.border = head_border


def _xl_zebra(ws, row_ini, row_fim, num_cols):
    """Aplica zebra colorida nas linhas (alternando branco e cinza claro)."""
    for r in range(row_ini, row_fim + 1):
        if (r - row_ini) % 2 == 1:
            for c in range(1, num_cols + 1):
                ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=_XL_CINZA)


def _xl_totais_row(ws, row, num_cols, label_col=1):
    """Estiliza linha de totais (fundo destacado, fonte maior, borda dupla)."""
    ws.row_dimensions[row].height = 28
    fill = PatternFill("solid", fgColor=_XL_AZUL_CLARO)
    font = Font(name="Calibri", size=11, bold=True, color=_XL_AZUL)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    top_thick = Side(border_style="medium", color=_XL_AZUL)
    bot_thick = Side(border_style="medium", color=_XL_AZUL)
    side_thin = Side(border_style="thin", color=_XL_AZUL_MEDIO)
    border = Border(left=side_thin, right=side_thin, top=top_thick, bottom=bot_thick)

    for c in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = font
        cell.border = border
        cell.alignment = align_left if c == label_col else align_right


def _xl_status_cell(cell, status_text):
    """Colore célula de status (A REPASSAR = verde, EM ATRASO = vermelho)."""
    if not status_text:
        return
    s = status_text.upper().strip()
    if "ATRASO" in s:
        cell.fill = PatternFill("solid", fgColor=_XL_VERMELHO_CLARO)
        cell.font = Font(name="Calibri", size=9, bold=True, color=_XL_VERMELHO)
    elif "REPASSAR" in s or "PAGAR" in s:
        cell.fill = PatternFill("solid", fgColor=_XL_VERDE_CLARO)
        cell.font = Font(name="Calibri", size=9, bold=True, color=_XL_VERDE)
    else:
        cell.font = Font(name="Calibri", size=9, color=_XL_TEXTO)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _xl_set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _xl_print_setup(ws, landscape_mode=False, fit_to_width=True):
    """Configurações de impressão / página."""
    ws.print_options.horizontalCentered = True
    ws.page_setup.orientation = (ws.ORIENTATION_LANDSCAPE if landscape_mode
                                 else ws.ORIENTATION_PORTRAIT)
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    if fit_to_width:
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.6
    ws.page_margins.bottom = 0.6


def exportar_xlsx_lote(filepath, resultados, dados_processo=None):
    if not HAS_XLSX:
        raise RuntimeError("openpyxl não está instalado. Use: pip install openpyxl")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Lote"

    headers = ["Descrição", "Índice", "Período", "Meses/Dias",
               "Fator", "Variação", "Valor Informado",
               "Valor Corrigido", "Status"]
    num_cols = len(headers)

    # 1) Cabeçalho institucional IPREM (topo)
    proc_end = _xl_processo_block(ws, num_cols, dados_processo, start_row=1)

    # 2) Título do documento (abaixo do bloco IPREM)
    title_end = _xl_title_block(
        ws, num_cols,
        title="Calculadora do Cidadão · Correção em Lote",
        subtitle="Banco Central do Brasil — Reprodução não-oficial",
        info=f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}  ·  "
             f"{len(resultados)} cálculo(s)",
        start_row=proc_end if dados_processo else 1,
    )
    HEADER_ROW = title_end
    _xl_table_header(ws, HEADER_ROW, headers)

    row = HEADER_ROW + 1
    total_corrigido = Decimal("0")
    ok_count = 0
    for r in resultados:
        ws.row_dimensions[row].height = 22
        # Descrição
        ws.cell(row=row, column=1, value=r.get("descricao", "")).alignment = \
            Alignment(horizontal="left", vertical="center", indent=1)
        # Índice
        ws.cell(row=row, column=2, value=r.get("indice_nome", "")
                or r.get("indice_key", "")).alignment = \
            Alignment(horizontal="center", vertical="center")
        # Período
        ws.cell(row=row, column=3, value=r.get("periodo", "")).alignment = \
            Alignment(horizontal="center", vertical="center")
        # Qtd
        if r.get("meses"):
            c = ws.cell(row=row, column=4, value=int(r["meses"]))
            c.alignment = Alignment(horizontal="center", vertical="center")
        # Fator
        if r.get("fator"):
            c = ws.cell(row=row, column=5, value=float(r["fator"]))
            c.number_format = _FATOR_FMT
            c.alignment = Alignment(horizontal="right", vertical="center")
        # Variação
        if r.get("variacao"):
            c = ws.cell(row=row, column=6, value=float(r["variacao"]))
            c.number_format = _PERCENT_FMT
            c.alignment = Alignment(horizontal="right", vertical="center")
        # Valor informado
        if r.get("valor_informado"):
            c = ws.cell(row=row, column=7, value=float(r["valor_informado"]))
            c.number_format = _MONEY_FMT_BR
            c.alignment = Alignment(horizontal="right", vertical="center")
        # Valor corrigido (em destaque)
        if r.get("valor_corrigido"):
            total_corrigido += r["valor_corrigido"]
            c = ws.cell(row=row, column=8, value=float(r["valor_corrigido"]))
            c.number_format = _MONEY_FMT_BR
            c.font = Font(name="Calibri", size=10, bold=True, color=_XL_VERDE)
            c.alignment = Alignment(horizontal="right", vertical="center")
        # Status
        status = "OK" if r.get("ok") else f"ERRO"
        sc = ws.cell(row=row, column=9, value=status)
        if r.get("ok"):
            sc.fill = PatternFill("solid", fgColor=_XL_VERDE_CLARO)
            sc.font = Font(name="Calibri", size=9, bold=True, color=_XL_VERDE)
            ok_count += 1
        else:
            sc.fill = PatternFill("solid", fgColor=_XL_VERMELHO_CLARO)
            sc.font = Font(name="Calibri", size=9, bold=True, color=_XL_VERMELHO)
        sc.alignment = Alignment(horizontal="center", vertical="center")

        row += 1

    # Zebra (sem mexer na cor do status que já foi colorido)
    for r in range(HEADER_ROW + 1, row):
        if (r - HEADER_ROW - 1) % 2 == 1:
            for c in range(1, num_cols + 1):
                cell = ws.cell(row=r, column=c)
                # preserva preenchimento colorido (status) sobrepondo apenas branco
                if not cell.fill or cell.fill.fgColor is None or \
                   cell.fill.fgColor.value in (None, "00000000", "FFFFFFFF"):
                    cell.fill = PatternFill("solid", fgColor=_XL_CINZA)

    _xl_apply_borders(ws, HEADER_ROW, row - 1, 1, num_cols)

    # Linha em branco e total
    row += 1
    ws.cell(row=row, column=1, value="TOTAL").font = Font(bold=True)
    ws.cell(row=row, column=7, value="Total corrigido:").alignment = \
        Alignment(horizontal="right", vertical="center")
    if total_corrigido > 0:
        c = ws.cell(row=row, column=8, value=float(total_corrigido))
        c.number_format = _MONEY_FMT_BR
    _xl_totais_row(ws, row, num_cols, label_col=1)

    # Larguras
    _xl_set_widths(ws, [32, 22, 26, 12, 14, 14, 18, 20, 14])

    # Freeze e filtro
    ws.freeze_panes = ws.cell(row=HEADER_ROW + 1, column=1)
    ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(num_cols)}{row - 2}"

    _xl_print_setup(ws, landscape_mode=False)

    wb.save(filepath)


def importar_xlsx_lote(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    ws = wb.active
    linhas = []
    header = None
    for row in ws.iter_rows(values_only=True):
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue
        if header is None:
            joined = " ".join(str(c).lower() for c in row if c is not None)
            if any(k in joined for k in ["descri", "índic", "indic", "data", "valor"]):
                header = [str(c).lower().strip() if c is not None else "" for c in row]
                continue
            continue
        d = {}
        for i, val in enumerate(row):
            if i < len(header):
                d[header[i]] = "" if val is None else str(val).strip()
        desc = d.get("descrição") or d.get("descricao") or ""
        indice = (d.get("índice") or d.get("indice") or "IPCA").upper().strip()
        data_ini = d.get("data inicial") or d.get("data ini") or d.get("inicial") or ""
        data_fim = d.get("data final") or d.get("data fim") or d.get("final") or ""
        valor = d.get("valor") or ""
        if desc or indice or data_ini or valor:
            linhas.append({
                "descricao": desc, "indice": indice,
                "data_ini": data_ini, "data_fim": data_fim, "valor": valor,
            })
    return linhas


def exportar_xlsx_demo(filepath, resultado, dados_processo=None):
    if not HAS_XLSX:
        raise RuntimeError("openpyxl não está instalado. Use: pip install openpyxl")

    config = resultado["config"]
    linhas = resultado["linhas"]
    totais = resultado["totais"]
    eh_selic = config["indice_key"] == "SELIC"
    _lsa = config.get("label_seg_abrev", "Seg.")
    _lpa = config.get("label_pat_abrev", "Pat.")
    _lsf = config.get("label_seg_full", "Segurado")
    _lpf = config.get("label_pat_full", "Patronal")
    _rtit = config.get("titulo_relatorio")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Demonstrativo"

    if eh_selic:
        headers = ["Competência", "Descrição", "Base de Cálculo", "Vencimento",
                   "Fator Selic",
                   f"Devido {_lsa}", f"Atualizado {_lsa}", f"1% {_lsa}", f"Multa {_lsa}", f"Total {_lsa}",
                   f"Devido {_lpa}", f"Atualizado {_lpa}", f"1% {_lpa}", f"Multa {_lpa}", f"Total {_lpa}",
                   "Total Geral", "Situação"]
        # mapeamento de colunas
        col_total_seg = 10
        col_total_pat = 15
        col_total_geral = 16
        col_situacao = 17
    else:
        headers = ["Competência", "Descrição", "Base de Cálculo", "Vencimento",
                   "Fator Índice", "Meses Atraso",
                   f"Devido {_lsa}", f"Atualizado {_lsa}", f"Juros {_lsa}", f"Total {_lsa}",
                   f"Devido {_lpa}", f"Atualizado {_lpa}", f"Juros {_lpa}", f"Total {_lpa}",
                   "Total Geral", "Situação"]
        col_total_seg = 10
        col_total_pat = 14
        col_total_geral = 15
        col_situacao = 16

    num_cols = len(headers)

    # Cabeçalho
    aliquotas_pct = (f"{_lsf} {float(config['aliquota_seg'])*100:.0f}%  ·  "
                    f"{_lpf} {float(config['aliquota_pat'])*100:.0f}%")
    info = (f"Atualização em {config['data_atualizacao'].strftime('%d/%m/%Y')}  ·  "
            f"Alíquotas: {aliquotas_pct}  ·  "
            f"Vencimento: {config.get('venc_descricao') or ('dia ' + str(config.get('dia_vencimento', 5)) + ' do mês seguinte')}"
            + (f"  ·  Limite multa: {float(config['multa_limite_pct'])*100:.0f}%"
               if eh_selic else "")
            + f"  ·  Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}")

    # 1) Cabeçalho institucional IPREM (topo)
    proc_end = _xl_processo_block(ws, num_cols, dados_processo, start_row=1)

    # 2) Título do documento (abaixo do bloco IPREM)
    title_end = _xl_title_block(
        ws, num_cols,
        title=(_rtit or "Demonstrativo das Contribuições Previdenciárias a Recolher"),
        subtitle=f"Correção monetária por {resultado['indice_nome']}",
        info=info,
        start_row=proc_end if dados_processo else 1,
    )
    HEADER_ROW = title_end
    _xl_table_header(ws, HEADER_ROW, headers)

    # Dados
    row = HEADER_ROW + 1
    for idx, l in enumerate(linhas):
        ws.row_dimensions[row].height = 22

        # Competência
        ws.cell(row=row, column=1, value=l["competencia"]).alignment = \
            Alignment(horizontal="center", vertical="center")
        # Descrição
        ws.cell(row=row, column=2, value=l["descricao"]).alignment = \
            Alignment(horizontal="left", vertical="center", indent=1)
        # Base
        c = ws.cell(row=row, column=3, value=float(l["base"]))
        c.number_format = _MONEY_FMT_BR
        c.alignment = Alignment(horizontal="right", vertical="center")
        # Vencimento
        ws.cell(row=row, column=4, value=l["vencimento"].strftime("%d/%m/%Y"))\
            .alignment = Alignment(horizontal="center", vertical="center")
        # Fator
        c = ws.cell(row=row, column=5, value=float(l["fator"]))
        c.number_format = _FATOR_FMT
        c.alignment = Alignment(horizontal="right", vertical="center")

        if eh_selic:
            base_col_seg = 6
            base_col_pat = 11
            campos_seg = [("valor_devido_seg", base_col_seg),
                         ("valor_atual_seg", base_col_seg + 1),
                         ("juros_seg", base_col_seg + 2),
                         ("multa_seg", base_col_seg + 3),
                         ("total_seg", base_col_seg + 4)]
            campos_pat = [("valor_devido_pat", base_col_pat),
                         ("valor_atual_pat", base_col_pat + 1),
                         ("juros_pat", base_col_pat + 2),
                         ("multa_pat", base_col_pat + 3),
                         ("total_pat", base_col_pat + 4)]
        else:
            # Meses
            c = ws.cell(row=row, column=6, value=float(l["meses_atraso"]))
            c.number_format = "0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")
            base_col_seg = 7
            base_col_pat = 11
            campos_seg = [("valor_devido_seg", base_col_seg),
                         ("valor_atual_seg", base_col_seg + 1),
                         ("juros_seg", base_col_seg + 2),
                         ("total_seg", base_col_seg + 3)]
            campos_pat = [("valor_devido_pat", base_col_pat),
                         ("valor_atual_pat", base_col_pat + 1),
                         ("juros_pat", base_col_pat + 2),
                         ("total_pat", base_col_pat + 3)]

        for key, col in campos_seg + campos_pat:
            c = ws.cell(row=row, column=col, value=float(l[key]))
            c.number_format = _MONEY_FMT_BR
            c.alignment = Alignment(horizontal="right", vertical="center")

        # Totais segurado/patronal em destaque (verde, negrito)
        for col_total in (col_total_seg, col_total_pat):
            ws.cell(row=row, column=col_total).font = \
                Font(name="Calibri", size=10, bold=True, color=_XL_VERDE)

        # Total Geral (azul, negrito, fundo levemente azulado)
        c = ws.cell(row=row, column=col_total_geral, value=float(l["total_geral"]))
        c.number_format = _MONEY_FMT_BR
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.font = Font(name="Calibri", size=10, bold=True, color=_XL_AZUL)
        c.fill = PatternFill("solid", fgColor=_XL_AZUL_CLARO)

        # Situação (colorida)
        sc = ws.cell(row=row, column=col_situacao, value=l["situacao"])
        _xl_status_cell(sc, l["situacao"])

        row += 1

    # Zebra preservando células coloridas
    for r in range(HEADER_ROW + 1, row):
        if (r - HEADER_ROW - 1) % 2 == 1:
            for c in range(1, num_cols + 1):
                cell = ws.cell(row=r, column=c)
                cur_color = (cell.fill.fgColor.value
                            if cell.fill and cell.fill.fgColor else None)
                # só pinta de cinza se ainda estiver "vazio" ou branco
                if cur_color in (None, "00000000", "FFFFFFFF"):
                    cell.fill = PatternFill("solid", fgColor=_XL_CINZA)

    _xl_apply_borders(ws, HEADER_ROW, row - 1, 1, num_cols)

    # Linha de totais
    total_row = row
    ws.cell(row=total_row, column=1, value="TOTAIS")
    ws.cell(row=total_row, column=3, value=float(totais["base_total"]))\
        .number_format = _MONEY_FMT_BR

    if eh_selic:
        cols_map = {6: "valor_devido_seg", 7: "valor_atual_seg",
                   8: "juros_seg", 9: "multa_seg", 10: "total_seg",
                   11: "valor_devido_pat", 12: "valor_atual_pat",
                   13: "juros_pat", 14: "multa_pat", 15: "total_pat",
                   16: "total_geral"}
    else:
        cols_map = {7: "valor_devido_seg", 8: "valor_atual_seg",
                   9: "juros_seg", 10: "total_seg",
                   11: "valor_devido_pat", 12: "valor_atual_pat",
                   13: "juros_pat", 14: "total_pat",
                   15: "total_geral"}
    for col, key in cols_map.items():
        c = ws.cell(row=total_row, column=col, value=float(totais[key]))
        c.number_format = _MONEY_FMT_BR

    _xl_totais_row(ws, total_row, num_cols, label_col=1)

    # Realce especial pro Total Geral na linha de totais
    geral_cell = ws.cell(row=total_row, column=col_total_geral)
    geral_cell.fill = PatternFill("solid", fgColor=_XL_AZUL)
    geral_cell.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

    # Honorários (linhas extras)
    if (totais.get("aplicar_honorarios")
            and totais.get("honorarios", Decimal("0")) > 0):
        honor_row = total_row + 1
        pct = float(totais["honorarios_pct"]) * 100
        label_honor = f"HONORÁRIOS ({pct:.1f}% sobre o total geral)".replace(".", ",")

        ws.row_dimensions[honor_row].height = 24
        ws.cell(row=honor_row, column=1, value=label_honor)
        c_honor = ws.cell(row=honor_row, column=col_total_geral,
                         value=float(totais["honorarios"]))
        c_honor.number_format = _MONEY_FMT_BR
        # Estilo da linha de honorários (amarelo suave)
        honor_fill = PatternFill("solid", fgColor="FFF6D5")
        honor_font = Font(name="Calibri", size=11, bold=True, color="9C7700")
        honor_side = Side(border_style="thin", color="C4A93B")
        honor_border = Border(left=honor_side, right=honor_side,
                             top=honor_side, bottom=honor_side)
        for c in range(1, num_cols + 1):
            cell = ws.cell(row=honor_row, column=c)
            cell.fill = honor_fill
            cell.font = honor_font
            cell.border = honor_border
            cell.alignment = (Alignment(horizontal="left", vertical="center")
                             if c == 1
                             else Alignment(horizontal="right", vertical="center"))

        # Linha Total + Honorários
        thh_row = honor_row + 1
        ws.row_dimensions[thh_row].height = 30
        ws.cell(row=thh_row, column=1, value="TOTAL + HONORÁRIOS")
        c_thh = ws.cell(row=thh_row, column=col_total_geral,
                       value=float(totais["total_com_honorarios"]))
        c_thh.number_format = _MONEY_FMT_BR
        # Estilo do total final (azul escuro forte)
        thh_fill = PatternFill("solid", fgColor=_XL_AZUL)
        thh_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        thh_border = Border(
            left=Side(border_style="medium", color=_XL_AZUL),
            right=Side(border_style="medium", color=_XL_AZUL),
            top=Side(border_style="medium", color=_XL_AZUL),
            bottom=Side(border_style="medium", color=_XL_AZUL))
        for c in range(1, num_cols + 1):
            cell = ws.cell(row=thh_row, column=c)
            cell.fill = thh_fill
            cell.font = thh_font
            cell.border = thh_border
            cell.alignment = (Alignment(horizontal="left", vertical="center")
                             if c == 1
                             else Alignment(horizontal="right", vertical="center"))

    # Larguras
    if eh_selic:
        widths = [14, 24, 16, 13, 13,
                 14, 15, 12, 13, 16,
                 14, 15, 12, 13, 16,
                 17, 14]
    else:
        widths = [14, 24, 16, 13, 14, 10,
                 14, 15, 13, 16,
                 14, 15, 13, 16,
                 17, 14]
    _xl_set_widths(ws, widths)

    # Freeze pane — só linhas, sem congelar colunas
    # (congelar colunas quebra a renderização das células mescladas do cabeçalho)
    ws.freeze_panes = ws.cell(row=HEADER_ROW + 1, column=1)

    # Auto-filter
    ws.auto_filter.ref = (f"A{HEADER_ROW}:"
                        f"{get_column_letter(num_cols)}{total_row - 1}")

    _xl_print_setup(ws, landscape_mode=True)

    wb.save(filepath)


def importar_xlsx_demo(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    ws = wb.active
    linhas = []
    header = None
    for row in ws.iter_rows(values_only=True):
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue
        if header is None:
            joined = " ".join(str(c).lower() for c in row if c is not None)
            if any(k in joined for k in ["compet", "base"]):
                header = [str(c).lower().strip() if c is not None else "" for c in row]
                continue
            continue
        d = {}
        for i, val in enumerate(row):
            if i < len(header):
                d[header[i]] = "" if val is None else val  # preserva tipo numérico
        comp = d.get("competência") or d.get("competencia") or ""
        desc = d.get("descrição") or d.get("descricao") or ""
        base = d.get("base de cálculo") or d.get("base de calculo") or d.get("base") or ""
        comp = str(comp).strip()
        if "total" in comp.lower():
            continue
        if comp or base:
            linhas.append({
                "competencia": _normalizar_competencia_import(comp),
                "descricao": str(desc).strip() if desc else "",
                "base": _normalizar_valor_import(base),
            })
    return linhas


# ===================== Export PDF (opcional) ===================== #
#
# Usa reportlab. PDFs estilizados com cabeçalho institucional, tabela
# colorida, totais em destaque e rodapé com paginação. O do demonstrativo
# sai em A4 paisagem (muitas colunas); o do lote em A4 retrato.

# Cores reportlab (RGB)
_PDF_AZUL = colors.HexColor("#003366") if HAS_PDF else None
_PDF_AZUL_CLARO = colors.HexColor("#DDE7F0") if HAS_PDF else None
_PDF_AZUL_MEDIO = colors.HexColor("#5A85B5") if HAS_PDF else None
_PDF_VERDE = colors.HexColor("#1F6F3F") if HAS_PDF else None
_PDF_VERDE_CLARO = colors.HexColor("#E8F4ED") if HAS_PDF else None
_PDF_VERMELHO = colors.HexColor("#9E2C1E") if HAS_PDF else None
_PDF_VERMELHO_CLARO = colors.HexColor("#FCEAE7") if HAS_PDF else None
_PDF_CINZA = colors.HexColor("#F4F6F8") if HAS_PDF else None
_PDF_BORDA = colors.HexColor("#B8C2CC") if HAS_PDF else None
_PDF_TEXTO = colors.HexColor("#1A2733") if HAS_PDF else None


def _pdf_styles():
    """Cria estilos de parágrafo padrão."""
    base = getSampleStyleSheet()
    styles = {}
    styles["title"] = ParagraphStyle(
        "Title", parent=base["Heading1"],
        fontName="Helvetica-Bold", fontSize=15,
        textColor=colors.white, alignment=TA_CENTER, leading=18,
    )
    styles["subtitle"] = ParagraphStyle(
        "Subtitle", parent=base["Heading2"],
        fontName="Helvetica-Bold", fontSize=11,
        textColor=_PDF_AZUL, alignment=TA_CENTER, leading=14,
    )
    styles["info"] = ParagraphStyle(
        "Info", parent=base["Normal"],
        fontName="Helvetica", fontSize=8,
        textColor=colors.HexColor("#555555"),
        alignment=TA_CENTER, leading=11,
    )
    styles["foot"] = ParagraphStyle(
        "Foot", parent=base["Normal"],
        fontName="Helvetica-Oblique", fontSize=7,
        textColor=colors.HexColor("#888888"),
        alignment=TA_CENTER,
    )
    styles["small_right"] = ParagraphStyle(
        "SmallR", parent=base["Normal"],
        fontName="Helvetica", fontSize=7,
        textColor=_PDF_TEXTO, alignment=TA_RIGHT,
    )
    styles["small_left"] = ParagraphStyle(
        "SmallL", parent=base["Normal"],
        fontName="Helvetica", fontSize=7,
        textColor=_PDF_TEXTO, alignment=TA_LEFT,
    )
    styles["small_center"] = ParagraphStyle(
        "SmallC", parent=base["Normal"],
        fontName="Helvetica", fontSize=7,
        textColor=_PDF_TEXTO, alignment=TA_CENTER,
    )
    styles["status_ok"] = ParagraphStyle(
        "StatusOk", parent=base["Normal"],
        fontName="Helvetica-Bold", fontSize=7,
        textColor=_PDF_VERDE, alignment=TA_CENTER,
    )
    styles["status_err"] = ParagraphStyle(
        "StatusErr", parent=base["Normal"],
        fontName="Helvetica-Bold", fontSize=7,
        textColor=_PDF_VERMELHO, alignment=TA_CENTER,
    )
    return styles


def _pdf_header_block(num_cols_visual_width, title, subtitle, info, page_w):
    """Cria header com faixa azul + subtítulo + info, ocupando page_w."""
    styles = _pdf_styles()
    items = []

    # Faixa azul com título (tabela de 1 célula)
    title_tbl = Table(
        [[Paragraph(title, styles["title"])]],
        colWidths=[page_w],
        rowHeights=[0.9 * cm],
    )
    title_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), _PDF_AZUL),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    items.append(title_tbl)

    # Subtítulo com fundo azul claro
    if subtitle:
        sub_tbl = Table(
            [[Paragraph(subtitle, styles["subtitle"])]],
            colWidths=[page_w],
            rowHeights=[0.6 * cm],
        )
        sub_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), _PDF_AZUL_CLARO),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ]))
        items.append(sub_tbl)

    if info:
        info_tbl = Table(
            [[Paragraph(info, styles["info"])]],
            colWidths=[page_w],
            rowHeights=[0.55 * cm],
        )
        info_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F4F6F8")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ]))
        items.append(info_tbl)

    items.append(Spacer(1, 0.3 * cm))
    return items


def _pdf_processo_block(dados, page_w):
    """Bloco com cabeçalho institucional IPREM + dados do processo
    (servidor, RG, CPF etc), para inserir no topo dos PDFs do Lote e
    Demonstrativo. Retorna lista de Flowables. Não emite nada se `dados`
    estiver vazio."""
    if not dados:
        return []
    styles = _pdf_styles()
    items = []

    # Estilos auxiliares
    head_white = ParagraphStyle(
        "ProcHeadW", parent=styles["title"], fontSize=10,
        textColor=colors.white, alignment=TA_CENTER, leading=13,
    )
    head_blue = ParagraphStyle(
        "ProcHeadB", parent=styles["subtitle"], fontSize=9,
        textColor=_PDF_AZUL, alignment=TA_CENTER, leading=12,
    )
    cell_l = ParagraphStyle(
        "ProcCellL", parent=styles["small_left"], fontSize=8.5,
        textColor=_PDF_TEXTO, alignment=TA_LEFT, leading=11,
    )

    h = 0.52 * cm

    def _row1(para, bg=None):
        """Linha simples de largura total."""
        ts = [
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("BOX", (0, 0), (-1, -1), 0.5, _PDF_BORDA),
        ]
        if bg:
            ts.append(("BACKGROUND", (0, 0), (-1, -1), bg))
        t = Table([[para]], colWidths=[page_w], rowHeights=[h])
        t.setStyle(TableStyle(ts))
        return t

    def _row_cols(cells, widths, bg=None):
        """Linha multi-coluna."""
        ts = [
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("BOX", (0, 0), (-1, -1), 0.5, _PDF_BORDA),
            ("LINEAFTER", (0, 0), (-2, -1), 0.5, _PDF_BORDA),
        ]
        if bg:
            ts.append(("BACKGROUND", (0, 0), (-1, -1), bg))
        t = Table([cells], colWidths=widths, rowHeights=[h])
        t.setStyle(TableStyle(ts))
        return t

    # 1) INSTITUTO (azul)
    items.append(_row1(
        Paragraph("INSTITUTO DE PREVIDÊNCIA MUNICIPAL DE SÃO PAULO - IPREM  |  "
                  "CNPJ: 47.109.087/0001-01", head_white), _PDF_AZUL))

    # 2) Divisão (azul claro)
    items.append(_row1(
        Paragraph("IPREM/CGB/DRFPB/Divisão de Arrecadação", head_blue),
        _PDF_AZUL_CLARO))

    # 3) Servidora | Registro Funcional | Data de Nascimento  (3 colunas)
    w3 = [page_w * 0.45, page_w * 0.30, page_w * 0.25]
    items.append(_row_cols([
        Paragraph(f"<b>Servidor(a):</b> {dados.get('servidor','')}", cell_l),
        Paragraph(f"<b>Reg. Funcional:</b> {dados.get('registro_funcional','')}", cell_l),
        Paragraph(f"<b>Dt. Nascimento:</b> {dados.get('data_nascimento','')}", cell_l),
    ], w3))

    # 4) RG | CPF  (2 colunas)
    items.append(_row_cols([
        Paragraph(f"<b>RG:</b> {dados.get('rg','')}", cell_l),
        Paragraph(f"<b>CPF:</b> {dados.get('cpf','')}", cell_l),
    ], [page_w * 0.5, page_w * 0.5]))

    # 5) FUNFIN (azul claro)
    items.append(_row1(
        Paragraph("Fundo Financeiro (FUNFIN) - CNPJ: 46.252.639/0001-65", head_blue),
        _PDF_AZUL_CLARO))

    # 6) Órgão de Origem | Órgão Cessionário  (2 colunas)
    items.append(_row_cols([
        Paragraph(f"<b>Órgão de Origem:</b> {dados.get('orgao_origem','')}", cell_l),
        Paragraph(f"<b>Órgão Cessionário:</b> {dados.get('orgao_cessionario','')}", cell_l),
    ], [page_w * 0.5, page_w * 0.5]))

    # 7) Período de Licença | Processo SEI  (2 colunas)
    items.append(_row_cols([
        Paragraph(f"<b>Período de Licença:</b> {dados.get('periodo_afastamento','')}", cell_l),
        Paragraph(f"<b>Processo SEI nº:</b> {dados.get('processo_sei','')}", cell_l),
    ], [page_w * 0.5, page_w * 0.5]))

    items.append(Spacer(1, 0.3 * cm))
    return items


def _pdf_footer(canvas_obj, doc):
    """Callback de rodapé com data e número de página."""
    canvas_obj.saveState()
    canvas_obj.setFont("Helvetica-Oblique", 7)
    canvas_obj.setFillColor(colors.HexColor("#888888"))
    page_w, page_h = doc.pagesize
    # linha fina superior
    canvas_obj.setStrokeColor(colors.HexColor("#cccccc"))
    canvas_obj.setLineWidth(0.3)
    canvas_obj.line(doc.leftMargin, 1.0 * cm,
                   page_w - doc.rightMargin, 1.0 * cm)
    # texto
    canvas_obj.drawString(
        doc.leftMargin, 0.6 * cm,
        f"Calculadora do Cidadão v{APP_VERSION}  ·  Reprodução não-oficial  ·  "
        f"Dados: api.bcb.gov.br/dados/serie",
    )
    canvas_obj.drawRightString(
        page_w - doc.rightMargin, 0.6 * cm,
        f"Página {doc.page}",
    )
    canvas_obj.restoreState()


def exportar_pdf_lote(filepath, resultados, dados_processo=None):
    if not HAS_PDF:
        raise RuntimeError("reportlab não está instalado. Use: pip install reportlab")

    page_size = portrait(A4)
    doc = SimpleDocTemplate(
        filepath, pagesize=page_size,
        leftMargin=1.2 * cm, rightMargin=1.2 * cm,
        topMargin=1.2 * cm, bottomMargin=1.5 * cm,
        title="Lote de Correções - Calculadora do Cidadão",
        author="Calculadora do Cidadão (não-oficial)",
    )
    page_w = page_size[0] - 2.4 * cm

    styles = _pdf_styles()

    story = []
    story.extend(_pdf_header_block(
        num_cols_visual_width=9,
        title="Correção em Lote de Valores",
        subtitle="Banco Central do Brasil — Reprodução não-oficial",
        info=f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}  ·  "
             f"{len(resultados)} cálculo(s)",
        page_w=page_w,
    ))
    # Cabeçalho institucional do processo (se preenchido)
    story.extend(_pdf_processo_block(dados_processo, page_w))

    # Tabela
    headers = ["Descrição", "Índice", "Período", "Qtd",
               "Fator", "Var. %", "Valor Inf.", "Valor Corrigido", "Status"]
    data = [headers]

    total_corrigido = Decimal("0")
    for r in resultados:
        if r["ok"]:
            if r.get("valor_corrigido"):
                total_corrigido += r["valor_corrigido"]
            row = [
                Paragraph(r.get("descricao", "")[:40], styles["small_left"]),
                Paragraph(r.get("indice_key", ""), styles["small_center"]),
                Paragraph(r.get("periodo", ""), styles["small_center"]),
                str(r.get("meses", "")),
                fmt_fator(r.get("fator")) if r.get("fator") else "",
                fmt_percent(r.get("variacao")) if r.get("variacao") else "",
                "R$ " + fmt_brl(r.get("valor_informado")) if r.get("valor_informado") else "—",
                "R$ " + fmt_brl(r.get("valor_corrigido")) if r.get("valor_corrigido") else "—",
                Paragraph("OK", styles["status_ok"]),
            ]
        else:
            row = [
                Paragraph(r.get("descricao", "")[:40], styles["small_left"]),
                Paragraph(r.get("indice_key", ""), styles["small_center"]),
                "", "", "", "", "", "",
                Paragraph("ERRO", styles["status_err"]),
            ]
        data.append(row)

    # Linha de total
    if total_corrigido > 0:
        data.append([
            "TOTAL", "", "", "", "", "", "Total corrigido:",
            "R$ " + fmt_brl(total_corrigido), "",
        ])

    col_widths = [4.2 * cm, 1.5 * cm, 2.5 * cm, 0.9 * cm,
                  1.8 * cm, 1.5 * cm, 2.2 * cm, 2.8 * cm, 1.4 * cm]

    table = Table(data, colWidths=col_widths, repeatRows=1)

    n_data = len(resultados)
    has_total = total_corrigido > 0
    last_data_row = n_data  # 1-indexed seria n_data+1; mas o reportlab usa 0-indexed
    total_row_idx = n_data + 1 if has_total else None

    style_cmds = [
        # Cabeçalho
        ("BACKGROUND", (0, 0), (-1, 0), _PDF_AZUL),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
        ("TOPPADDING", (0, 0), (-1, 0), 8),
        ("LINEBELOW", (0, 0), (-1, 0), 1.5, colors.HexColor("#001F3F")),
        # Body
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 7.5),
        ("ALIGN", (3, 1), (7, -1), "RIGHT"),
        ("ALIGN", (1, 1), (2, -1), "CENTER"),
        ("ALIGN", (8, 1), (8, -1), "CENTER"),
        ("VALIGN", (0, 1), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 1), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 4),
        # Grid
        ("LINEBELOW", (0, 1), (-1, last_data_row), 0.25, _PDF_BORDA),
        ("LINEAFTER", (0, 0), (-2, last_data_row), 0.25, _PDF_BORDA),
        ("BOX", (0, 0), (-1, last_data_row), 0.6, _PDF_AZUL_MEDIO),
        # Valor corrigido em verde
        ("TEXTCOLOR", (7, 1), (7, last_data_row), _PDF_VERDE),
        ("FONTNAME", (7, 1), (7, last_data_row), "Helvetica-Bold"),
    ]

    # Zebra
    for i in range(1, n_data + 1):
        if i % 2 == 0:
            style_cmds.append(("BACKGROUND", (0, i), (-1, i), _PDF_CINZA))

    # Linha de totais
    if total_row_idx is not None:
        style_cmds.extend([
            ("BACKGROUND", (0, total_row_idx), (-1, total_row_idx), _PDF_AZUL_CLARO),
            ("FONTNAME", (0, total_row_idx), (-1, total_row_idx), "Helvetica-Bold"),
            ("FONTSIZE", (0, total_row_idx), (-1, total_row_idx), 9),
            ("TEXTCOLOR", (0, total_row_idx), (-1, total_row_idx), _PDF_AZUL),
            ("LINEABOVE", (0, total_row_idx), (-1, total_row_idx), 1.2, _PDF_AZUL),
            ("LINEBELOW", (0, total_row_idx), (-1, total_row_idx), 1.2, _PDF_AZUL),
            ("BACKGROUND", (7, total_row_idx), (7, total_row_idx), _PDF_AZUL),
            ("TEXTCOLOR", (7, total_row_idx), (7, total_row_idx), colors.white),
            ("FONTSIZE", (7, total_row_idx), (7, total_row_idx), 10),
            ("ALIGN", (7, total_row_idx), (7, total_row_idx), "RIGHT"),
        ])

    table.setStyle(TableStyle(style_cmds))
    story.append(table)

    doc.build(story, onFirstPage=_pdf_footer, onLaterPages=_pdf_footer)


def exportar_pdf_demo(filepath, resultado, dados_processo=None):
    if not HAS_PDF:
        raise RuntimeError("reportlab não está instalado. Use: pip install reportlab")

    config = resultado["config"]
    linhas = resultado["linhas"]
    totais = resultado["totais"]
    eh_selic = config["indice_key"] == "SELIC"
    _lsa = config.get("label_seg_abrev", "Seg.")
    _lpa = config.get("label_pat_abrev", "Pat.")
    _lsf = config.get("label_seg_full", "Segurado")
    _lpf = config.get("label_pat_full", "Patronal")
    _rtit = config.get("titulo_relatorio")

    page_size = landscape(A4)
    doc = SimpleDocTemplate(
        filepath, pagesize=page_size,
        leftMargin=0.8 * cm, rightMargin=0.8 * cm,
        topMargin=1.0 * cm, bottomMargin=1.4 * cm,
        title=(_rtit or "Demonstrativo Previdenciário"),
        author="Calculadora do Cidadão (não-oficial)",
    )
    page_w = page_size[0] - 1.6 * cm

    styles = _pdf_styles()

    aliquotas_pct = (f"{_lsf} {float(config['aliquota_seg'])*100:.0f}% · "
                    f"{_lpf} {float(config['aliquota_pat'])*100:.0f}%")
    info = (f"Atualização: {config['data_atualizacao'].strftime('%d/%m/%Y')} · "
            f"Alíquotas: {aliquotas_pct} · "
            f"Vencimento: {config.get('venc_descricao') or ('dia ' + str(config.get('dia_vencimento', 5)) + ' do mês seguinte')}"
            + (f" · Limite multa: {float(config['multa_limite_pct'])*100:.0f}%"
               if eh_selic else "")
            + f" · Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}")

    story = []
    story.extend(_pdf_header_block(
        num_cols_visual_width=17,
        title=(_rtit or "Demonstrativo de Contribuições Previdenciárias a Recolher"),
        subtitle=f"Correção monetária por {resultado['indice_nome']}",
        info=info,
        page_w=page_w,
    ))
    # Cabeçalho institucional do processo (se preenchido)
    story.extend(_pdf_processo_block(dados_processo, page_w))

    # Cabeçalhos / colunas
    if eh_selic:
        headers = ["Compet.", "Descrição", "Base (R$)", "Venc.",
                  "Fator Selic",
                  f"Dev. {_lsa}", f"Atu. {_lsa}", f"1% {_lsa}", f"Multa {_lsa}", f"Total {_lsa}",
                  f"Dev. {_lpa}", f"Atu. {_lpa}", f"1% {_lpa}", f"Multa {_lpa}", f"Total {_lpa}",
                  "TOTAL (R$)", "Situação"]
        col_total_seg = 9
        col_total_pat = 14
        col_total_geral = 15
        col_situacao = 16
    else:
        headers = ["Compet.", "Descrição", "Base (R$)", "Venc.",
                  "Fator Índice", "Meses",
                  f"Dev. {_lsa}", f"Atu. {_lsa}", f"Juros {_lsa}", f"Total {_lsa}",
                  f"Dev. {_lpa}", f"Atu. {_lpa}", f"Juros {_lpa}", f"Total {_lpa}",
                  "TOTAL (R$)", "Situação"]
        col_total_seg = 9
        col_total_pat = 13
        col_total_geral = 14
        col_situacao = 15

    n_cols = len(headers)
    data = [headers]

    for l in linhas:
        situacao_style = (styles["status_err"] if "ATRASO" in l["situacao"].upper()
                         else styles["status_ok"])

        if eh_selic:
            row = [
                Paragraph(l["competencia"], styles["small_center"]),
                Paragraph(l["descricao"][:20], styles["small_left"]),
                fmt_brl(l["base"]),
                l["vencimento"].strftime("%d/%m/%y"),
                fmt_fator(l["fator"]),
                fmt_brl(l["valor_devido_seg"]),
                fmt_brl(l["valor_atual_seg"]),
                fmt_brl(l["juros_seg"]),
                fmt_brl(l["multa_seg"]),
                fmt_brl(l["total_seg"]),
                fmt_brl(l["valor_devido_pat"]),
                fmt_brl(l["valor_atual_pat"]),
                fmt_brl(l["juros_pat"]),
                fmt_brl(l["multa_pat"]),
                fmt_brl(l["total_pat"]),
                fmt_brl(l["total_geral"]),
                Paragraph(l["situacao"], situacao_style),
            ]
        else:
            row = [
                Paragraph(l["competencia"], styles["small_center"]),
                Paragraph(l["descricao"][:20], styles["small_left"]),
                fmt_brl(l["base"]),
                l["vencimento"].strftime("%d/%m/%y"),
                fmt_fator(l["fator"]),
                f"{float(l['meses_atraso']):.1f}".replace(".", ","),
                fmt_brl(l["valor_devido_seg"]),
                fmt_brl(l["valor_atual_seg"]),
                fmt_brl(l["juros_seg"]),
                fmt_brl(l["total_seg"]),
                fmt_brl(l["valor_devido_pat"]),
                fmt_brl(l["valor_atual_pat"]),
                fmt_brl(l["juros_pat"]),
                fmt_brl(l["total_pat"]),
                fmt_brl(l["total_geral"]),
                Paragraph(l["situacao"], situacao_style),
            ]
        data.append(row)

    # Linha de totais
    if eh_selic:
        tot_row = [
            "TOTAIS", "", fmt_brl(totais["base_total"]), "", "",
            fmt_brl(totais["valor_devido_seg"]),
            fmt_brl(totais["valor_atual_seg"]),
            fmt_brl(totais["juros_seg"]),
            fmt_brl(totais["multa_seg"]),
            fmt_brl(totais["total_seg"]),
            fmt_brl(totais["valor_devido_pat"]),
            fmt_brl(totais["valor_atual_pat"]),
            fmt_brl(totais["juros_pat"]),
            fmt_brl(totais["multa_pat"]),
            fmt_brl(totais["total_pat"]),
            fmt_brl(totais["total_geral"]),
            "",
        ]
    else:
        tot_row = [
            "TOTAIS", "", fmt_brl(totais["base_total"]), "", "", "",
            fmt_brl(totais["valor_devido_seg"]),
            fmt_brl(totais["valor_atual_seg"]),
            fmt_brl(totais["juros_seg"]),
            fmt_brl(totais["total_seg"]),
            fmt_brl(totais["valor_devido_pat"]),
            fmt_brl(totais["valor_atual_pat"]),
            fmt_brl(totais["juros_pat"]),
            fmt_brl(totais["total_pat"]),
            fmt_brl(totais["total_geral"]),
            "",
        ]
    data.append(tot_row)

    # Larguras (A4 paisagem ~ 27.7cm úteis)
    if eh_selic:
        # 17 colunas
        col_widths = [1.7 * cm, 2.2 * cm, 1.7 * cm, 1.2 * cm, 1.4 * cm,
                     1.5 * cm, 1.5 * cm, 1.0 * cm, 1.4 * cm, 1.7 * cm,
                     1.5 * cm, 1.5 * cm, 1.0 * cm, 1.4 * cm, 1.7 * cm,
                     2.0 * cm, 1.4 * cm]
    else:
        # 16 colunas
        col_widths = [1.7 * cm, 2.4 * cm, 1.8 * cm, 1.3 * cm, 1.5 * cm, 1.1 * cm,
                     1.6 * cm, 1.6 * cm, 1.5 * cm, 1.8 * cm,
                     1.6 * cm, 1.6 * cm, 1.5 * cm, 1.8 * cm,
                     2.0 * cm, 1.4 * cm]

    table = Table(data, colWidths=col_widths, repeatRows=1)

    n_data = len(linhas)
    total_row_idx = n_data + 1

    style_cmds = [
        # Cabeçalho
        ("BACKGROUND", (0, 0), (-1, 0), _PDF_AZUL),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 7.5),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
        ("TOPPADDING", (0, 0), (-1, 0), 6),
        ("LINEBELOW", (0, 0), (-1, 0), 1.5, colors.HexColor("#001F3F")),
        # Body
        ("FONTNAME", (0, 1), (-1, n_data), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, n_data), 6.5),
        ("ALIGN", (2, 1), (col_total_geral, n_data), "RIGHT"),
        ("ALIGN", (3, 1), (3, n_data), "CENTER"),
        ("ALIGN", (4, 1), (4, n_data), "RIGHT"),
        ("VALIGN", (0, 1), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 1), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 3),
        # Grid
        ("LINEBELOW", (0, 1), (-1, n_data), 0.25, _PDF_BORDA),
        ("LINEAFTER", (0, 0), (-2, n_data), 0.25, _PDF_BORDA),
        ("BOX", (0, 0), (-1, n_data), 0.6, _PDF_AZUL_MEDIO),
        # Totais Seg/Pat coloridos em verde, bold
        ("TEXTCOLOR", (col_total_seg, 1), (col_total_seg, n_data), _PDF_VERDE),
        ("FONTNAME", (col_total_seg, 1), (col_total_seg, n_data), "Helvetica-Bold"),
        ("TEXTCOLOR", (col_total_pat, 1), (col_total_pat, n_data), _PDF_VERDE),
        ("FONTNAME", (col_total_pat, 1), (col_total_pat, n_data), "Helvetica-Bold"),
        # Total Geral com fundo azul claro
        ("BACKGROUND", (col_total_geral, 1), (col_total_geral, n_data), _PDF_AZUL_CLARO),
        ("TEXTCOLOR", (col_total_geral, 1), (col_total_geral, n_data), _PDF_AZUL),
        ("FONTNAME", (col_total_geral, 1), (col_total_geral, n_data), "Helvetica-Bold"),
    ]

    # Zebra
    for i in range(1, n_data + 1):
        if i % 2 == 0:
            style_cmds.append(("BACKGROUND", (0, i), (col_total_geral, i), _PDF_CINZA))

    # Linha de totais
    style_cmds.extend([
        ("BACKGROUND", (0, total_row_idx), (-1, total_row_idx), _PDF_AZUL_CLARO),
        ("FONTNAME", (0, total_row_idx), (-1, total_row_idx), "Helvetica-Bold"),
        ("FONTSIZE", (0, total_row_idx), (-1, total_row_idx), 7.5),
        ("TEXTCOLOR", (0, total_row_idx), (-1, total_row_idx), _PDF_AZUL),
        ("LINEABOVE", (0, total_row_idx), (-1, total_row_idx), 1.5, _PDF_AZUL),
        ("LINEBELOW", (0, total_row_idx), (-1, total_row_idx), 1.5, _PDF_AZUL),
        ("ALIGN", (2, total_row_idx), (col_total_geral, total_row_idx), "RIGHT"),
        # Total Geral em destaque máximo
        ("BACKGROUND", (col_total_geral, total_row_idx),
         (col_total_geral, total_row_idx), _PDF_AZUL),
        ("TEXTCOLOR", (col_total_geral, total_row_idx),
         (col_total_geral, total_row_idx), colors.white),
        ("FONTSIZE", (col_total_geral, total_row_idx),
         (col_total_geral, total_row_idx), 9),
        ("BOTTOMPADDING", (0, total_row_idx), (-1, total_row_idx), 6),
        ("TOPPADDING", (0, total_row_idx), (-1, total_row_idx), 6),
    ])

    table.setStyle(TableStyle(style_cmds))
    story.append(table)

    # Resumo final
    story.append(Spacer(1, 0.5 * cm))
    resumo_data = [[
        Paragraph(
            f"<b>Total {_lsf}:</b> R$ {fmt_brl(totais['total_seg'])}",
            styles["small_center"]),
        Paragraph(
            f"<b>Total {_lpf}:</b> R$ {fmt_brl(totais['total_pat'])}",
            styles["small_center"]),
        Paragraph(
            f"<b>TOTAL GERAL: R$ {fmt_brl(totais['total_geral'])}</b>",
            ParagraphStyle("BigTotal", fontName="Helvetica-Bold", fontSize=12,
                          textColor=colors.white, alignment=TA_CENTER)),
    ]]
    resumo = Table(resumo_data, colWidths=[page_w / 3] * 3, rowHeights=[1 * cm])
    resumo.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), _PDF_VERDE_CLARO),
        ("BACKGROUND", (1, 0), (1, 0), _PDF_VERDE_CLARO),
        ("BACKGROUND", (2, 0), (2, 0), _PDF_AZUL),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.6, _PDF_AZUL_MEDIO),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, _PDF_AZUL_MEDIO),
    ]))
    story.append(resumo)

    # Resumo de honorários (se aplicável)
    if (totais.get("aplicar_honorarios")
            and totais.get("honorarios", Decimal("0")) > 0):
        story.append(Spacer(1, 0.4 * cm))
        pct = float(totais["honorarios_pct"]) * 100
        pct_str = f"{pct:.1f}".replace(".", ",")

        # cor "honorários" (amarelo suave)
        _PDF_HONOR_BG = colors.HexColor("#FFF6D5")
        _PDF_HONOR_BORDER = colors.HexColor("#C4A93B")
        _PDF_HONOR_FG = colors.HexColor("#9C7700")

        honor_data = [[
            Paragraph(
                f"<b>Honorários ({pct_str}% sobre o total geral):</b> "
                f"R$ {fmt_brl(totais['honorarios'])}",
                ParagraphStyle("HonorLine", fontName="Helvetica-Bold",
                              fontSize=10, textColor=_PDF_HONOR_FG,
                              alignment=TA_CENTER)),
            Paragraph(
                f"<b>TOTAL + HONORÁRIOS: R$ {fmt_brl(totais['total_com_honorarios'])}</b>",
                ParagraphStyle("BigTotalH", fontName="Helvetica-Bold",
                              fontSize=13, textColor=colors.white,
                              alignment=TA_CENTER)),
        ]]
        honor_tbl = Table(honor_data,
                         colWidths=[page_w * 2 / 3, page_w / 3],
                         rowHeights=[1.1 * cm])
        honor_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, 0), _PDF_HONOR_BG),
            ("BACKGROUND", (1, 0), (1, 0), _PDF_AZUL),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("BOX", (0, 0), (-1, -1), 0.6, _PDF_HONOR_BORDER),
            ("INNERGRID", (0, 0), (-1, -1), 0.4, _PDF_HONOR_BORDER),
        ]))
        story.append(honor_tbl)

    doc.build(story, onFirstPage=_pdf_footer, onLaterPages=_pdf_footer)


# ============ Export Cobrança Amigável (CSV / XLSX / PDF) ============ #

def _cob_linhas_demonstrativo(res):
    """Monta a lista de (rótulo, valor_str, is_total, is_credito) com as
    linhas do demonstrativo da Cobrança Amigável, na ordem de exibição.
    Reaproveitado por CSV, XLSX e PDF para manter consistência."""
    linhas = []
    linhas.append(("Período",
                   f"{res['data_origem'].strftime('%d/%m/%Y')} a "
                   f"{res['data_atualizacao'].strftime('%d/%m/%Y')}", False, False))
    linhas.append(("Índice de correção", res["indice_nome"], False, False))
    linhas.append(("Fator de correção", fmt_fator(res["fator"]), False, False))
    linhas.append(("Valor original", "R$ " + fmt_brl(res["valor_origem"]), False, False))
    linhas.append(("Valor atualizado", "R$ " + fmt_brl(res["valor_atualizado"]), True, False))
    if res.get("aplicar_multa"):
        sobre = "valor atualizado" if res.get("multa_sobre") == "atualizado" else "valor original"
        pct = f"{float(res['multa_pct'])*100:.1f}".replace(".", ",")
        linhas.append((f"Multa ({pct}% sobre {sobre})",
                      "R$ " + fmt_brl(res["multa"]), False, False))
    if res.get("aplicar_juros"):
        pct = f"{float(res['juros_mensais_pct'])*100:.1f}".replace(".", ",")
        meses = f"{float(res['meses_atraso_juros']):.2f}".replace(".", ",")
        linhas.append((f"Juros de mora ({pct}% a.m. x {meses} meses)",
                      "R$ " + fmt_brl(res["juros"]), False, False))
    linhas.append(("Subtotal", "R$ " + fmt_brl(res["subtotal"]), True, False))
    if res.get("aplicar_honorarios"):
        pct = f"{float(res['honorarios_pct'])*100:.1f}".replace(".", ",")
        linhas.append((f"Honorários ({pct}% sobre subtotal)",
                      "R$ " + fmt_brl(res["honorarios"]), False, False))
    if res.get("parcelas_pagas"):
        linhas.append((f"(-) Parcelas pagas ({len(res['parcelas_pagas'])})",
                      "R$ " + fmt_brl(res["total_parcelas_corrigido"]), False, True))
        for i, p in enumerate(res["parcelas_pagas"], start=1):
            linhas.append((f"     #{i} {p['data'].strftime('%d/%m/%Y')} "
                          f"(orig. R$ {fmt_brl(p['valor'])}, fator {fmt_fator(p['fator'])})",
                          "R$ " + fmt_brl(p["valor_corrigido"]), False, True))
    if res.get("credito_13"):
        c13 = res["credito_13"]
        op = c13.get("operacao", "subtrair")
        sinal_txt = "(+)" if op == "somar" else "(−)"
        linhas.append((f"{sinal_txt} 13º salário ({c13.get('indice', res.get('indice_nome',''))}, fator {fmt_fator(c13['fator'])})",
                      "R$ " + fmt_brl(c13["valor_corrigido"]), False, op == "subtrair"))
        c13_juros = c13.get("juros", Decimal("0.00"))
        if c13_juros and c13_juros > 0:
            pct = f"{float(res['juros_mensais_pct'])*100:.1f}".replace(".", ",")
            meses = f"{float(c13.get('meses_juros', 0)):.2f}".replace(".", ",")
            linhas.append((f"(+) Juros do 13º ({pct}% a.m. x {meses} meses)",
                          "R$ " + fmt_brl(c13_juros), False, False))
    linhas.append(("TOTAL FINAL", "R$ " + fmt_brl(res["total"]), True, False))
    return linhas


def exportar_csv_cobranca(filepath, res):
    """Exporta o resultado da Cobrança Amigável para CSV."""
    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Cobrança Amigável - Demonstrativo de Atualização"])
        w.writerow([f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}"])
        w.writerow([])
        w.writerow(["Descrição", "Valor"])
        for rotulo, valor, _is_total, _is_cred in _cob_linhas_demonstrativo(res):
            w.writerow([rotulo, valor])


def exportar_xlsx_cobranca(filepath, res):
    """Exporta o resultado da Cobrança Amigável para XLSX estilizado."""
    if not HAS_XLSX:
        raise RuntimeError("openpyxl não está instalado. Use: pip install openpyxl")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cobrança Amigável"

    azul = PatternFill("solid", fgColor="003366")
    azul_claro = PatternFill("solid", fgColor="DDE7F0")
    verde_claro = PatternFill("solid", fgColor="E8F4ED")
    verm_claro = PatternFill("solid", fgColor="FCEAE7")
    f_branco_bold = Font(name="Calibri", bold=True, color="FFFFFF", size=12)
    f_bold = Font(name="Calibri", bold=True, size=10)
    f_normal = Font(name="Calibri", size=10)
    thin = Side(style="thin", color="B8C2CC")
    borda = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:B1")
    c = ws["A1"]
    c.value = "Cobrança Amigável - Demonstrativo de Atualização"
    c.fill = azul
    c.font = f_branco_bold
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells("A2:B2")
    ws["A2"].value = f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws["A2"].font = Font(name="Calibri", italic=True, size=8, color="666666")
    ws["A2"].alignment = Alignment(horizontal="center")

    r = 4
    ws.cell(r, 1, "Descrição").font = f_bold
    ws.cell(r, 2, "Valor").font = f_bold
    ws.cell(r, 1).fill = azul_claro
    ws.cell(r, 2).fill = azul_claro
    ws.cell(r, 1).border = borda
    ws.cell(r, 2).border = borda
    r += 1

    for rotulo, valor, is_total, is_cred in _cob_linhas_demonstrativo(res):
        cr = ws.cell(r, 1, rotulo)
        cv = ws.cell(r, 2, valor)
        cr.border = borda
        cv.border = borda
        cv.alignment = Alignment(horizontal="right")
        if is_total:
            cr.font = f_bold
            cv.font = f_bold
            cr.fill = verde_claro
            cv.fill = verde_claro
        elif is_cred:
            cr.font = f_normal
            cv.font = f_normal
            cr.fill = verm_claro
            cv.fill = verm_claro
        else:
            cr.font = f_normal
            cv.font = f_normal
        r += 1

    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["B"].width = 22

    # Segunda aba: Detalhamento mês a mês (só quando há competências)
    competencias = res.get("competencias") or []
    if competencias:
        ws2 = wb.create_sheet("Detalhamento Mês a Mês")
        aplica_juros = res.get("aplicar_juros", False)

        headers_det = ["Competência", "Descrição", "Valor Original (R$)",
                       "Fator", "Valor Corrigido (R$)"]
        if aplica_juros:
            headers_det += ["Meses Juros", "Juros (R$)"]

        # Cabeçalho
        for ci, h in enumerate(headers_det, start=1):
            c = ws2.cell(1, ci, h)
            c.fill = azul
            c.font = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = borda
        ws2.row_dimensions[1].height = 18

        # Dados
        for ri, det in enumerate(competencias, start=2):
            bg_fill = PatternFill("solid", fgColor="F0F4F8") if ri % 2 == 0                       else PatternFill("solid", fgColor="FFFFFF")
            vals = [
                det["data"].strftime("%m/%Y"),
                det.get("descricao", "") or "",
                float(det["valor"]),
                float(det["fator"]),
                float(det["valor_corrigido"]),
            ]
            if aplica_juros:
                vals += [
                    float(det.get("meses_juros", 0)),
                    float(det.get("juros", 0)),
                ]
            for ci, val in enumerate(vals, start=1):
                c = ws2.cell(ri, ci, val)
                c.border = borda
                c.fill = bg_fill
                c.font = f_normal
                if ci == 1:  # Competência
                    c.alignment = Alignment(horizontal="center")
                elif ci >= 3:  # Valores numéricos
                    if ci == 4:  # Fator
                        c.number_format = "0.000000"
                    else:
                        c.number_format = '#,##0.00'
                    c.alignment = Alignment(horizontal="right")

        # Linha de totais
        r_tot = len(competencias) + 2
        total_corr = sum(float(d["valor_corrigido"]) for d in competencias)
        total_orig = sum(float(d["valor"]) for d in competencias)
        tot_vals = ["TOTAL", "", total_orig, "", total_corr]
        if aplica_juros:
            tot_juros = sum(float(d.get("juros", 0)) for d in competencias)
            tot_vals += ["", tot_juros]
        for ci, val in enumerate(tot_vals, start=1):
            c = ws2.cell(r_tot, ci, val)
            c.border = borda
            c.font = Font(name="Calibri", bold=True, size=10)
            c.fill = verde_claro
            if ci >= 3 and val != "":
                c.number_format = '#,##0.00'
                c.alignment = Alignment(horizontal="right")

        # Larguras
        col_widths = [14, 28, 20, 14, 20, 14, 16]
        for ci, w in enumerate(col_widths[:len(headers_det)], start=1):
            ws2.column_dimensions[
                openpyxl.utils.get_column_letter(ci)].width = w

    wb.save(filepath)


def exportar_pdf_cobranca(filepath, res):
    """Exporta o resultado da Cobrança Amigável para PDF institucional."""
    if not HAS_PDF:
        raise RuntimeError("reportlab não está instalado. Use: pip install reportlab")

    styles = _pdf_styles()
    doc = SimpleDocTemplate(
        filepath, pagesize=A4,
        leftMargin=1.6 * cm, rightMargin=1.6 * cm,
        topMargin=1.4 * cm, bottomMargin=1.6 * cm,
    )
    page_w = doc.width
    story = []
    story += _pdf_header_block(
        2, "Cobrança Amigável",
        "Demonstrativo de Atualização de Débito",
        f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}  ·  "
        f"Índice: {res['indice_nome']}",
        page_w)

    data = [[Paragraph("<b>Descrição</b>", styles["small_left"]),
            Paragraph("<b>Valor</b>", styles["small_right"])]]
    estilo_linhas = []
    for idx, (rotulo, valor, is_total, is_cred) in enumerate(
            _cob_linhas_demonstrativo(res), start=1):
        data.append([Paragraph(rotulo, styles["small_left"]),
                    Paragraph(valor, styles["small_right"])])
        if is_total:
            estilo_linhas.append(("BACKGROUND", (0, idx), (-1, idx), _PDF_VERDE_CLARO))
            estilo_linhas.append(("FONTNAME", (0, idx), (-1, idx), "Helvetica-Bold"))
        elif is_cred:
            estilo_linhas.append(("TEXTCOLOR", (1, idx), (1, idx), _PDF_VERMELHO))

    tbl = Table(data, colWidths=[page_w * 0.68, page_w * 0.32])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), _PDF_AZUL),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("LINEBELOW", (0, 1), (-1, -1), 0.25, _PDF_BORDA),
        ("LINEAFTER", (0, 0), (-2, -1), 0.25, _PDF_BORDA),
        ("BOX", (0, 0), (-1, -1), 0.6, _PDF_AZUL_MEDIO),
    ] + estilo_linhas))
    story.append(tbl)

    if res["total"] < 0:
        story.append(Spacer(1, 0.3 * cm))
        story.append(Paragraph(
            "Atenção: saldo credor — parcelas pagas e abatimentos superam o "
            "débito atualizado. Verifique os dados.", styles["small_left"]))

    doc.build(story, onFirstPage=_pdf_footer, onLaterPages=_pdf_footer)


# ============ Export Atraso de Parcela (CSV / XLSX / PDF) ============ #

def _atr_linhas_demonstrativo(res):
    """Linhas (rótulo, valor, is_total) do resultado de Atraso de Parcela."""
    pct_multa = f"{float(res['multa_pct'])*100:.0f}"
    pct_juros = f"{float(res['juros_mensais_pct'])*100:.1f}".replace(".", ",")
    meses = f"{float(res['meses_atraso']):.2f}".replace(".", ",")
    return [
        ("Vencimento", res["data_vencimento"].strftime("%d/%m/%Y"), False),
        ("Pagamento", res["data_pagamento"].strftime("%d/%m/%Y"), False),
        ("Índice de correção", res["indice_nome"], False),
        ("Dias de atraso", str(res["dias_atraso"]), False),
        ("Meses de atraso (~30d)", meses, False),
        ("Fator de correção", fmt_fator(res["fator"]), False),
        ("Valor da parcela", "R$ " + fmt_brl(res["valor_parcela"]), False),
        ("Valor atualizado", "R$ " + fmt_brl(res["valor_atualizado"]), True),
        (f"Multa ({pct_multa}%)", "R$ " + fmt_brl(res["multa"]), False),
        (f"Juros ({pct_juros}% a.m. x {meses} meses)",
         "R$ " + fmt_brl(res["juros"]), False),
        ("TOTAL A PAGAR", "R$ " + fmt_brl(res["total"]), True),
    ]


def exportar_csv_atraso(filepath, res):
    """Exporta o resultado de Atraso de Parcela para CSV."""
    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Atraso de Parcela - Demonstrativo de Atualização"])
        w.writerow([f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}"])
        w.writerow([])
        w.writerow(["Descrição", "Valor"])
        for rotulo, valor, _is_total in _atr_linhas_demonstrativo(res):
            w.writerow([rotulo, valor])


def exportar_xlsx_atraso(filepath, res):
    """Exporta o resultado de Atraso de Parcela para XLSX estilizado."""
    if not HAS_XLSX:
        raise RuntimeError("openpyxl não está instalado. Use: pip install openpyxl")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Atraso de Parcela"

    azul = PatternFill("solid", fgColor="003366")
    azul_claro = PatternFill("solid", fgColor="DDE7F0")
    verde_claro = PatternFill("solid", fgColor="E8F4ED")
    f_branco_bold = Font(name="Calibri", bold=True, color="FFFFFF", size=12)
    f_bold = Font(name="Calibri", bold=True, size=10)
    f_normal = Font(name="Calibri", size=10)
    thin = Side(style="thin", color="B8C2CC")
    borda = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:B1")
    c = ws["A1"]
    c.value = "Atraso de Parcela - Demonstrativo de Atualização"
    c.fill = azul
    c.font = f_branco_bold
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells("A2:B2")
    ws["A2"].value = f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws["A2"].font = Font(name="Calibri", italic=True, size=8, color="666666")
    ws["A2"].alignment = Alignment(horizontal="center")

    r = 4
    ws.cell(r, 1, "Descrição").font = f_bold
    ws.cell(r, 2, "Valor").font = f_bold
    ws.cell(r, 1).fill = azul_claro
    ws.cell(r, 2).fill = azul_claro
    ws.cell(r, 1).border = borda
    ws.cell(r, 2).border = borda
    r += 1

    for rotulo, valor, is_total in _atr_linhas_demonstrativo(res):
        cr = ws.cell(r, 1, rotulo)
        cv = ws.cell(r, 2, valor)
        cr.border = borda
        cv.border = borda
        cv.alignment = Alignment(horizontal="right")
        if is_total:
            cr.font = f_bold
            cv.font = f_bold
            cr.fill = verde_claro
            cv.fill = verde_claro
        else:
            cr.font = f_normal
            cv.font = f_normal
        r += 1

    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 22
    wb.save(filepath)


def exportar_pdf_atraso(filepath, res):
    """Exporta o resultado de Atraso de Parcela para PDF institucional."""
    if not HAS_PDF:
        raise RuntimeError("reportlab não está instalado. Use: pip install reportlab")

    styles = _pdf_styles()
    doc = SimpleDocTemplate(
        filepath, pagesize=A4,
        leftMargin=1.6 * cm, rightMargin=1.6 * cm,
        topMargin=1.4 * cm, bottomMargin=1.6 * cm,
    )
    page_w = doc.width
    story = []
    story += _pdf_header_block(
        2, "Atraso de Parcela",
        "Demonstrativo de Atualização (Lei 13.275/2002)",
        f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}  ·  "
        f"Índice: {res['indice_nome']}",
        page_w)

    data = [[Paragraph("<b>Descrição</b>", styles["small_left"]),
            Paragraph("<b>Valor</b>", styles["small_right"])]]
    estilo_linhas = []
    for idx, (rotulo, valor, is_total) in enumerate(
            _atr_linhas_demonstrativo(res), start=1):
        data.append([Paragraph(rotulo, styles["small_left"]),
                    Paragraph(valor, styles["small_right"])])
        if is_total:
            estilo_linhas.append(("BACKGROUND", (0, idx), (-1, idx), _PDF_VERDE_CLARO))
            estilo_linhas.append(("FONTNAME", (0, idx), (-1, idx), "Helvetica-Bold"))

    tbl = Table(data, colWidths=[page_w * 0.62, page_w * 0.38])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), _PDF_AZUL),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("LINEBELOW", (0, 1), (-1, -1), 0.25, _PDF_BORDA),
        ("LINEAFTER", (0, 0), (-2, -1), 0.25, _PDF_BORDA),
        ("BOX", (0, 0), (-1, -1), 0.6, _PDF_AZUL_MEDIO),
    ] + estilo_linhas))
    story.append(tbl)

    doc.build(story, onFirstPage=_pdf_footer, onLaterPages=_pdf_footer)


# ===================== UI - Estilos e Helpers ===================== #

_FONTES = {}
_ESCALA_FONTE = 1.0


def F(tam, estilo=""):
    """Fonte da interface. Todas são fontes nomeadas do Tk: ao mudar o tamanho
    escolhido pelo usuário, a tela inteira se ajusta (ver _escalar_fontes)."""
    chave = (tam, estilo)
    if chave not in _FONTES:
        _FONTES[chave] = tkfont.Font(
            family="Segoe UI Semibold" if "semi" in estilo else "Segoe UI",
            size=max(6, int(round(tam * _ESCALA_FONTE))),
            weight="bold" if "bold" in estilo else "normal",
            slant="italic" if "italic" in estilo else "roman",
            underline="underline" in estilo)
    return _FONTES[chave]


def _escalar_fontes(mult):
    global _ESCALA_FONTE
    _ESCALA_FONTE = mult
    for (tam, _estilo), fonte in _FONTES.items():
        fonte.configure(size=max(6, int(round(tam * mult))))


# --- Imagens desenhadas em código (cantos arredondados com suavização).
# Evita depender de arquivos ou bibliotecas extras no .exe.

def _imagem(largura, altura, camadas, esticar=(0, 0)):
    """Cria um PhotoImage a partir de camadas (distância, cor). A função
    distância(x, y) é negativa dentro da forma e positiva fora.
    'esticar' repete a coluna e a linha centrais: o Tk preenche áreas grandes
    lado a lado com o miolo da imagem, e um miolo pequeno deixa a tela lenta."""
    camadas = [(d, tuple(int(c[i:i + 2], 16) for i in (1, 3, 5)))
               for d, c in camadas]
    linhas = []
    for y in range(altura):
        linha = []
        for x in range(largura):
            r = g = b = a = 0.0
            for dist, cor in camadas:
                k = min(1.0, max(0.0, 0.5 - dist(x + 0.5, y + 0.5)))
                if not k:
                    continue
                total = k + a * (1 - k)
                r, g, b = ((c * k + ant * a * (1 - k)) / total
                           for c, ant in zip(cor, (r, g, b)))
                a = total
            linha.append(bytes((round(r), round(g), round(b), round(a * 255))))
        linha[largura // 2:largura // 2] = [linha[largura // 2]] * esticar[0]
        linhas.append(b"\0" + b"".join(linha))
    linhas[altura // 2:altura // 2] = [linhas[altura // 2]] * esticar[1]
    largura, altura = largura + esticar[0], altura + esticar[1]

    def bloco(tipo, dados):
        corpo = tipo + dados
        return (struct.pack(">I", len(dados)) + corpo
                + struct.pack(">I", zlib.crc32(corpo)))
    png = (b"\x89PNG\r\n\x1a\n"
           + bloco(b"IHDR", struct.pack(">IIBBBBB", largura, altura, 8, 6, 0, 0, 0))
           + bloco(b"IDAT", zlib.compress(b"".join(linhas)))
           + bloco(b"IEND", b""))
    return tk.PhotoImage(data=base64.b64encode(png))


def _ret(x0, y0, x1, y1, raio):
    """Distância até um retângulo de cantos arredondados."""
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    mx, my = (x1 - x0) / 2 - raio, (y1 - y0) / 2 - raio

    def dist(x, y):
        dx, dy = abs(x - cx) - mx, abs(y - cy) - my
        return (math.hypot(max(dx, 0), max(dy, 0)) + min(max(dx, dy), 0) - raio)
    return dist


def _traco(pontos, espessura):
    """Distância até uma linha quebrada de certa espessura."""
    def dist(x, y):
        menor = 1e9
        for (ax, ay), (bx, by) in zip(pontos, pontos[1:]):
            vx, vy = bx - ax, by - ay
            t = ((x - ax) * vx + (y - ay) * vy) / (vx * vx + vy * vy)
            t = min(1, max(0, t))
            menor = min(menor, math.hypot(x - ax - t * vx, y - ay - t * vy))
        return menor - espessura / 2
    return dist


def _img_caixa(fundo, borda=None, raio=6, linha=1, lado=24, esticar=(120, 8)):
    """Caixa arredondada para fundo de campo, botão ou cartão."""
    camadas = [(_ret(0, 0, lado, lado, raio), borda or fundo)]
    if borda:
        camadas.append((_ret(linha, linha, lado - linha, lado - linha,
                             raio - linha), fundo))
    return _imagem(lado, lado, camadas, esticar)


class _Campo(ttk.Entry):
    """Campo de texto arredondado; aceita 'fg' como o tk.Entry."""
    def configure(self, cnf=None, **kw):
        if "fg" in kw:
            kw["foreground"] = kw.pop("fg")
        return super().configure(cnf, **kw)
    config = configure


class _Cabecalho(tk.Frame):
    """Cabeçalho de tabela editável, com os títulos alinhados às colunas."""
    def __init__(self, parent, titulos, larguras):
        super().__init__(parent, bg=COLOR_TABLE_HEADER)
        tk.Label(self, text=" ", bg=COLOR_TABLE_HEADER, font=F(9, "bold"),
                 pady=5).pack(side="left")   # dá a altura da linha
        self._titulos = []
        x = 10
        for txt, larg in zip(titulos, larguras):
            titulo = tk.Label(self, text=txt, bg=COLOR_TABLE_HEADER,
                              fg=COLOR_LABEL, font=F(9, "bold"))
            titulo.place(x=x, rely=0.5, anchor="w")
            self._titulos.append(titulo)
            x += larg * 7 + 22

    def alinhar(self, widgets):
        def ajustar(_e=None):
            for titulo, w in zip(self._titulos, widgets):
                if w.winfo_exists() and w.winfo_ismapped():
                    titulo.place(x=max(w.winfo_rootx() - self.winfo_rootx(), 0) + 4)
        for w in widgets:
            w.bind("<Configure>", ajustar, add="+")
            w.bind("<Map>", ajustar, add="+")


def _cartao(parent, titulo="", info=""):
    """Cartão branco arredondado, com título opcional. Com 'info', um ícone ao
    lado do título abre e fecha o texto explicativo."""
    c = ttk.Frame(parent, style="Cartao.TFrame", padding=(14, 10, 14, 12))
    if info:
        topo = tk.Frame(c, bg=COLOR_PANEL)
        topo.pack(fill="x", pady=(0, 6))
        tk.Label(topo, text=titulo, bg=COLOR_PANEL, fg=COLOR_BCB_BLUE,
                 font=F(10, "bold")).pack(side="left")
        texto = tk.Label(c, text=info, bg="#eaf2fb", fg=COLOR_LABEL, font=F(9),
                         justify="left", anchor="w", padx=12, pady=8)
        c.bind("<Configure>", lambda e: texto.config(
            wraplength=max(300, min(e.width - 56, 900))))

        def alternar():
            if texto.winfo_manager():
                texto.pack_forget()
                botao.state(["!selected"])
            else:
                texto.pack(fill="x", pady=(0, 8), after=topo)
                botao.state(["selected"])
        botao = ttk.Button(topo, style="Info.TButton", cursor="hand2",
                           command=alternar)
        botao.pack(side="left", padx=(8, 0))
    elif titulo:
        tk.Label(c, text=titulo, bg=COLOR_PANEL, fg=COLOR_BCB_BLUE,
                 font=F(10, "bold"), anchor="w").pack(fill="x", pady=(0, 6))
    return c


def _botao_remover(parent, comando):
    return ttk.Button(parent, text="✕", style="Remover.TButton", width=2,
                      command=comando, cursor="hand2")


def _entry_make(parent, width=14, placeholder=""):
    """Cria Entry com placeholder em cinza. Usa flag _is_placeholder para
    distinguir 'placeholder visível' de 'valor real igual ao placeholder'."""
    e = _Campo(parent, width=width, font=F(10), foreground=COLOR_TEXT)
    e._is_placeholder = False  # type: ignore
    if placeholder:
        e.insert(0, placeholder)
        e.configure(fg=COLOR_PLACEHOLDER)
        e._placeholder = placeholder  # type: ignore
        e._is_placeholder = True  # type: ignore

        def on_focus_in(_):
            if getattr(e, "_is_placeholder", False):
                e.delete(0, "end")
                e.configure(fg=COLOR_TEXT)
                e._is_placeholder = False

        def on_focus_out(_):
            if not e.get():
                e.insert(0, placeholder)
                e.configure(fg=COLOR_PLACEHOLDER)
                e._is_placeholder = True

        # Qualquer digitação invalida o estado placeholder
        def on_key_press(_):
            if getattr(e, "_is_placeholder", False):
                e._is_placeholder = False
                e.configure(fg=COLOR_TEXT)

        e.bind("<FocusIn>", on_focus_in)
        e.bind("<FocusOut>", on_focus_out)
        e.bind("<KeyPress>", on_key_press, add="+")
    return e


def _entry_value(entry):
    """Retorna o valor real do Entry; '' se for só placeholder."""
    if getattr(entry, "_is_placeholder", False):
        return ""
    return entry.get()


def _entry_set(entry, value):
    """Define valor no Entry, removendo placeholder se necessário."""
    ph = getattr(entry, "_placeholder", None)
    entry.delete(0, "end")
    if value:
        entry.insert(0, str(value))
        entry.configure(fg=COLOR_TEXT)
        entry._is_placeholder = False
    elif ph:
        entry.insert(0, ph)
        entry.configure(fg=COLOR_PLACEHOLDER)
        entry._is_placeholder = True


def _mask_month_year(entry):
    def on_key(event):
        entry.after(1, lambda: _apply_mask(entry, [2], max_len=7))
    entry.bind("<KeyRelease>", on_key)


def _mask_full_date(entry):
    def on_key(event):
        entry.after(1, lambda: _apply_mask(entry, [2, 4], max_len=10))
    entry.bind("<KeyRelease>", on_key)


def _apply_mask(entry, positions, max_len=10):
    ph = getattr(entry, "_placeholder", None)
    v = entry.get()
    if ph and v == ph:
        return
    digits = re.sub(r"\D", "", v)[:8]
    if not digits:
        return
    out = ""
    for i, ch in enumerate(digits):
        if i in positions and i > 0:
            out += "/"
        out += ch
    out = out[:max_len]
    if out != v:
        cursor = entry.index("insert")
        entry.delete(0, "end")
        entry.insert(0, out)
        try:
            entry.icursor(min(len(out), cursor + (1 if len(out) > len(v) else 0)))
        except tk.TclError:
            pass


def _bind_valor_format(entry):
    def on_focus_out(_):
        v = _entry_value(entry).strip()
        if not v:
            return
        try:
            num = parse_valor_br(v)
            if num is not None:
                entry.delete(0, "end")
                entry.insert(0, fmt_brl(num))
                entry.configure(fg=COLOR_TEXT)
        except ValueError:
            pass
    entry.bind("<FocusOut>", on_focus_out, add="+")


# Ícone do programa (o mesmo de icone.ico), em PNG por tamanho.
_ICONE = {
    48: (
        "iVBORw0KGgoAAAANSUhEUgAAADAAAAAwCAYAAABXAvmHAAAMG0lEQVR42sWaXYwk11XHf+fequ6e"
        "7pmd9X7E9u5ikhBvVrGcgIMJmAcQRA5KULIRnkWOkOABCfJAAmsEyBBGGxEIDuGBB0DiKQqOnF0M"
        "UiIshISAoCjWGl7skNiYDzvrddbr/ZydmZ7uqnsOD7c+bnX3rNkIKS31TFX1ra7z8T/n/M+5Dbu9"
        "1s1x2jzf7dfaac+6ud0+lsU3meeMBIA7T24cyHrj+0z1KOXkNlSrRQooWp93/ivpOkVBQzwN9efM"
        "r6uOxcl1MX3RdOnfXvvLH73YKHLmRHhjBaqFdz3y0jssHz0ioTxO1t+Hy8AsvlEwxUxB6/P4mVl9"
        "XK3BwEJyr2GqgMV7LcRrlq5TLBRoMb6GyJcpiz+6+MT7n2V93XHqlO6uQGX57/mN878qrv/74vtL"
        "OtnAwrQ2d3xwJbyZIc25JYJXgqaC18rUlk+vmbbCY7VhHM45lw3QcjK1crL++hc/+GnWzXFK4sKO"
        "AqfNc0LCkUfOfdaPDp7U7UugoTTMYyZd64d4WAuilghSfbeFyhvtOpvxFlSKqwIhrm2MoYAZGoIh"
        "3vX3SNi5/OeXTv/MR1M4+cbypyQcfuTcx7Llg5/UrdcLTJ1BKzwGhOrL44MEQ8xAqmMMofaSJdeq"
        "9WKI0VwHEKtiwmjhR20EEwOHBawYl76/+p6luz9QbP/Vz36FtdOeb5wxiS7BDp08f7fP8uew4AmF"
        "i89JLarNAwTDiTItlKCJ5S2FTauIJTHRsbwpToyeF1TrIE4gl3gTVUMkgDjR8AMXn1x7jrXTLuMe"
        "BESdO/eo6416YetyiSTCJ7DBDCcwLZTtScntezzDngNziZIyozRVwFbCNbCJHh1PAt++MmaQO/oZ"
        "UYla6Vb4ylklko1cKG/8LvBQEwOHfuuV/b6w/0bcimlBBzYWmgB1YuxMA/uGjt8+fjvvvXeF5b67"
        "SRK3m6Z4M9ieBP7x2Uuc+sI3uXBlzFLuCFp5i9ZrlcciMCxMCNvfd/lLv/hqBuCm8oPSH+7RnesK"
        "uK4FWzyXQVnK4czH38y9dy39v9SpPcOMh3/sMO9+2yoPPvov3BgXZA6sCXaSDGeCheDy4SCU+sPA"
        "X2fRTuUxXFb713VhE7OIF+PqVsmv//RB7r1riUmp9DPH1k7Bja0JzsktCa5qLC/1WB72mBTK0cPL"
        "fPQDb+F3Pvd1Du7JKEOV7ucDO6LS2TGALOJI9mAmqFag6mabaI8IoQeOjlCDnnd8+Ssv8CuPPUUZ"
        "FJE3AswiGiD88cn38dBP3oMaPPCO/fTqOGiK20xCqDOf6WqjQJObO1mj8kJyoxMjc1Ab+7OPf42X"
        "z19ldXWJEPSWhPfecf3GmM98/qs89N57cEDmBCezMqRyJXJW1CTr8JckJ88WKaGiDdYt471BjveC"
        "iLslBZwTBoMcLzFfRA/GbDWbyTpZqeFPyowHqjwPMy5LMaidzCISsdwY6xZesQDbHBvr1IyFltco"
        "UyVqo0DDbWQBlFKOMiOEE0EkKnNL+Jd473zWvRlstI2B1AOqileNMDEWc5sGYl1rTScFYZDFinwr"
        "MWCwMykJwbrKJ0azNAZqvqRURbDjAdoSTpqDa8bYIVjNc37tIz/Cf71y5ZaFr1+jQc7Jn3ug64Kq"
        "es8GbDRo24fUfUQbxI3GdGFTK9NAqwKdGR/68WP8xA+99TuvA8Mee0Z9ghreSUX6urCtYdOh6jYX"
        "xC2NFaxDiWkocaJgAqGVYY+VYe87rsTpdxokcTZPs9vY0KaRazxgZhW1pYFNl9AlnVSVQtXg6o1p"
        "zK5mLPU8K0sZhnF9q6QoFRAyL+wdZYgImzsl25OASLT4vpU8iYE61qTNNtatxqb1cWC+kFlMaykP"
        "aTNQy+GrvpX/ubDNty9P8L795PvfssL2JPD8K1v4ClalGkcPjVgdZvz7y5tolfeDGrfv7fO2O4dz"
        "QWzoXIcXg7ebs5MYqFOUJrCpSroa4lJsxn/jiZJnEgUVmBTGzlQZTxUnQp5Vpi1hZ6r0M400JI/F"
        "yzkYT0KVviXpyBZwIJ2pSWFBDGAhCZhFDbguCMaWWtQVlQpetaFqvIq015tOcqYQxOwji2WoPaIB"
        "JN7smkLWLEhg03FZN4hFYP9KHrNP9bzRwDEaePaOMvp5m5XyLMbAaOAZDoRSFRPDxLhtJUPSDDaX"
        "hRIZZgcBTSFD8XUrKKnwbWxIpaRVaFc17tzX547b+qhFOpH5KEgvc9x/9ypliGvr6wD3vXW1ZSNS"
        "j4qsiZddYVONXQytKnEnBtI+lnmXWaTToiHxgLA9CVy4Oo0eUGPQ8xzaF/P6+cuT2FlVxO3wvgHi"
        "jT899wzPbl6g7zIU5ZcO38+7lu/oFDJMFsig3cDWuRiwZG7TFb7lHy2wBXj54g6XNqaNhctgrCx5"
        "tiaBly6O6VVBvFMG9mR9nvUv8/Hnn2LJ5zgRtsod/nPrCn9/3893uJDZbrBhl0IW6kAlBkenElfR"
        "Jl0uZBhqRj+TNg4qJUo18qzNQoHYK13TCcOsx4F8iGL0XcZEyzYLNdE/Axub7850jo02PUHX8rFx"
        "iDWgJVctC54GI7N4oQwRy65SpIZ1WRpehAxBzSgri5amuIRPW0NdpAsbbGZ0qTOFLIUNqfDdjqxL"
        "JYQj+wdIkh4HuWNl6Bn0HJvjEEmewAqe1VVBr9obzy3SgUIHNl2aPdcP1MUMSYVPxn0VGFIytzrK"
        "WB0tzyYV+rnw9iOjpg7EHgOC7TYOn1FpNxpRD5PnYkDTSXILm3Tc1yF5xGbk0saUc6/vICKYGf3c"
        "cfTwiGmpvPjqNmpxrBgw3nVkFe/eoPG3mjrP9gWzhawubnP9QLe5XzDS6FjqwtUp42kgcw4ENncK"
        "Nsclm5PAxnZJP491clyUbGzofAe2YL7fYQKzz06zYloHtC4O1lq+MzKvmvqmMld/RYhB66Ik3kvT"
        "93tfXa+ODShMEYRMHIaRiaPs0JNaSDcPm6TNFQuRYHUhFBKiNttKxkLWTixiIcu9MC2NzFcr1ejl"
        "jiIYZWitVJbgPBzKVigscGG6iUcYlzsc3Pu9Xc9YMkieTSyW9CjdIE5nocbscd3smwaCKlpxpjff"
        "vsRo4JtEsdRzLA88w77HzDpUYs+q8B53hDPvPMFzm6/Rcx4BHr7jnbHKG2iIE2rDzcOmaeQ1mVm1"
        "WWgDU2s2JGZnoxgOJZTK09+8xIPvvjOOFnPH4f2DBZMKuOO2/sIYPf6mYxx/07HO9cm0pN/LePrr"
        "5ymmBW6YxZFLOh1pGqwKEWo3GjaqYi+YFtW+gyZzonb7J5TKyjDjL/72RV44t9EE6KJxyc1GKVaN"
        "Kes3QL+X8dKr1/iTL55lNMwJIczIEBLhkbgHwQuNAtk4/KtONjdBXKVydxJWnWcOrm9N+OAn/oEz"
        "//wSlzcmTIrAtFCm5U3ehTItAtMyUBRKWb2LQrmyscPf/NPz/NTHvsDrVzbpede0jTYz3sTMTHBW"
        "jieB4msxi1X7TQcffupx3xt9JOxcLyO0OpsLTWA5iS7fmZQcOThkecl3GWNnstHdkZGK+VoyuN0e"
        "T/jWhevkmTDIPVoxY5udkJthGkrJ+pkWO1/aPPsHH2Jtzdd1QLzjU1psn0CcoIVVnHZmShwJXC9z"
        "9LOMS9fGvHYlNLPKTg+xqJOazS7VpsnKKAe1rvDzKT3Wt1DgxT7ZDMj4xhlj7bTffOL4xeGxh6Zu"
        "sPqgFeMSUwfIblNiU8N7yAUyHyfLuRdyB7kXMqnPhdxD5uK65pqL0wrnYvNkthtsKuFNC8mGOcXW"
        "720889jjrK15zpwJMrvBfeDEk3/me6u/rDtXzUwDZr5Js82elyZNbWib8IaKLOikFlDibpHSBbBR"
        "M4vjasmGTovNz22e/cNfqGTVmP/Tqr5uwinRA2tPPiq4U7gss2ILNITKDPPjvhQmu8Gmo0zCbXQm"
        "z1tIKb2YiBeXY2FqaPjUjbOf/gSsOzi1YKO7+ZFH3M4/8OEn7jOf/aaovl98vhw313SGLaYK6MJN"
        "iHZIPGN5WyD8zHathZ1tjL9Di8/cOPvY07PC3+THHu1O+L4Pf/4I9O8XK95uqnvRIFC2PxlINkg0"
        "mdyR7jQmP+6ISS0056ZaCdF+p5q7hrP/yMU9c/Wrp74VZYqY/78PLdfNsXb6u/9zm/V1x9rarnL8"
        "LxHbWdaEpxlBAAAAAElFTkSuQmCC"),
    32: (
        "iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAHZElEQVR42pWXXYwkVRXHf+fe6uqe"
        "7p2Z/WYFFsJH/IpZDWGNgEbhwQgPKhsGE5UYHkRfjC8QH0Q3GzEm65MhPhg0YowJ2QkvEvlMNGAk"
        "G8EoiWsEgRiBdd1lF3Zmuqe7qs45Ptyq6hpWHqyk07e6qs/533PO/3/OFbrXikdWRQE47OGy2fll"
        "m62JFRvCBdf61tu1C29CPvKQb/N/vfn3NVZvT3ZXjsV2DcwNH/bAEbHL7nnjGkLvLrfyBtdqN6YB"
        "V9xVMAM3vP7GHfeqXhvmBurgFQJuboibOZwV51nx4oFTv7rlOQ4fDhw5YnMA9c4vvefkvSHkRyTr"
        "ByvHoGXtUFsn7kYLxBVcE5AWlIJ5+8zd0k5DDys38XLze2eOff67dSRMGuf7737923G05z5d/4+Z"
        "VyZOwFXclCg+d2h+ofMOqBakK1rVANwdU3P3EAZLwcan7zvz8Be+w8qxKACX3H3qQMziC17OKrci"
        "4kjjJGCsTSpUFaFx1BjupMMaMIqbIm4sLsQ2eglk5YAiWWZaHDz78MrzGUDw8hsSR9hsI6Wldi4Y"
        "42nFoWuXuOUj2+hnUufM08cvXJs5RaU89vxpVn//GsNcUm2kaIm7IlnfxYpvAndkHP5d5hv2cSvH"
        "YBaSMSWK8fa44svXL/PjO/fz/1633XAxoxweeOxVto8Cqk2kPFBtiptfx2d+1M8uXduzBL4TSsCk"
        "CZe7EzG+8omduMNDT51g9am/MuhneLvz+qqXEoTNacmhmz7Il24+wJ2fvpwHn3wF125tmJg6uO3Y"
        "29uzPbMiSOiZ4JLyhYM75koWnEFPEIHv/+xpTpx4gzjMUfP/uesYBN0sOPHqae645QALeSSPjlqi"
        "bFu8EsBVXFWytANNu3KrAdicWvU1HPQY7RgyHPSwdwEQRJgOMkYLeRsYMyWK1PRsgDT0DGRAKjij"
        "g9KRJD5toMeTgs1ZRQzy7gCCMJ1VbEyKOjWenAa20BMENEUiRUAVYqi57e3L4orVUbjpo1dy8swa"
        "i6M+5j4v/EbNJEUghMBNB69IZs3alHqjH6YgAhgwrgFQK1f7B23TEGqxvv+emzly1ydrw46ItM/M"
        "k9bE+oedy8M2JbjjdFTSff6nSJ0C8yQybkCze29lFGBaKIOFBYLAoJccbRbJ2EKe7qelY16/m8fa"
        "kYHU4tWqZQIMkME6eB9c5iloI9I2Lf7x703WJhVuzlXvGTKrjNffnAJwya4+C3nk5ZMTJAiLg8iB"
        "KxZbZWw21UTBEfBqXoTtiz6ny/yTkM4KayNXlEah1kazqJwgRulGdGFadiTCFa/rINWAp6JxYzye"
        "NiyoEI/vKMCairWh/Xv6rE8UBPZsz6nUCbUw717uMexlDLwPDv2BtwolDQtMt7AgRQYy1oCBgW9l"
        "QapcbWVu2yBDSKLU7wV6EZZGGY6z1O9xjjGP2otMTbk2XMxBLkl5TvI7X7vVbcMZQZOCuqs1QsG8"
        "nzcTy0snJ0ymippz5b4FZpVx8uwMdYfdGT/dfJ57X3wSiT0+vG0ff77u64hInYJGiLS2G8CUMZIA"
        "mDsB7Uw5SQMaMAmwd/I6Z1MjeYUbo3zIYsyT8tX60DKpFSKvi9IhAVgDHUBkPlx0Bo3G0VX7hmxM"
        "lSCwezn1g2E/UrmxeynCa6BuVB3qpk7tW1lgitf6gLQpULytAeuwYl4DlTqVGiJJilWdskoOzbrD"
        "ZXftyWHwziTlbT9AWhY4Yg3vve4FW5vRP09vMi0sdUKHmSqnzhWoOyMbYDhRhEwChm+hISadKUqB"
        "gNUsCE1+tg6XqVikk+heTAwIAlkUshgQSbIeo7AYc8bljDPFhLxpsmm2q+15W+RdkctCrk7RREbb"
        "ChOcsiopK8XcufyiAdMipWD7KMPMGeUBB5aHwld3XMvV/V3MTPnQaG8azUqlLEr6eaxnxqYZJYmW"
        "6YJnr7/cX9u7f/YWxL2pzZm4G0GMqqx48IlXOPjeXSwPe9Q9pr1avQdyBty67wNbnv/8kb8wK0oW"
        "ckHn7dghCvhb4x2n3s54+sbKvvjos1mevc8KrRVJUTUWhxm/eOJlZrOSz92wn34vIk1YO9SUNI6i"
        "loqsLJVHnnmJX/7mBZaGvc54rmBmZD1x9+M8fv9MAHbf/utrYm/wJ6umFVbGNL0m2gjO+Y0pmBFI"
        "I9XWw0mHXk0dqWJuLA8z3DqDiKm7u0rIMq82r1v/49HjkZVjcbJ66OTw/YdCGCzf6NWmuavRGSCG"
        "eWDQgzyDPBP6WaDfS5Lcz4R+xvy+JwzywEIeMG1OVeqYqeNINsy8WD+6/twPH2RlJUb+tuoJxG2/"
        "HV792YyQfUpiP4irgAsgbi7uLuZIGhXqdYqUmFvndxe3+h6vbQQh9oLgwYvJ0fXnjn6LlZXI6qp1"
        "DqfpwLjz1oc+FkL8mlt5Paq78Cq4G2j36KXvWHvnlKTtVI2lwylwztyPg/5k4/gP/gCHA3QPp+3x"
        "vHN0XjmWX1TF7TZbC/MXxu9YThgDoy1P6tWkVsUMGy+fO8/j98+S3ZXI6mo76fwX17ME5L6fVNcA"
        "AAAASUVORK5CYII="),
    16: (
        "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAACxUlEQVR42k2Ty2udZRCHn3m/95yc"
        "pE3TXEwDarRBhQpa24XauugmG7sSrSvdFOtfoC2I4jFSENy4daHdiIpQcKduahAVtS2lCCIKpfbi"
        "oiZN09Scc/K9c3HxxeisZmCYeX5zEbqRWBCfffXPp1Juzd+4eXu43+uDq6AFvAZTUI0qw/R4e1B6"
        "vTPLnz39Ld1uEoB7X7n2mrSGT9bF0v7ZzF3bhXADNyKUsMZfWl3n3G/LtChhg7U3l08fOSmzJ64f"
        "TNXQ96u37/DsvrZ+eOxuAQcCEP6zBMBL752PTxav5J3b2+jG2qHsRQ9X1VAMej178oHxvHJrjQMv"
        "fwThiDQFIgJ3+OHUUQ7smeDUl7+qjFSVaxzOYaWNFcFV1ILeoHDp+k06rWqrtwDrG8p6v0bVQFXC"
        "VcJKOxMa4YVwhTByrnALBqGk/xGEBTknCAdXwhSJEjncCDcklP6gZnpyhu8+ONpgRzTqRUBgZmoH"
        "/cE1JBS84GpkTMEKYYVwI6XE7D27iIDpnUOIwI1bG4hAlRLh1uSagivZvSY8E1aoUhARfLp4haLO"
        "vrkxQuDCpVVaFRx/fg850TT0hiLj1uzZFDdDRHjk/jHUnPtmttGhRceGqKpmkWYG3lB7KBmtoWpt"
        "SnAAJne0KeZMjXS4mK/y9cZlRqshnuAg4rFJUEAbAglvNAlOBHzz8zK1G2W38H7nHJ//cR5Smxfn"
        "HqWNgP87gyI5vNRhOcJL5AQi8NjcGLUbs7s6PNd6mI63GU1tJmMEKgctgWuElpLd7CvXjddbVeQL"
        "vy8pPCjz+6e3jmg3e3lhZu9W/NMvV0kVlWstYfGFAEwdOf1Gqtpv13Utjz80zsRoa/NQHPeCu0I4"
        "Kyt3+PHiZXIyvPTe+vvsuwtCt5tYWPCpZz4+JFWeX/prZZh+T3AHq8E3X1oNUsTYxLaBlsGZ9bPv"
        "LEI3/QPswb+APR57UAAAAABJRU5ErkJggg=="),
}


# ===================== Atalho na Área de Trabalho ===================== #

def _pastas_area_de_trabalho():
    """Área de Trabalho do usuário (mesmo no OneDrive) e a comum a todos."""
    pastas = []
    for csidl in (0x10, 0x19):
        buf = ctypes.create_unicode_buffer(260)
        ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf)
        pastas.append(buf.value)
    return pastas


def _ha_atalho_para(nome_exe, pastas):
    """True se algum atalho dessas pastas já abre um programa com esse nome."""
    nome = nome_exe.lower()
    for pasta in pastas:
        if not os.path.isdir(pasta):
            continue
        for arq in os.listdir(pasta):
            if not arq.lower().endswith(".lnk"):
                continue
            try:
                with open(os.path.join(pasta, arq), "rb") as f:
                    dados = f.read().lower()
            except OSError:
                continue
            if nome.encode("utf-16-le") in dados or nome.encode() in dados:
                return True
    return False


def _criar_atalho(caminho_lnk, exe):
    """Cria um atalho do Windows (.lnk). Usa a interface do próprio Windows em
    vez do PowerShell, que pode estar bloqueado por política."""
    ole32 = ctypes.windll.ole32

    def guid(texto):
        g = (ctypes.c_byte * 16)()
        ole32.CLSIDFromString(texto, g)
        return g

    def chamar(obj, indice, tipos, *args):
        tabela = ctypes.cast(obj, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]
        ctypes.WINFUNCTYPE(ctypes.HRESULT, ctypes.c_void_p, *tipos)(
            tabela[indice])(obj, *args)

    def liberar(obj):
        tabela = ctypes.cast(obj, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]
        ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(tabela[2])(obj)

    texto = [ctypes.c_wchar_p]
    ole32.CoInitialize(None)
    link, arquivo = ctypes.c_void_p(), ctypes.c_void_p()
    ctypes.oledll.ole32.CoCreateInstance(
        guid("{00021401-0000-0000-C000-000000000046}"), None, 1,
        guid("{000214F9-0000-0000-C000-000000000046}"), ctypes.byref(link))
    try:
        chamar(link, 20, texto, exe)                             # SetPath
        chamar(link, 9, texto, os.path.dirname(exe))             # SetWorkingDirectory
        chamar(link, 7, texto, APP_TITLE)                        # SetDescription
        chamar(link, 17, texto + [ctypes.c_int], exe, 0)         # SetIconLocation
        chamar(link, 0, [ctypes.c_void_p, ctypes.c_void_p],      # -> IPersistFile
               guid("{0000010B-0000-0000-C000-000000000046}"),
               ctypes.byref(arquivo))
        try:
            chamar(arquivo, 6, texto + [ctypes.c_int], caminho_lnk, 1)   # Save
        finally:
            liberar(arquivo)
    finally:
        liberar(link)


# ===================== Aplicação principal ===================== #


class CalculadoraApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        # Dimensionamento simples (Tkinter puro, sem mexer em DPI). As abas
        # maiores (Cobrança/Atraso) têm rolagem própria, então o conteúdo
        # continua acessível mesmo em telas menores. O tamanho da fonte é
        # ajustável pelo seletor "Tamanho" (Pequeno/Médio/Grande), lembrado
        # entre sessões.
        try:
            _sw = self.winfo_screenwidth()
            _sh = self.winfo_screenheight()
            _w = min(1180, max(1000, _sw - 80))
            _h = min(940, max(700, _sh - 90))
            self.geometry(f"{_w}x{_h}")
        except Exception:
            self.geometry("1100x860")
        self.minsize(1060, 600)
        # Abre maximizado para aproveitar toda a altura da tela: assim a aba
        # Demonstrativo mostra entradas + resultado de uma vez. Dispara no
        # momento em que a janela é exibida (<Map>), com fallback via after().
        self._ja_maximizou = False
        def _maximizar_inicial(_e=None):
            if getattr(self, "_ja_maximizou", False):
                return
            self._ja_maximizou = True
            try:
                self.unbind("<Map>")
            except Exception:
                pass
            try:
                self.state("zoomed")
            except Exception:
                try:
                    self.attributes("-zoomed", True)
                except Exception:
                    pass
        self.bind("<Map>", _maximizar_inicial)
        self.after(400, _maximizar_inicial)

        self.configure(bg=COLOR_BG)
        # Carrega a preferência de tamanho ANTES de montar a UI, para o
        # seletor já nascer marcado na opção correta.
        self._tamanho_atual = self._carregar_pref_tamanho()
        self._build_styles()
        self._build_ui()
        self._update_clock()

        # Aplica o tamanho salvo da última sessão (ou 'auto' na 1ª vez).
        self._aplicar_tamanho_inicial()

        # Confirmação ao fechar a janela (botão X, Alt+F4), para evitar
        # fechar o programa sem querer e perder um cálculo na tela.
        self.protocol("WM_DELETE_WINDOW", self._confirmar_saida)

        # Tutorial de boas-vindas (aparece apenas na primeira vez)
        self.after(400, self._verificar_tutorial)

        # Atalho na Área de Trabalho (só na primeira abertura do .exe)
        self.after(1500, self._verificar_atalho)

        # Verifica atualizações em background (após 3 s para não atrasar a abertura)
        self.after(3000, self._verificar_atualizacao)

    def _confirmar_saida(self):
        if messagebox.askyesno(
                "Sair", "Deseja realmente sair?",
                icon="question", default="no", parent=self):
            self.destroy()

    # ---------- Auto-atualização via GitHub Releases ------------------------- #

    def _verificar_atualizacao(self):
        """Verifica em background se há nova versão disponível no GitHub."""
        if GITHUB_REPO.startswith("SEU_USUARIO"):
            return  # repositório não configurado, pula silenciosamente
        def _worker():
            url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
            try:
                req = urllib.request.Request(
                    url,
                    headers={"User-Agent": f"calculadora-bcb/{APP_VERSION}",
                             "Accept": "application/vnd.github+json"},
                )
                with urllib.request.urlopen(req, timeout=8) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                nova_versao = data.get("tag_name", "").lstrip("v")
                if not nova_versao:
                    return
                if not _versao_maior(nova_versao, APP_VERSION):
                    # Mesma versão publicada: confere se a instalação está completa
                    if not _versao_maior(APP_VERSION, nova_versao):
                        self._verificar_reparo(data)
                    return
                # Procura o asset .zip
                asset_url = None
                for asset in data.get("assets", []):
                    if asset.get("name", "").lower().endswith(".zip"):
                        asset_url = asset["browser_download_url"]
                        break
                notes = data.get("body", "").strip()[:400] or "Sem notas de versão."
                # Notifica a UI (thread-safe via after)
                self.after(0, lambda: self._mostrar_atualizacao(
                    nova_versao, asset_url, notes))
            except Exception:
                pass  # falha silenciosa — sem internet, API off etc.
        t = threading.Thread(target=_worker, daemon=True)
        t.start()

    def _mostrar_atualizacao(self, versao: str, asset_url, notes: str):
        """Dialog informando que há nova versão disponível."""
        # A tentativa anterior falhou? (o atualizador grava _update_falhou.txt)
        falhou_antes, falha_src, exe_dir = False, None, ""
        try:
            if getattr(_sys, "frozen", False):
                exe_dir = os.path.dirname(os.path.abspath(_sys.executable))
                fp = os.path.join(exe_dir, "_update_falhou.txt")
                if os.path.exists(fp):
                    falhou_antes = True
                    with open(fp, encoding="utf-8-sig") as f:
                        partes = f.read().strip().split("|", 1)
                    if len(partes) == 2 and os.path.isdir(partes[1]):
                        falha_src = partes[1]
        except Exception:
            pass

        win = tk.Toplevel(self)
        win.title("Atualização disponível")
        win.resizable(False, False)
        win.grab_set()
        win.configure(bg=COLOR_BG)
        win.geometry("520x400" if falhou_antes else "480x320")
        win.transient(self)

        # Cabeçalho
        hdr = tk.Frame(win, bg=COLOR_BCB_BLUE, padx=12, pady=10)
        hdr.pack(fill="x")
        tk.Label(hdr, text="Nova versão disponível!",
                 font=F(13, "bold"),
                 fg="white", bg=COLOR_BCB_BLUE).pack(anchor="w")
        tk.Label(hdr,
                 text=f"Versão atual: {APP_VERSION}   →   Nova versão: {versao}",
                 font=F(10),
                 fg="#c8d8e8", bg=COLOR_BCB_BLUE).pack(anchor="w", pady=(2, 0))

        # Notas
        body = tk.Frame(win, bg=COLOR_BG, padx=12, pady=10)
        body.pack(fill="both", expand=True)
        if falhou_antes:
            tk.Label(body,
                     text=("⚠ A última tentativa de atualização automática não "
                           "conseguiu substituir os arquivos neste computador. "
                           "Tente de novo ou use 'Atualizar manualmente'."),
                     font=F(9, "bold"), bg=COLOR_BG, fg="#B00020",
                     wraplength=490, justify="left").pack(anchor="w", pady=(0, 6))
        tk.Label(body, text="O que há de novo:", font=F(9, "bold"),
                 bg=COLOR_BG, fg=COLOR_TEXT).pack(anchor="w")
        txt = tk.Text(body, height=7, wrap="word",
                      font=F(9), relief="flat",
                      bg=COLOR_PANEL, fg=COLOR_TEXT, bd=0,
                      padx=10, pady=8)
        txt.pack(fill="both", expand=True, pady=(4, 0))
        txt.insert("1.0", notes)
        txt.configure(state="disabled")

        # Botões
        btn_frame = tk.Frame(win, bg=COLOR_BG, padx=12, pady=8)
        btn_frame.pack(fill="x")

        def _fechar():
            win.destroy()

        def _atualizar():
            if not asset_url:
                messagebox.showwarning(
                    "Sem arquivo",
                    "Nenhum arquivo .zip encontrado nessa release.\n"
                    "Acesse o GitHub para baixar manualmente.",
                    parent=win)
                return
            win.destroy()
            self._baixar_e_atualizar(asset_url, versao)

        def _manual():
            import webbrowser
            if falha_src:
                msg = ("A versão nova já foi baixada neste computador.\n\n"
                       "1) Feche este aplicativo.\n"
                       "2) Na pasta que vai abrir (versão nova), copie o "
                       "CalculadoraBCB.exe e a pasta _internal.\n"
                       f"3) Cole em:\n{exe_dir}\n"
                       "   escolhendo 'Substituir os arquivos no destino'.\n"
                       "4) Abra o CalculadoraBCB.exe novamente.")
            else:
                msg = ("1) Feche este aplicativo.\n"
                       "2) Baixe o arquivo .zip na página que vai abrir e extraia.\n"
                       "3) Entre na pasta 'CalculadoraBCB' extraída e copie o "
                       "CalculadoraBCB.exe e a pasta _internal.\n"
                       f"4) Cole em:\n{exe_dir}\n"
                       "   escolhendo 'Substituir os arquivos no destino'.\n"
                       "5) Abra o CalculadoraBCB.exe novamente.")
            messagebox.showinfo("Atualizar manualmente", msg, parent=win)
            try:
                if falha_src:
                    os.startfile(falha_src)
                else:
                    webbrowser.open(f"https://github.com/{GITHUB_REPO}/releases/latest")
                if exe_dir:
                    os.startfile(exe_dir)
            except Exception:
                pass

        ttk.Button(btn_frame, text="Agora não", command=_fechar,
                   style="BCBSecondary.TButton").pack(
                      side="right", padx=(6, 0))
        if asset_url:
            ttk.Button(btn_frame, text="Atualizar agora",
                       command=_atualizar, style="BCB.TButton").pack(
                          side="right")
        if falhou_antes:
            ttk.Button(btn_frame, text="Atualizar manualmente", command=_manual,
                       style="BCBSecondary.TButton").pack(
                          side="right", padx=(0, 6))

    def _verificar_reparo(self, data):
        """Roda na thread de verificação. Se o executável é desta versão mas a
        pasta _internal veio de uma versão anterior (o atualizador antigo, até a
        2.9.37, só consegue trocar o .exe), baixa o pacote completo da MESMA
        versão e conclui a instalação — uma única vez por versão."""
        try:
            if not getattr(_sys, "frozen", False):
                return
            if _ler_build_stamp() == APP_VERSION:
                return
            exe_dir = os.path.dirname(os.path.abspath(_sys.executable))
            marca = os.path.join(exe_dir, "_reparo_tentado.txt")
            try:
                with open(marca, encoding="utf-8") as f:
                    if f.read().strip() == APP_VERSION:
                        return   # já tentou nesta versão; não insiste
            except OSError:
                pass
            asset_url = None
            for asset in data.get("assets", []):
                if asset.get("name", "").lower().endswith(".zip"):
                    asset_url = asset["browser_download_url"]
                    break
            if not asset_url:
                return
            with open(marca, "w", encoding="utf-8") as f:
                f.write(APP_VERSION)
            self.after(0, lambda: self._baixar_e_atualizar(
                asset_url, APP_VERSION, automatico=True))
        except Exception:
            pass

    def _baixar_e_atualizar(self, asset_url: str, versao: str = "",
                            automatico: bool = False):
        """Baixa o .zip da release (formato pasta/onedir) e substitui a PASTA do
        app (executável + _internal), depois reinicia.

        v2.9.38: o .bat antigo usava  for /r ... in (CalculadoraBCB.exe) , que no
        Windows NÃO confere se o arquivo existe — acabava apontando para uma
        subpasta qualquer da _internal e o executável nunca era trocado (loop de
        "atualizar"). Agora a extração e a localização da pasta nova são feitas
        aqui em Python, e um script PowerShell espera o app fechar, copia com
        retentativa, CONFERE (hash) se o executável foi trocado, registra tudo
        em _update_log.txt e só então reinicia. Se não conseguir, grava
        _update_falhou.txt e o app oferece a atualização manual (sem loop)."""
        import sys

        win = tk.Toplevel(self)
        win.title("Concluindo atualização…" if automatico
                  else "Baixando atualização…")
        win.resizable(False, False)
        win.grab_set()
        win.configure(bg=COLOR_BG)
        win.geometry("400x130")
        win.transient(self)

        tk.Label(win, text=("Concluindo a atualização (só desta vez), aguarde…"
                            if automatico else "Baixando nova versão, aguarde…"),
                 font=F(10), bg=COLOR_BG, fg=COLOR_TEXT).pack(
                     pady=(18, 6))
        bar = ttk.Progressbar(win, mode="indeterminate", length=360)
        bar.pack(pady=4)
        bar.start(10)
        status_lbl = tk.Label(win, text="Conectando…",
                              font=F(9), bg=COLOR_BG, fg="#666666")
        status_lbl.pack()

        def _worker():
            try:
                # Auto-update só na versão compilada (.exe)
                if not getattr(sys, "frozen", False):
                    self.after(0, lambda: (
                        bar.stop(), win.destroy(),
                        messagebox.showinfo(
                            "Desenvolvimento",
                            "Auto-update disponível apenas na versão compilada.",
                            parent=self)
                    ))
                    return

                import shutil
                import zipfile
                current_exe = os.path.abspath(sys.executable)
                exe_dir     = os.path.dirname(current_exe)
                zip_path    = os.path.join(exe_dir, "_update.zip")
                temp_dir    = os.path.join(exe_dir, "_update_temp")
                script_path = os.path.join(exe_dir, "_updater.ps1")

                # Limpa restos de tentativas anteriores (inclusive do .bat antigo)
                shutil.rmtree(temp_dir, ignore_errors=True)
                for velho in (zip_path, script_path,
                              os.path.join(exe_dir, "_updater.bat")):
                    try:
                        os.remove(velho)
                    except OSError:
                        pass

                # Download do ZIP
                self.after(0, lambda: status_lbl.configure(text="Baixando arquivo…"))
                req = urllib.request.Request(
                    asset_url,
                    headers={"User-Agent": f"calculadora-bcb/{APP_VERSION}"})
                with urllib.request.urlopen(req, timeout=120) as resp, \
                        open(zip_path, "wb") as f:
                    total = int(resp.headers.get("Content-Length", 0))
                    downloaded = 0
                    while True:
                        chunk = resp.read(65536)
                        if not chunk:
                            break
                        f.write(chunk)
                        downloaded += len(chunk)
                        if total:
                            pct = int(downloaded * 100 / total)
                            self.after(0, lambda p=pct: status_lbl.configure(
                                text=f"Baixando… {p}%"))

                # Extração (aqui em Python) e localização da pasta nova
                self.after(0, lambda: status_lbl.configure(text="Extraindo arquivos…"))
                with zipfile.ZipFile(zip_path) as zf:
                    zf.extractall(temp_dir)
                src_dir, exe_nome = _localizar_pasta_app(temp_dir)
                if not src_dir:
                    raise RuntimeError(
                        "O pacote baixado não contém a pasta do aplicativo "
                        "(CalculadoraBCB.exe + _internal).")

                script = _montar_script_atualizacao(
                    os.getpid(), src_dir, os.path.join(src_dir, exe_nome),
                    exe_dir, current_exe, temp_dir, zip_path, versao or "?",
                    script_path)
                with open(script_path, "w", encoding="utf-8-sig", newline="") as f:
                    f.write(script)

                self.after(0, lambda: self._finalizar_atualizacao(
                    script_path, win, automatico))
            except PermissionError as err:
                msg = ("Sem permissão para gravar na pasta do aplicativo:\n"
                       f"{err}\n\nDica: deixe a pasta do aplicativo fora de "
                       "'Arquivos de Programas' (ex.: C:\\CalculadoraBCB) "
                       "ou atualize manualmente.")
                self.after(0, lambda m=msg: (
                    bar.stop(), win.destroy(),
                    None if automatico else messagebox.showerror(
                        "Erro ao atualizar", m, parent=self)))
            except Exception as err:
                self.after(0, lambda e=err: (
                    bar.stop(), win.destroy(),
                    None if automatico else messagebox.showerror(
                        "Erro ao atualizar",
                        f"Não foi possível concluir a atualização:\n{e}",
                        parent=self)))

        threading.Thread(target=_worker, daemon=True).start()

    def _finalizar_atualizacao(self, script_path: str, win: tk.Toplevel,
                               automatico: bool = False):
        """Confirma reinício e executa o script de substituição."""
        try:
            win.destroy()
        except Exception:
            pass
        if automatico:
            messagebox.showinfo(
                "Concluindo atualização",
                "Falta só um passo para concluir a atualização.\n\n"
                "O aplicativo vai fechar e abrir de novo sozinho em alguns "
                "segundos.",
                parent=self)
        elif not messagebox.askyesno(
                "Atualização pronta",
                "O arquivo foi baixado com sucesso!\n\n"
                "O aplicativo será fechado e reiniciado automaticamente "
                "com a nova versão. Deseja continuar?",
                parent=self):
            return
        import subprocess
        # Ambiente limpo: o app novo não deve herdar variáveis internas do
        # PyInstaller deste processo (evita confusão entre instâncias).
        env = {k: v for k, v in os.environ.items()
               if not (k.upper().startswith("_PYI") or k.upper().startswith("_MEI")
                       or k.upper() in ("TCL_LIBRARY", "TK_LIBRARY"))}
        env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
        flags = 0
        for nome in ("CREATE_NO_WINDOW", "CREATE_NEW_PROCESS_GROUP"):
            flags |= getattr(subprocess, nome, 0)

        def _iniciar(args):
            """True se o PowerShell ficou rodando (o script espera este app
            fechar); False se terminou na hora (ex.: política bloqueou)."""
            try:
                proc = subprocess.Popen(args, env=env, creationflags=flags,
                                        close_fds=True,
                                        cwd=os.path.dirname(script_path))
            except Exception:
                return False
            try:
                proc.wait(timeout=4)
                return False
            except subprocess.TimeoutExpired:
                return True

        base = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                "-WindowStyle", "Hidden"]
        cmd_alt = ("$c = [IO.File]::ReadAllText(" + _ps_str(script_path) +
                   ", [Text.Encoding]::UTF8); Invoke-Expression $c")
        try:
            self.configure(cursor="watch")
            self.update_idletasks()
        except Exception:
            pass
        iniciou = (_iniciar(base + ["-File", script_path])
                   or _iniciar(base + ["-Command", cmd_alt]))
        if not iniciou:
            try:
                self.configure(cursor="")
                exe_dir = os.path.dirname(script_path)
                src = os.path.join(exe_dir, "_update_temp")
                achado, _n = _localizar_pasta_app(src)
                with open(os.path.join(exe_dir, "_update_falhou.txt"), "w",
                          encoding="utf-8") as f:
                    f.write(f"?|{achado or ''}")
            except Exception:
                pass
            messagebox.showerror(
                "Atualização bloqueada",
                "O Windows deste computador não permitiu iniciar o atualizador "
                "automático (política de segurança).\n\n"
                "O aplicativo continua aberto. Na próxima vez que aparecer o "
                "aviso de atualização, use o botão 'Atualizar manualmente' — "
                "a versão nova já está baixada.",
                parent=self)
            return
        self.destroy()

    # ---------- Tutorial de boas-vindas -------------------------------------- #

    _TUTORIAL_PASSOS = [
        {
            "titulo": "VERSÃO BETA TEST",
            "texto": (
                "Esta é uma versão de TESTE do aplicativo.\n\n"
                "Os cálculos estão sendo validados e podem conter erros. "
                "NÃO utilize os resultados para fins oficiais sem conferir "
                "com a Calculadora do Cidadão do Banco Central "
                "(bcb.gov.br/calcidadao) ou outra fonte confiável.\n\n"
                "Correções e melhorias serão feitas ao longo dos testes. "
                "Agradecemos a sua colaboração!"
            ),
        },
        {
            "titulo": "Índices de Preços",
            "texto": (
                "Corrige um valor entre duas datas usando IPCA, IGP-M, "
                "INPC, IPCA-E, IPC-BR ou IPC-SP.\n\n"
                "Como preencher:\n"
                "• Valor original → o montante na data de origem\n"
                "• Data de origem → quando o valor era aquele\n"
                "• Data de atualização → hoje (ou a data desejada)\n"
                "• Índice → escolha o índice de correção\n\n"
                "Clique em Calcular. O resultado mostra o fator e o valor corrigido."
            ),
        },
        {
            "titulo": "Selic",
            "texto": (
                "Corrige um valor pela taxa Selic acumulada no período.\n\n"
                "Como preencher:\n"
                "• Valor original → o montante a corrigir\n"
                "• Data de origem → data inicial\n"
                "• Data de atualização → data final\n\n"
                "Indicada para cálculos financeiros e correções de tributos "
                "federais que usam a Selic como referência."
            ),
        },
        {
            "titulo": "Lote (várias correções)",
            "texto": (
                "Processa múltiplas correções de uma só vez.\n\n"
                "Como usar:\n"
                "• Adicione linhas com: valor, data inicial, data final e índice\n"
                "• Clique em Calcular Lote\n"
                "• Exporte os resultados em CSV ou XLSX\n\n"
                "Útil quando há muitos valores a corrigir com diferentes "
                "datas e índices."
            ),
        },
        {
            "titulo": "Demonstrativo Previdenciário",
            "texto": (
                "Calcula contribuições previdenciárias em atraso "
                "(FUNFIN/SEI), com correção e juros por competência.\n\n"
                "Como preencher:\n"
                "• Base de cálculo → salário de contribuição do mês\n"
                "• Competência → mês/ano da contribuição atrasada\n"
                "• Alíquotas → Segurado e Patronal (%)\n"
                "• Índice de correção → IPCA (padrão) ou Selic\n"
                "• Data de atualização → data base do cálculo\n\n"
                "Gera o total de Segurado + Patronal com correção, juros e "
                "o detalhamento por competência. Exporta para CSV, XLSX e PDF."
            ),
        },
        {
            "titulo": "Cobrança Amigável",
            "texto": (
                "Atualiza um débito único com correção + juros + multa + "
                "honorários, com abatimento de parcelas pagas e crédito de 13º.\n\n"
                "Como preencher:\n"
                "• Data de origem / Valor original → o débito inicial\n"
                "• Data de atualização → data base\n"
                "• Multa, Juros, Honorários → marque e informe % se quiser\n"
                "• Parcelas pagas → abatimento de valores já quitados\n\n"
                "Para várias competências, marque\n"
                "\"Lançar débito em várias competências\" e entre com cada "
                "mês separadamente — isso garante que o resultado bata com "
                "o Demonstrativo Previdenciário."
            ),
        },
        {
            "titulo": "Atraso de Parcela",
            "texto": (
                "Calcula o valor atualizado de uma parcela contratual "
                "em atraso (Lei 13.275/2002).\n\n"
                "Como preencher:\n"
                "• Valor da parcela → valor original no vencimento\n"
                "• Data de vencimento → quando era para ter sido pago\n"
                "• Data de pagamento → data efetiva (ou data de cálculo)\n\n"
                "O sistema aplica automaticamente:\n"
                "correção IPCA + multa 10% + juros 1% a.m."
            ),
        },
        {
            "titulo": "Exportações",
            "texto": (
                "Todos os resultados podem ser exportados.\n\n"
                "Formatos disponíveis:\n"
                "• CSV → para qualquer planilha (Excel, LibreOffice…)\n"
                "• XLSX → Excel formatado com layout institucional BCB\n"
                "• PDF → disponível no Demonstrativo e Cobrança Amigável\n\n"
                "Os botões de exportação aparecem logo acima do resultado "
                "após o cálculo.\n\n"
                "Lembre-se: os valores são obtidos em tempo real da API "
                "pública do Banco Central. É necessária conexão com a internet."
            ),
        },
    ]

    def _verificar_tutorial(self):
        """Exibe o tutorial se ainda não foi visto."""
        path = self._arquivo_config()
        if path and os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                if cfg.get("tutorial_visto"):
                    return  # já viu, não mostra de novo
            except Exception:
                pass
        self._mostrar_tutorial()

    def _marcar_tutorial_visto(self):
        """Salva no config que o tutorial já foi exibido."""
        path = self._arquivo_config()
        if not path:
            return
        cfg = {}
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            except Exception:
                pass
        cfg["tutorial_visto"] = True
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(cfg, f)
        except Exception:
            pass

    def _mostrar_tutorial(self):
        """Cria e exibe o overlay de tutorial estilo card flutuante."""
        passos = self._TUTORIAL_PASSOS
        total = len(passos)
        estado = {"passo": 0, "janela": None}

        def _criar_card(passo_idx):
            # Destrói card anterior se existir
            if estado["janela"] and estado["janela"].winfo_exists():
                estado["janela"].destroy()

            p = passos[passo_idx]
            num = passo_idx + 1

            # Janela-card (Toplevel sem decoração)
            card = tk.Toplevel(self)
            card.overrideredirect(True)          # sem barra de título
            card.attributes("-topmost", True)
            card.configure(bg=COLOR_BORDA)
            estado["janela"] = card

            # Card principal
            corpo = tk.Frame(card, bg=COLOR_PANEL, padx=26, pady=20,
                             relief="flat", bd=0)
            corpo.pack(fill="both", expand=True, padx=1, pady=1)

            # Linha 1: badge de passo
            badge_frame = tk.Frame(corpo, bg=COLOR_PANEL)
            badge_frame.pack(fill="x", anchor="w")

            # Badge colorido (ex: "1 / 8")
            badge_bg = COLOR_BCB_BLUE if passo_idx > 0 else "#c0392b"
            badge = tk.Label(
                badge_frame,
                text=f"  {num} / {total}  ",
                bg=badge_bg, fg="white",
                font=F(9, "bold"),
                padx=4, pady=2,
            )
            badge.pack(side="left")

            # Linha 2: título
            titulo_frame = tk.Frame(corpo, bg=COLOR_PANEL)
            titulo_frame.pack(fill="x", pady=(10, 0))

            tk.Label(titulo_frame, text=p["titulo"],
                     bg=COLOR_PANEL, fg=COLOR_BCB_BLUE,
                     font=F(14, "bold"),
                     anchor="w").pack(side="left", fill="x")

            # Separador
            tk.Frame(corpo, bg=COLOR_BORDA, height=1).pack(fill="x", pady=(8, 0))

            # Corpo do texto
            tk.Label(corpo, text=p["texto"],
                     bg=COLOR_PANEL, fg=COLOR_TEXT,
                     font=F(10),
                     justify="left", wraplength=380,
                     anchor="nw").pack(fill="x", pady=(10, 12))

            # Rodapé: "Pular" | dots | "Próximo / Concluir"
            rodape = tk.Frame(corpo, bg=COLOR_PANEL)
            rodape.pack(fill="x")

            def _pular():
                _marcar_e_fechar()

            def _proximo():
                if estado["passo"] < total - 1:
                    estado["passo"] += 1
                    _criar_card(estado["passo"])
                else:
                    _marcar_e_fechar()

            def _marcar_e_fechar():
                self._marcar_tutorial_visto()
                if estado["janela"] and estado["janela"].winfo_exists():
                    estado["janela"].destroy()

            # Botão "Pular tutorial"
            ttk.Button(
                rodape, text="Pular tutorial", style="BCBSecondary.TButton",
                command=_pular).pack(side="left")

            # Dots de progresso (centro)
            dots_frame = tk.Frame(rodape, bg=COLOR_PANEL)
            dots_frame.pack(side="left", expand=True)
            for i in range(total):
                cor = COLOR_BCB_BLUE if i == passo_idx else "#c8d0d8"
                tk.Label(dots_frame, text="●", bg=COLOR_PANEL,
                         fg=cor, font=F(9)).pack(side="left", padx=1)

            # Botão "Próximo / Concluir"
            btn_txt = "Concluir" if passo_idx == total - 1 else "Próximo"
            ttk.Button(
                rodape, text=btn_txt, style="BCB.TButton",
                command=_proximo).pack(side="right")

            # Posiciona o card no centro-inferior da janela principal
            self.update_idletasks()
            card.update_idletasks()
            w_card = card.winfo_reqwidth()
            h_card = card.winfo_reqheight()
            w_app  = self.winfo_width()
            h_app  = self.winfo_height()
            x_app  = self.winfo_rootx()
            y_app  = self.winfo_rooty()
            # Centra horizontalmente, posiciona um pouco abaixo do centro
            cx = x_app + (w_app - w_card) // 2
            cy = y_app + int(h_app * 0.20)
            card.geometry(f"+{cx}+{cy}")

            # Permite fechar com ESC
            card.bind("<Escape>", lambda e: _marcar_e_fechar())

        # Inicia no passo 0
        _criar_card(0)

    def _abrir_tutorial_manual(self):
        """Reabre o tutorial a qualquer momento (chamado pelo menu Ajuda)."""
        self._mostrar_tutorial()

    # ---------- Controle de tamanho da interface (Pequeno/Médio/Grande) -----
    #
    # Em vez de tentar adivinhar o tamanho ideal automaticamente (o que dá
    # errado com dois monitores de zoom diferente), o usuário escolhe o
    # tamanho num menu visível, e a escolha é lembrada entre sessões.
    #
    # Os valores são MULTIPLICADORES aplicados ao tamanho ORIGINAL das
    # fontes (1.0 = tamanho de fábrica).
    _TAMANHOS = {
        "auto":    1.00,   # tamanho original do app
        "pequeno": 0.85,
        "medio":   1.15,
        "grande":  1.35,
    }

    def _arquivo_config(self):
        """Caminho do arquivo de configuração (na pasta do usuário)."""
        try:
            base = os.path.expanduser("~")
            return os.path.join(base, ".calculadora_bcb_config.json")
        except Exception:
            return None

    def _carregar_pref_tamanho(self):
        path = self._arquivo_config()
        if path and os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                t = cfg.get("tamanho")
                if t in self._TAMANHOS:
                    return t
            except Exception:
                pass
        return "auto"

    def _ler_config(self):
        path = self._arquivo_config()
        if path and os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return {}

    def _salvar_config(self, chave, valor):
        """Grava uma preferência, mantendo as demais (ex.: tutorial_visto)."""
        path = self._arquivo_config()
        if not path:
            return
        cfg = self._ler_config()
        cfg[chave] = valor
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(cfg, f)
        except Exception:
            pass

    def _verificar_atalho(self):
        """Cria o atalho na Área de Trabalho uma única vez por usuário. Se a
        pessoa apagar, não volta; se já houver um, não duplica."""
        if (os.name != "nt" or not getattr(_sys, "frozen", False)
                or self._ler_config().get("atalho_criado")):
            return
        try:
            exe = os.path.abspath(_sys.executable)
            pastas = _pastas_area_de_trabalho()
            if not _ha_atalho_para(os.path.basename(exe), pastas):
                _criar_atalho(
                    os.path.join(pastas[0], "Calculadora do Cidadão.lnk"), exe)
            self._salvar_config("atalho_criado", True)
        except Exception:
            pass   # sem permissão: o programa segue normalmente

    def _aplicar_tamanho_inicial(self):
        self._tamanho_atual = self._carregar_pref_tamanho()
        if hasattr(self, "tamanho_var"):
            self.tamanho_var.set(self._tamanho_atual)
        # Aplica após a UI estar montada (garante que todos os widgets existem)
        self.after(80, lambda: self._aplicar_tamanho(self._tamanho_atual, salvar=False))

    def _aplicar_tamanho(self, tamanho, salvar=True):
        if tamanho not in self._TAMANHOS:
            tamanho = "auto"
        self._tamanho_atual = tamanho
        _escalar_fontes(self._TAMANHOS[tamanho])
        ttk.Style(self).configure(
            "BCB.Treeview", rowheight=F(9).metrics("linespace") + 11)
        # As páginas recalculam a altura depois que os widgets se ajustam
        self.update_idletasks()
        for ajustar in self._ajustes_pagina:
            ajustar()

        if hasattr(self, "tamanho_var"):
            try:
                self.tamanho_var.set(tamanho)
            except Exception:
                pass
        if salvar:
            self._salvar_config("tamanho", tamanho)

    def _build_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        acao, acao_hover = COLOR_BCB_BLUE_LIGHT, "#094a8c"
        inativo = "#eef1f5"

        self._imgs = []   # o Tk não segura referência às imagens

        def elemento(nome, padrao, *estados, **kw):
            self._imgs += [padrao] + [e[-1] for e in estados]
            opcoes = {"border": 8, "sticky": "nsew", **kw}
            if opcoes["border"]:   # imagem que estica: não impõe tamanho mínimo
                opcoes.update(width=12, height=12, padding=4)
            style.element_create(nome, "image", padrao, *estados, **opcoes)

        style.configure(".", font=F(10), background=COLOR_PANEL,
                        foreground=COLOR_TEXT)
        elemento("Linha.fundo", _imagem(4, 1, [(lambda x, y: -1, COLOR_BORDA)], (600, 0)),
                 border=0)
        style.layout("TSeparator", [("Linha.fundo", {"sticky": "ew"})])

        # Páginas: o Notebook continua cuidando da troca de telas, mas as
        # abas ficam ocultas — quem navega é o menu lateral.
        style.configure("BCB.TNotebook", background=COLOR_BG, borderwidth=0,
                        padding=0, tabmargins=0)
        style.layout("BCB.TNotebook", [])
        style.layout("BCB.TNotebook.Tab", [])
        style.configure("BCB.TFrame", background=COLOR_BG)
        style.configure("Info.TLabel", background=COLOR_BG,
                        foreground=COLOR_SUBTLE, font=F(10), padding=(2, 0),
                        wraplength=1000)

        elemento("Cartao.fundo", _img_caixa(
            COLOR_PANEL, "#a9b7c8", 8, esticar=(600, 300)), border=9)
        style.layout("Cartao.TFrame", [("Cartao.fundo", {"sticky": "nswe"})])
        style.configure("Cartao.TFrame", background=COLOR_BG)

        # Campos
        elemento("Campo.fundo", _img_caixa(COLOR_PANEL, "#8796a9"),
                 ("disabled", _img_caixa(inativo, "#c3ccd8")),
                 ("focus", _img_caixa(COLOR_PANEL, acao, 6, 2)))
        style.layout("TEntry", [("Campo.fundo", {"sticky": "nswe", "children": [
            ("Entry.padding", {"sticky": "nswe", "children": [
                ("Entry.textarea", {"sticky": "nswe"})]})]})])
        style.configure("TEntry", padding=(8, 4), selectbackground=acao,
                        selectforeground="white", insertcolor=COLOR_TEXT)

        def seta(cor):
            return _imagem(20, 16, [(_traco([(4, 6), (8.5, 10.5), (13, 6)], 1.6), cor)])
        elemento("Lista.seta", seta(COLOR_SUBTLE), ("disabled", seta("#b9c2ce")),
                 border=0, sticky="")
        style.layout("TCombobox", [("Campo.fundo", {"sticky": "nswe", "children": [
            ("Lista.seta", {"side": "right", "sticky": ""}),
            ("Combobox.padding", {"sticky": "nswe", "children": [
                ("Combobox.textarea", {"sticky": "nswe"})]})]})])
        style.configure("TCombobox", padding=(8, 4), foreground=COLOR_TEXT)
        style.map("TCombobox",
                  selectbackground=[("readonly", COLOR_PANEL)],
                  selectforeground=[("readonly", COLOR_TEXT)],
                  foreground=[("disabled", COLOR_PLACEHOLDER)])
        self.option_add("*TCombobox.font", F(10))
        for opcao, valor in [("background", COLOR_PANEL), ("foreground", COLOR_TEXT),
                             ("selectBackground", acao), ("selectForeground", "white"),
                             ("font", F(10)), ("borderWidth", 0)]:
            self.option_add(f"*TCombobox*Listbox.{opcao}", valor)

        # Botões
        def botao(estilo, fundo, hover, borda, texto, pad, fonte, base=COLOR_BG):
            el = estilo.split(".")[0] + ".caixa"
            elemento(el, _img_caixa(fundo, borda),
                     ("disabled", _img_caixa(inativo, "#dde2e9")),
                     ("active", _img_caixa(hover, borda)),
                     ("focus", _img_caixa(fundo, COLOR_BCB_BLUE, 6, 2)))
            style.layout(estilo, [(el, {"sticky": "nswe", "children": [
                ("Button.padding", {"sticky": "nswe", "children": [
                    ("Button.label", {"sticky": "nswe"})]})]})])
            style.configure(estilo, background=base, foreground=texto, font=fonte,
                            padding=pad, anchor="center")
            style.map(estilo, foreground=[("disabled", COLOR_PLACEHOLDER)],
                      background=[("active", base)])
        botao("BCB.TButton", acao, acao_hover, None, "white", (18, 6), F(10, "bold"))
        botao("BCBSecondary.TButton", COLOR_PANEL, "#eaf0f7", "#8796a9",
              COLOR_LABEL, (16, 6), F(10))
        botao("BCBSmall.TButton", COLOR_PANEL, "#eaf0f7", "#8796a9",
              COLOR_LABEL, (12, 4), F(9))
        botao("Remover.TButton", "#fdecea", "#f8cfcb", "#e9a19a", COLOR_ERROR,
              (4, 3), F(9), COLOR_PANEL)

        # Ícone "i" que abre e fecha a explicação de um cartão
        def icone_info(fundo, traco):
            return _imagem(20, 20, [
                (_ret(0, 0, 20, 20, 10), acao), (_ret(1.4, 1.4, 18.6, 18.6, 8.6), fundo),
                (_ret(8.9, 4.6, 11.1, 6.8, 1.1), traco),
                (_ret(9, 8.4, 11, 15.4, 0.6), traco)])
        elemento("Info.icone", icone_info(COLOR_PANEL, acao),
                 ("selected", icone_info(acao, "#ffffff")),
                 ("active", icone_info("#dbe7f4", acao)),
                 ("focus", icone_info("#dbe7f4", acao)), border=0, sticky="")
        style.layout("Info.TButton", [("Info.icone", {"sticky": ""})])
        style.configure("Info.TButton", background=COLOR_PANEL)

        # Caixas de seleção e opções
        def caixa(fundo, borda, marca=None):
            camadas = [(_ret(0, 0, 16, 16, 4), borda), (_ret(1, 1, 15, 15, 3), fundo)]
            if marca:
                camadas.append((_traco([(4, 8.2), (7, 11), (12, 5.3)], 1.9), marca))
            return _imagem(23, 16, camadas)

        def bolinha(fundo, borda, marca=None):
            camadas = [(_ret(0, 0, 16, 16, 8), borda), (_ret(1, 1, 15, 15, 7), fundo)]
            if marca:
                camadas.append((_ret(4.5, 4.5, 11.5, 11.5, 3.5), marca))
            return _imagem(23, 16, camadas)

        for tipo, desenho, marcado in [
                ("Checkbutton", caixa, (acao, acao, "#ffffff")),
                ("Radiobutton", bolinha, (COLOR_PANEL, acao, acao))]:
            elemento(tipo + ".marca", desenho(COLOR_PANEL, "#8b97a7"),
                     ("disabled", "selected", desenho(inativo, "#c8d0da", "#98a2b3")),
                     ("disabled", desenho(inativo, "#c8d0da")),
                     ("selected", desenho(*marcado)),
                     ("active", desenho("#eaf0f7", acao)), border=0, sticky="")
            style.layout("T" + tipo, [(tipo + ".padding", {"sticky": "nswe", "children": [
                (tipo + ".marca", {"side": "left", "sticky": ""}),
                (tipo + ".label", {"side": "left", "sticky": ""})]})])
            style.configure("T" + tipo, background=COLOR_PANEL,
                            foreground=COLOR_LABEL, padding=(0, 3))
            style.map("T" + tipo, background=[("active", COLOR_PANEL)],
                      foreground=[("disabled", COLOR_PLACEHOLDER), ("focus", acao)])

        # Menu lateral e seletor de tamanho (opções com cara de botão)
        def opcao_botao(estilo, base, hover, marcado, texto, texto_marcado, pad, fonte):
            el = estilo.split(".")[0] + ".pilula"
            elemento(el, _img_caixa(base), ("selected", _img_caixa(marcado)),
                     ("active", _img_caixa(hover)), ("focus", _img_caixa(hover)))
            style.layout(estilo, [(el, {"sticky": "nswe", "children": [
                ("Radiobutton.padding", {"sticky": "nswe", "children": [
                    ("Radiobutton.label", {"sticky": "w"})]})]})])
            style.configure(estilo, background=base, foreground=texto,
                            padding=pad, font=fonte)
            style.map(estilo, background=[("active", base)],
                      foreground=[("selected", texto_marcado)])
        opcao_botao("Nav.TRadiobutton", COLOR_BCB_BLUE, "#1b4070", acao,
                    "#f1f5fa", "white", (12, 7), F(11, "semi"))
        opcao_botao("Seg.TRadiobutton", COLOR_BG, "#e4e9f0", "#dbe7f4",
                    COLOR_SUBTLE, COLOR_BCB_BLUE, (10, 3), F(9))

        # Barras de rolagem finas, sem setas
        for eixo, sticky, larg, alt, miolo in [
                ("Vertical", "ns", 12, 24, (0, 200)),
                ("Horizontal", "ew", 24, 12, (200, 0))]:
            def polegar(cor):
                return _imagem(larg, alt, [(_ret(3, 3, larg - 3, alt - 3, 3), cor)], miolo)
            el = eixo + ".Rolagem.thumb"
            elemento(el, polegar("#c1c9d4"), ("disabled", _imagem(larg, alt, [])),
                     ("active", polegar("#8b97a7")), border=6)
            for estilo, base in [(eixo + ".TScrollbar", COLOR_PANEL),
                                 ("Pagina." + eixo + ".TScrollbar", COLOR_BG)]:
                style.layout(estilo, [
                    (eixo + ".Scrollbar.trough", {"sticky": sticky, "children": [
                        (el, {"expand": "1", "sticky": "nswe"})]})])
                style.configure(estilo, troughcolor=base, background=base,
                                bordercolor=base, lightcolor=base, darkcolor=base,
                                troughrelief="flat", borderwidth=0)

        style.configure("TProgressbar", background=acao, troughcolor="#dde2e9",
                        bordercolor=COLOR_BG, lightcolor=acao, darkcolor=acao,
                        thickness=8)

        # Tabelas de resultado
        style.configure("BCB.Treeview", background=COLOR_PANEL,
                        fieldbackground=COLOR_PANEL, foreground=COLOR_TEXT,
                        font=F(9), borderwidth=0)
        style.layout("BCB.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        style.map("BCB.Treeview", background=[("selected", "#dbe7f4")],
                  foreground=[("selected", COLOR_BCB_BLUE)])
        style.configure("BCB.Treeview.Heading", background=COLOR_TABLE_HEADER,
                        foreground=COLOR_LABEL, font=F(9, "bold"),
                        padding=(6, 6), relief="flat", borderwidth=0)
        style.map("BCB.Treeview.Heading", background=[("active", "#e0e7f0")])

    # ------- UI principal ------- #
    # Títulos de tela diferentes do nome no menu
    _TITULOS_TELAS = {
        "Lote (várias correções)": "Lote de correções",
        "Patronais Esp./Extraord.": "Patronais Especial e Extraordinária",
    }

    def _build_ui(self):
        icones = [tk.PhotoImage(data=png) for png in _ICONE.values()]
        self._imgs += icones
        marca = icones[1]
        self.iconphoto(True, *icones)

        # Menu lateral
        lateral = tk.Frame(self, bg=COLOR_BCB_BLUE, padx=12, pady=16)
        lateral.pack(side="left", fill="y")
        topo = tk.Frame(lateral, bg=COLOR_BCB_BLUE)
        topo.pack(fill="x", padx=4, pady=(0, 10))
        tk.Label(topo, image=marca, bg=COLOR_BCB_BLUE).pack(side="left", padx=(0, 10))
        nome = tk.Frame(topo, bg=COLOR_BCB_BLUE)
        nome.pack(side="left")
        tk.Label(nome, text="Calculadora do Cidadão", bg=COLOR_BCB_BLUE, fg="white",
                 font=F(12, "semi")).pack(anchor="w")
        tk.Label(nome, text=f"Correção de valores · v{APP_VERSION}",
                 bg=COLOR_BCB_BLUE, fg="#c9d7e7", font=F(9)).pack(anchor="w")

        rodape = tk.Frame(lateral, bg=COLOR_BCB_BLUE)
        rodape.pack(side="bottom", fill="x", padx=4)
        tk.Label(rodape, text="BETA TEST", bg=COLOR_ERROR, fg="white",
                 font=F(9, "bold"), padx=8, pady=1).pack(anchor="w", pady=(0, 6))
        self.clock_var = tk.StringVar()
        tk.Label(rodape, textvariable=self.clock_var, bg=COLOR_BCB_BLUE,
                 fg="#c9d7e7", font=F(9)).pack(anchor="w")

        # Cabeçalho da tela
        outer = tk.Frame(self, bg=COLOR_BG)
        outer.pack(side="left", fill="both", expand=True)
        header = tk.Frame(outer, bg=COLOR_BG)
        header.pack(fill="x", padx=20, pady=(12, 4))
        titulo = tk.Label(header, bg=COLOR_BG, fg=COLOR_BCB_BLUE, font=F(16, "bold"))
        titulo.pack(side="left")
        ttk.Button(header, text="Ver tutorial", style="BCBSmall.TButton",
                   command=self._abrir_tutorial_manual).pack(side="right", padx=(12, 0))

        # Seletor de tamanho da interface (lembrado entre sessões)
        self.tamanho_var = tk.StringVar(value=getattr(self, "_tamanho_atual", "auto"))
        tam_frame = tk.Frame(header, bg=COLOR_BG)
        tam_frame.pack(side="right")
        tk.Label(tam_frame, text="Tamanho:", bg=COLOR_BG, fg=COLOR_SUBTLE,
                 font=F(9)).pack(side="left", padx=(0, 6))
        for rotulo, valor in [("Automático", "auto"), ("Pequeno", "pequeno"),
                              ("Médio", "medio"), ("Grande", "grande")]:
            ttk.Radiobutton(
                tam_frame, text=rotulo, value=valor, style="Seg.TRadiobutton",
                variable=self.tamanho_var,
                command=lambda v=valor: self._aplicar_tamanho(v)).pack(side="left")

        # Rodapé
        tk.Label(
            outer,
            text=("Reprodução não-oficial. Para cálculos oficiais consulte "
                  "www3.bcb.gov.br/CALCIDADAO  ·  Dados via api.bcb.gov.br/dados/serie"),
            bg=COLOR_BG, fg=COLOR_SUBTLE, font=F(9),
        ).pack(side="bottom", pady=(2, 6))

        self.notebook = ttk.Notebook(outer, style="BCB.TNotebook")
        self.notebook.pack(fill="both", expand=True)

        self._ligar_rolagem()
        self._build_indices_tab()
        self._build_selic_tab()
        self._build_lote_tab()
        self._build_demo_tab()
        self._build_pesp_tab()
        self._build_cobranca_tab()
        self._build_atraso_tab()

        # Itens do menu: um por tela do Notebook
        nav_var = tk.IntVar(value=0)
        for i, tela in enumerate(self.notebook.tabs()):
            if i in (0, 3):
                tk.Label(lateral, text="Correção" if i == 0 else "Previdenciário",
                         bg=COLOR_BCB_BLUE, fg="#b9cbe0", font=F(10, "semi")).pack(
                             anchor="w", padx=4, pady=(14, 4))
            ttk.Radiobutton(
                lateral, text=self.notebook.tab(tela, "text"), value=i,
                variable=nav_var, style="Nav.TRadiobutton", cursor="hand2",
                command=lambda t=tela: self.notebook.select(t)).pack(fill="x", pady=1)

        def _tela_mudou(_e=None):
            nav_var.set(self.notebook.index("current"))
            texto = self.notebook.tab("current", "text")
            titulo.config(text=self._TITULOS_TELAS.get(texto, texto))
        self.notebook.bind("<<NotebookTabChanged>>", _tela_mudou)
        _tela_mudou()

    # ----------------------------------------------------------------
    # Helpers visuais
    # ----------------------------------------------------------------
    def _ligar_rolagem(self):
        """Roda do mouse: rola a área sob o ponteiro que ainda tenha o que rolar."""
        # Sem isto, rolar a página com o ponteiro sobre uma lista (ex.: Índice)
        # trocaria a opção escolhida sem o usuário perceber.
        self.unbind_class("TCombobox", "<MouseWheel>")

        def _rolar(e):
            w = e.widget
            while isinstance(w, tk.Misc) and not isinstance(w, tk.Tk):
                if (isinstance(w, (ttk.Treeview, tk.Text))
                        and tuple(w.yview()) != (0.0, 1.0)):
                    return   # já têm rolagem própria
                if isinstance(w, tk.Canvas) and tuple(w.yview()) != (0.0, 1.0):
                    w.yview_scroll(int(-1 * (e.delta / 120)), "units")
                    return
                if isinstance(w, tk.Toplevel):
                    return
                w = w.master
        self.bind_all("<MouseWheel>", _rolar)

    def _pagina(self, parent, preencher=False):
        """Área rolável que ocupa a tela inteira. Com preencher=True o conteúdo
        estica até o fim da janela quando sobra espaço (tabelas de resultado)."""
        canvas = tk.Canvas(parent, bg=COLOR_BG, highlightthickness=0)
        vsb = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview,
                            style="Pagina.Vertical.TScrollbar")
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        pag = tk.Frame(canvas, bg=COLOR_BG, padx=20, pady=6)
        item = canvas.create_window((0, 0), window=pag, anchor="nw")

        def _ajustar(_e=None):
            larg, alt = canvas.winfo_width(), pag.winfo_reqheight()
            if preencher:
                alt = max(alt, canvas.winfo_height())
                canvas.itemconfig(item, height=alt)
            canvas.itemconfig(item, width=larg)
            canvas.configure(scrollregion=(0, 0, larg, alt))
        canvas.bind("<Configure>", _ajustar)
        pag.bind("<Configure>", _ajustar)
        self._ajustes_pagina = getattr(self, "_ajustes_pagina", [])
        self._ajustes_pagina.append(_ajustar)
        pag._canvas = canvas
        return pag

    def _lado_a_lado(self, colunas, cartao, resultado):
        """Resultado à direita do formulário; em janela estreita, abaixo dele."""
        def _dispor(_e=None):
            if colunas.winfo_width() >= cartao.winfo_reqwidth() + 420:
                resultado.grid(row=0, column=1, columnspan=1, sticky="new",
                               padx=(16, 0), pady=0)
            else:
                resultado.grid(row=1, column=0, columnspan=2, sticky="new",
                               padx=0, pady=(12, 0))
        colunas.bind("<Configure>", _dispor)
        cartao.bind("<Configure>", _dispor)

    def _mostrar_resultado(self, frame):
        """Rola a página até o resultado, se ele não estiver todo visível."""
        self.update_idletasks()
        pag = frame
        while not hasattr(pag, "_canvas"):
            pag = pag.master
        canvas = pag._canvas
        topo = frame.winfo_rooty() - pag.winfo_rooty()
        fim = topo + frame.winfo_height()
        if fim > canvas.canvasy(0) + canvas.winfo_height():
            canvas.yview_moveto(max(topo - 8, 0) / max(pag.winfo_height(), 1))

    def _clear_frame(self, frame):
        for w in frame.winfo_children():
            w.destroy()

    def _show_loading(self, frame, msg="Consultando dados do Banco Central..."):
        self._clear_frame(frame)
        box = _cartao(frame)
        box.pack(fill="x")
        self._loading_label = tk.Label(box, text="" + msg, bg=COLOR_PANEL,
                                       fg=COLOR_SUBTLE, font=F(10), pady=8)
        self._loading_label.pack()

    def _update_loading(self, frame, msg):
        try:
            self._loading_label.config(text="" + msg)
        except (AttributeError, tk.TclError):
            pass

    def _show_error(self, frame, msg):
        self._clear_frame(frame)
        box = tk.Frame(frame, bg="#fdecea", highlightbackground=COLOR_ERROR,
                      highlightthickness=1)
        box.pack(fill="x")
        tk.Label(box, text="⚠  " + msg, bg="#fdecea", fg="#8a1f1c",
                font=F(10), wraplength=900, justify="left",
                padx=12, pady=10).pack(anchor="w")

    def _show_result_simple(self, frame, title, rows, highlight_row=None):
        self._clear_frame(frame)
        box = _cartao(frame, title)
        box.pack(fill="x")

        table = tk.Frame(box, bg=COLOR_RESULT_BG)
        table.pack(fill="x")
        table.columnconfigure(1, weight=1)

        for i, (label, value) in enumerate(rows):
            is_highlight = (highlight_row == i)
            row_bg = "#eaf5ee" if is_highlight else COLOR_RESULT_BG
            lbl_fg = COLOR_LABEL if is_highlight else COLOR_SUBTLE
            val_fg = COLOR_RESULT_OK if is_highlight else COLOR_TEXT
            val_font = F(16, "bold") if is_highlight else F(10, "bold")
            pady = 8 if is_highlight else 4

            tk.Label(table, text=label, bg=row_bg, fg=lbl_fg,
                    font=F(10), anchor="w", padx=10, pady=pady).grid(
                row=2 * i, column=0, sticky="nsew")
            tk.Label(table, text=value, bg=row_bg, fg=val_fg,
                    font=val_font, anchor="e", padx=10, pady=pady).grid(
                row=2 * i, column=1, sticky="nsew")
            if i < len(rows) - 1:
                tk.Frame(table, bg="#e8ecf1", height=1).grid(
                    row=2 * i + 1, column=0, columnspan=2, sticky="ew")
        self._mostrar_resultado(frame)

    def _field_label(self, parent, row, text, required=False, hint=None, col=0):
        cell = tk.Frame(parent, bg=COLOR_PANEL)
        cell.grid(row=row, column=col, sticky="w", padx=(0, 12), pady=6)
        line = tk.Frame(cell, bg=COLOR_PANEL)
        line.pack(anchor="w")
        if required:
            tk.Label(line, text="* ", bg=COLOR_PANEL, fg=COLOR_ERROR,
                    font=F(10, "bold")).pack(side="left")
        tk.Label(line, text=text, bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).pack(side="left")
        if hint:
            tk.Label(cell, text=hint, bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                    font=F(9)).pack(anchor="w")

    def _build_processo_section(self, parent, scope, collapsible=False, start_open=True):
        """Seção 'Dados do Processo (cabeçalho do relatório)'.

        Escopo 'lote' (collapsible=False): os 8 campos ficam inline.
        Escopo 'demo' (collapsible=True): os campos foram movidos para uma
        JANELA (popup) acionada por botão — assim NÃO ocupam espaço vertical
        na aba e a tabela de Resultado nunca encolhe."""
        if not hasattr(self, "_processo_entries"):
            self._processo_entries = {}
        if not hasattr(self, "_processo_data"):
            self._processo_data = {}
        if not hasattr(self, "_processo_status_lbls"):
            self._processo_status_lbls = {}

        campos = [
            (0, 0, "Servidor(a):",          "servidor",            26),
            (0, 2, "Registro Funcional:",   "registro_funcional",  16),
            (0, 4, "Data de Nascimento:",   "data_nascimento",     14),
            (1, 0, "RG:",                   "rg",                  20),
            (1, 2, "CPF:",                  "cpf",                 16),
            (2, 0, "Órgão de Origem:",      "orgao_origem",        26),
            (2, 2, "Órgão Cessionário:",    "orgao_cessionario",   20),
            (3, 0, "Período de Licença:",   "periodo_afastamento", 22),
            (3, 2, "Processo SEI nº:",      "processo_sei",        20),
        ]

        frame = _cartao(parent, "Dados do Processo (cabeçalho do relatório)")
        frame.pack(fill="both", expand=True, pady=(0, 10))

        def _build_fields(container):
            tk.Label(
                container,
                text="Estes campos são opcionais. Quando preenchidos, aparecem "
                "como cabeçalho no Excel e PDF exportados desta aba.",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9),
                wraplength=620, justify="left", anchor="w"
            ).pack(fill="x", padx=8, pady=(4, 6))
            inner = tk.Frame(container, bg=COLOR_PANEL)
            inner.pack(fill="x", padx=8, pady=(0, 8))
            inner.columnconfigure(1, weight=2)
            inner.columnconfigure(3, weight=1)
            inner.columnconfigure(5, weight=1)
            ents = {}
            for linha, col, label, chave, width in campos:
                tk.Label(inner, text=label, bg=COLOR_PANEL, fg=COLOR_LABEL,
                        font=F(10), anchor="e").grid(
                    row=linha, column=col, sticky="e", padx=(2, 4), pady=3)
                e = _entry_make(inner, width=width, placeholder="")
                e.grid(row=linha, column=col + 1, sticky="we", padx=2, pady=3)
                ents[chave] = e
            return ents

        if collapsible:
            # ---- escopo demo: campos vão para um POPUP ----
            self._processo_data.setdefault(scope, {c[3]: "" for c in campos})

            def _atualizar_status():
                lbl = self._processo_status_lbls.get(scope)
                if not lbl:
                    return
                preenchidos = any((v or "").strip()
                                  for v in self._processo_data[scope].values())
                if preenchidos:
                    nome = (self._processo_data[scope].get("servidor") or "").strip()
                    txt = "✓ dados preenchidos" + (f" — {nome}" if nome else "")
                    lbl.config(text=txt, fg=COLOR_VERDE)
                else:
                    lbl.config(text="(nenhum dado preenchido)", fg=COLOR_SUBTLE)

            def _abrir_dialog():
                win = tk.Toplevel(self)
                win.title("Dados do Processo — cabeçalho do relatório")
                win.configure(bg=COLOR_PANEL)
                win.transient(self)
                wrap = tk.Frame(win, bg=COLOR_PANEL)
                wrap.pack(fill="both", expand=True, padx=12, pady=12)
                ents = _build_fields(wrap)
                for chave, e in ents.items():
                    _entry_set(e, self._processo_data[scope].get(chave, ""))

                def _salvar_fechar():
                    for chave, e in ents.items():
                        self._processo_data[scope][chave] = _entry_value(e).strip()
                    _atualizar_status()
                    win.destroy()

                btnbar = tk.Frame(win, bg=COLOR_PANEL)
                btnbar.pack(fill="x", padx=12, pady=(0, 12))
                ttk.Button(btnbar, text="Salvar e fechar", style="BCB.TButton",
                           command=_salvar_fechar).pack(side="right")
                ttk.Button(btnbar, text="Cancelar", style="BCBSmall.TButton",
                           command=win.destroy).pack(side="right", padx=(0, 6))
                win.protocol("WM_DELETE_WINDOW", _salvar_fechar)
                win.update_idletasks()
                try:
                    x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
                    y = self.winfo_rooty() + 90
                    win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
                except Exception:
                    pass
                win.grab_set()
                win.focus_set()

            btnrow = tk.Frame(frame, bg=COLOR_PANEL)
            btnrow.pack(fill="x")
            ttk.Button(
                btnrow,
                text="Preencher dados do processo…",
                style="BCBSmall.TButton", command=_abrir_dialog
            ).pack(side="left")
            lbl = tk.Label(btnrow, text="(nenhum dado preenchido)",
                           bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9))
            lbl.pack(side="left", padx=10)
            self._processo_status_lbls[scope] = lbl
        else:
            # ---- escopo lote: inline, como antes ----
            self._processo_entries[scope] = _build_fields(frame)

        return frame

    def _coletar_dados_processo(self, scope):
        """Retorna dict com os 8 campos preenchidos para o scope. Se todos
        estiverem vazios, retorna None (assim a exportação omite o cabeçalho)."""
        data = getattr(self, "_processo_data", {}).get(scope)
        if data is not None:
            dados = {k: (v or "").strip() for k, v in data.items()}
            return dados if any(dados.values()) else None
        ents = getattr(self, "_processo_entries", {}).get(scope)
        if not ents:
            return None
        dados = {chave: _entry_value(e).strip() for chave, e in ents.items()}
        if not any(dados.values()):
            return None
        return dados

    # ----------------------------------------------------------------
    # Tab: Índices (correção simples por mês)
    # ----------------------------------------------------------------
    def _build_indices_tab(self):
        tab_outer = ttk.Frame(self.notebook, style="BCB.TFrame")
        self.notebook.add(tab_outer, text="Índices de preços")
        tab = self._pagina(tab_outer)

        ttk.Label(tab, text="Os campos com  *  são de preenchimento obrigatório.",
                 style="Info.TLabel").pack(fill="x", pady=(0, 12))

        # Formulário à esquerda, resultado à direita
        colunas = tk.Frame(tab, bg=COLOR_BG)
        colunas.pack(fill="x")
        colunas.columnconfigure(1, weight=1)
        cartao = _cartao(colunas, "Correção de valor por índices de preços")
        cartao.grid(row=0, column=0, sticky="nw")

        form = tk.Frame(cartao, bg=COLOR_PANEL)
        form.pack(fill="x")
        form.columnconfigure(1, weight=1)

        self._field_label(form, 0, "Selecione o índice", required=True)
        opts = [
            ("IGP-M (FGV) — a partir de 06/1989", "IGP-M"),
            ("IGP-DI (FGV) — a partir de 02/1944", "IGP-DI"),
            ("INPC (IBGE) — a partir de 04/1979", "INPC"),
            ("IPCA (IBGE) — a partir de 01/1980", "IPCA"),
            ("IPCA-E (IBGE) — a partir de 01/1992", "IPCA-E"),
            ("IPC-BRASIL (FGV) — a partir de 01/1990", "IPC-BR"),
            ("IPC-SP (FIPE) — a partir de 11/1942", "IPC-SP"),
        ]
        self._indice_map = {label: key for label, key in opts}
        self.cb_indice = ttk.Combobox(form, values=[label for label, _ in opts],
                                      state="readonly", width=42)
        self.cb_indice.current(3)
        self.cb_indice.grid(row=0, column=1, sticky="w", padx=8, pady=6)

        self._field_label(form, 1, "Data inicial (MM/AAAA)", required=True,
                         hint="(inclui o mês inicial)")
        self.e_idx_di = _entry_make(form, width=12, placeholder="MM/AAAA")
        self.e_idx_di.grid(row=1, column=1, sticky="w", padx=8, pady=6)
        _mask_month_year(self.e_idx_di)

        self._field_label(form, 2, "Data final (MM/AAAA)", required=True)
        self.e_idx_df = _entry_make(form, width=12, placeholder="MM/AAAA")
        self.e_idx_df.grid(row=2, column=1, sticky="w", padx=8, pady=6)
        _mask_month_year(self.e_idx_df)

        self._field_label(form, 3, "Valor a ser corrigido")
        self.e_idx_valor = _entry_make(form, width=18, placeholder="0,00")
        self.e_idx_valor.grid(row=3, column=1, sticky="w", padx=8, pady=6)
        _bind_valor_format(self.e_idx_valor)

        btn_bar = tk.Frame(cartao, bg=COLOR_PANEL)
        btn_bar.pack(fill="x", pady=(14, 0))
        self.btn_idx = ttk.Button(btn_bar, text="Corrigir valor",
                                  style="BCB.TButton",
                                  command=self._on_calc_indice)
        self.btn_idx.pack(side="left", padx=(0, 6))
        ttk.Button(btn_bar, text="Limpar", style="BCBSecondary.TButton",
                  command=self._on_clear_indice).pack(side="left")

        self.idx_result_frame = tk.Frame(colunas, bg=COLOR_BG)
        self._lado_a_lado(colunas, cartao, self.idx_result_frame)

        # Enter
        for w in (self.e_idx_di, self.e_idx_df, self.e_idx_valor):
            w.bind("<Return>", lambda _e: self._on_calc_indice())

    def _on_calc_indice(self):
        di = _entry_value(self.e_idx_di).strip()
        df = _entry_value(self.e_idx_df).strip()
        v_raw = _entry_value(self.e_idx_valor).strip()
        indice_key = self._indice_map.get(self.cb_indice.get(), "IPCA")

        ini = parse_month_year(di)
        fim = parse_month_year(df)
        if not ini:
            return self._show_error(self.idx_result_frame, "Data inicial inválida. Use MM/AAAA.")
        if not fim:
            return self._show_error(self.idx_result_frame, "Data final inválida. Use MM/AAAA.")
        try:
            valor = parse_valor_br(v_raw) if v_raw else None
        except ValueError:
            return self._show_error(self.idx_result_frame,
                                   "Valor inválido. Use formato 1.234,56.")

        self.btn_idx.config(state="disabled")
        self._show_loading(self.idx_result_frame)

        # Limpar cache da API pra forçar nova consulta
        limpar_cache_api()

        def worker():
            try:
                res = calcular_indice(indice_key, ini, fim, valor)
                self.after(0, lambda: self._render_indice_result(res))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: self._show_error(self.idx_result_frame, err))
            finally:
                self.after(0, lambda: self.btn_idx.config(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _render_indice_result(self, res):
        rows = [
            ("Período:", res["periodo"]),
            ("Meses incluídos no cálculo:", str(res["meses"])),
            ("Índice de correção no período:", fmt_fator(res["fator"])),
            ("Variação acumulada no período:", fmt_percent(res["variacao"]) + " %"),
        ]
        highlight = None
        if res["valor_informado"] is not None:
            rows.append(("Valor informado:", "R$ " + fmt_brl(res["valor_informado"])))
            rows.append(("Valor corrigido:", "R$ " + fmt_brl(res["valor_corrigido"])))
            highlight = len(rows) - 1
        self._show_result_simple(
            self.idx_result_frame,
            f"Resultado da correção pelo {res['indice_nome']}",
            rows, highlight_row=highlight)

    def _on_clear_indice(self):
        for e, ph in [(self.e_idx_di, "MM/AAAA"),
                     (self.e_idx_df, "MM/AAAA"),
                     (self.e_idx_valor, "0,00")]:
            _entry_set(e, "")
        self._clear_frame(self.idx_result_frame)

    # ----------------------------------------------------------------
    # Tab: Selic
    # ----------------------------------------------------------------
    def _build_selic_tab(self):
        tab_outer = ttk.Frame(self.notebook, style="BCB.TFrame")
        self.notebook.add(tab_outer, text="Selic")
        tab = self._pagina(tab_outer)

        ttk.Label(tab,
                 text=("Obs.: Para a Selic, períodos a partir de 04/06/1986. "
                       "Campos com  *  são obrigatórios."),
                 style="Info.TLabel").pack(fill="x", pady=(0, 12))

        # Formulário à esquerda, resultado à direita
        colunas = tk.Frame(tab, bg=COLOR_BG)
        colunas.pack(fill="x")
        colunas.columnconfigure(1, weight=1)
        cartao = _cartao(colunas, "Correção de valor pela taxa Selic")
        cartao.grid(row=0, column=0, sticky="nw")

        form = tk.Frame(cartao, bg=COLOR_PANEL)
        form.pack(fill="x")
        form.columnconfigure(1, weight=1)

        self._field_label(form, 0, "Data inicial (DD/MM/AAAA)", required=True)
        self.e_sel_di = _entry_make(form, width=14, placeholder="DD/MM/AAAA")
        self.e_sel_di.grid(row=0, column=1, sticky="w", padx=8, pady=6)
        _mask_full_date(self.e_sel_di)

        self._field_label(form, 1, "Data final (DD/MM/AAAA)", required=True)
        self.e_sel_df = _entry_make(form, width=14, placeholder="DD/MM/AAAA")
        self.e_sel_df.grid(row=1, column=1, sticky="w", padx=8, pady=6)
        _mask_full_date(self.e_sel_df)

        self._field_label(form, 2, "Valor a ser corrigido")
        self.e_sel_valor = _entry_make(form, width=18, placeholder="0,00")
        self.e_sel_valor.grid(row=2, column=1, sticky="w", padx=8, pady=6)
        _bind_valor_format(self.e_sel_valor)

        btn_bar = tk.Frame(cartao, bg=COLOR_PANEL)
        btn_bar.pack(fill="x", pady=(14, 0))
        self.btn_sel = ttk.Button(btn_bar, text="Corrigir valor",
                                  style="BCB.TButton",
                                  command=self._on_calc_selic)
        self.btn_sel.pack(side="left", padx=(0, 6))
        ttk.Button(btn_bar, text="Limpar", style="BCBSecondary.TButton",
                  command=self._on_clear_selic).pack(side="left")

        self.sel_result_frame = tk.Frame(colunas, bg=COLOR_BG)
        self._lado_a_lado(colunas, cartao, self.sel_result_frame)

        for w in (self.e_sel_di, self.e_sel_df, self.e_sel_valor):
            w.bind("<Return>", lambda _e: self._on_calc_selic())

    def _on_calc_selic(self):
        di = _entry_value(self.e_sel_di).strip()
        df = _entry_value(self.e_sel_df).strip()
        v_raw = _entry_value(self.e_sel_valor).strip()
        ini = parse_date_br(di)
        fim = parse_date_br(df)
        if not ini:
            return self._show_error(self.sel_result_frame, "Data inicial inválida. Use DD/MM/AAAA.")
        if not fim:
            return self._show_error(self.sel_result_frame, "Data final inválida. Use DD/MM/AAAA.")
        try:
            valor = parse_valor_br(v_raw) if v_raw else None
        except ValueError:
            return self._show_error(self.sel_result_frame, "Valor inválido.")

        self.btn_sel.config(state="disabled")
        self._show_loading(self.sel_result_frame, "Consultando série Selic diária no BCB...")

        # Limpar cache da API pra forçar nova consulta
        limpar_cache_api()

        def worker():
            try:
                res = calcular_selic(ini, fim, valor)
                self.after(0, lambda: self._render_selic_result(res))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: self._show_error(self.sel_result_frame, err))
            finally:
                self.after(0, lambda: self.btn_sel.config(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _render_selic_result(self, res):
        rows = [
            ("Período:", res["periodo"]),
            ("Dias úteis considerados:", str(res["meses"])),
            ("Fator acumulado:", fmt_fator(res["fator"])),
            ("Variação acumulada:", fmt_percent(res["variacao"]) + " %"),
        ]
        highlight = None
        if res["valor_informado"] is not None:
            rows.append(("Valor informado:", "R$ " + fmt_brl(res["valor_informado"])))
            rows.append(("Valor corrigido:", "R$ " + fmt_brl(res["valor_corrigido"])))
            highlight = len(rows) - 1
        self._show_result_simple(
            self.sel_result_frame,
            "Resultado da correção pela Taxa Selic",
            rows, highlight_row=highlight)

    def _on_clear_selic(self):
        for e, ph in [(self.e_sel_di, "DD/MM/AAAA"),
                     (self.e_sel_df, "DD/MM/AAAA"),
                     (self.e_sel_valor, "0,00")]:
            _entry_set(e, "")
        self._clear_frame(self.sel_result_frame)

    # ----------------------------------------------------------------
    # Tab: Clock
    # ----------------------------------------------------------------
    def _update_clock(self):
        now = datetime.now()
        weekdays = ["Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom"]
        meses_abrev = ["jan", "fev", "mar", "abr", "mai", "jun",
                       "jul", "ago", "set", "out", "nov", "dez"]
        self.clock_var.set(
            f"{weekdays[now.weekday()]} {now.day:02d} {meses_abrev[now.month-1]} "
            f"{now.year}  {now.strftime('%H:%M:%S')}"
        )
        self.after(1000, self._update_clock)

    # ================================================================
    # Tab: Lote Simples
    # ================================================================
    def _build_lote_tab(self):
        tab_outer = ttk.Frame(self.notebook, style="BCB.TFrame")
        self.notebook.add(tab_outer, text="Lote (várias correções)")
        tab = self._pagina(tab_outer, preencher=True)

        ttk.Label(
            tab,
            text=("Calcula várias correções de uma só vez. Para Selic, usa o "
                  "primeiro dia do mês inicial até o último dia do mês final."),
            style="Info.TLabel"
        ).pack(fill="x", pady=(0, 8))

        # Barra de botões superior
        top_bar = tk.Frame(tab, bg=COLOR_BG)
        top_bar.pack(fill="x", pady=(0, 10))

        ttk.Button(top_bar, text="+ Adicionar linha",
                  style="BCBSmall.TButton",
                  command=self._lote_add_row).pack(side="left", padx=(0, 4))
        ttk.Button(top_bar, text="Importar CSV…",
                  style="BCBSmall.TButton",
                  command=lambda: self._lote_import("csv")).pack(side="left", padx=2)
        if HAS_XLSX:
            ttk.Button(top_bar, text="Importar XLSX…",
                      style="BCBSmall.TButton",
                      command=lambda: self._lote_import("xlsx")).pack(side="left", padx=2)
        ttk.Button(top_bar, text="Limpar tudo",
                  style="BCBSmall.TButton",
                  command=self._lote_clear).pack(side="left", padx=(8, 2))

        self.btn_lote_calc = ttk.Button(top_bar, text="Calcular tudo",
                                        style="BCB.TButton",
                                        command=self._lote_calc)
        self.btn_lote_calc.pack(side="right", padx=2)

        # Seção: Dados do Processo (cabeçalho do relatório)
        self._build_processo_section(tab, scope="lote")

        # Área scrollável com as linhas
        list_frame = _cartao(tab, "Linhas a calcular")
        list_frame.pack(fill="x", pady=(0, 10))

        # cabeçalho da tabela
        self.lote_cab = _Cabecalho(
            list_frame, ["#", "Descrição", "Índice", "Data inicial", "Data final",
                         "Valor (opcional)"], [2, 18, 10, 12, 12, 14])
        self.lote_cab.pack(fill="x")

        # canvas scrollável
        canvas_frame = tk.Frame(list_frame, bg=COLOR_PANEL)
        canvas_frame.pack(fill="x")

        self.lote_canvas = tk.Canvas(canvas_frame, bg=COLOR_PANEL,
                                    height=180, highlightthickness=0)
        self.lote_canvas.pack(side="left", fill="x", expand=True)
        vsb = ttk.Scrollbar(canvas_frame, orient="vertical",
                           command=self.lote_canvas.yview)
        vsb.pack(side="right", fill="y")
        self.lote_canvas.configure(yscrollcommand=vsb.set)

        self.lote_rows_frame = tk.Frame(self.lote_canvas, bg=COLOR_PANEL)
        self.lote_canvas.create_window((0, 0), window=self.lote_rows_frame,
                                       anchor="nw")
        self.lote_rows_frame.bind(
            "<Configure>",
            lambda e: self.lote_canvas.configure(scrollregion=self.lote_canvas.bbox("all"))
        )

        self.lote_rows = []  # list of dicts {desc, indice, di, df, val, btn_rm, frame}

        # Adiciona 3 linhas de exemplo
        for _ in range(3):
            self._lote_add_row()

        # Resultado
        result_frame = _cartao(tab, "Resultados")
        result_frame.pack(fill="both", expand=True, pady=(4, 0))

        toolbar = tk.Frame(result_frame, bg=COLOR_PANEL)
        toolbar.pack(fill="x", pady=(0, 8))

        self.lbl_lote_status = tk.Label(toolbar, text="",
                                        bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                                        font=F(9))
        self.lbl_lote_status.pack(side="bottom", anchor="w", pady=(6, 0))

        ttk.Button(toolbar, text="Exportar CSV…", style="BCBSmall.TButton",
                  command=lambda: self._lote_export("csv")).pack(side="right", padx=2)
        if HAS_XLSX:
            ttk.Button(toolbar, text="Exportar XLSX…", style="BCBSmall.TButton",
                      command=lambda: self._lote_export("xlsx")).pack(side="right", padx=2)
        if HAS_PDF:
            ttk.Button(toolbar, text="Exportar PDF…", style="BCBSmall.TButton",
                      command=lambda: self._lote_export("pdf")).pack(side="right", padx=2)
        tv_frame = tk.Frame(result_frame, bg=COLOR_PANEL)
        tv_frame.pack(fill="both", expand=True)

        columns = ("desc", "indice", "periodo", "qtd", "fator",
                   "var", "valor_in", "valor_out", "status")
        self.lote_tree = ttk.Treeview(tv_frame, columns=columns,
                                      show="headings", style="BCB.Treeview",
                                      height=8)
        headings = {
            "desc": "Descrição", "indice": "Índice", "periodo": "Período",
            "qtd": "Meses/Dias", "fator": "Fator", "var": "Variação %",
            "valor_in": "Valor Informado", "valor_out": "Valor Corrigido",
            "status": "Status",
        }
        widths = {"desc": 160, "indice": 90, "periodo": 130, "qtd": 70,
                 "fator": 100, "var": 90, "valor_in": 110,
                 "valor_out": 130, "status": 90}
        for c in columns:
            self.lote_tree.heading(c, text=headings[c])
            self.lote_tree.column(c, width=widths[c],
                                  anchor="e" if c not in ("desc", "indice", "status") else "w")

        vsb2 = ttk.Scrollbar(tv_frame, orient="vertical",
                            command=self.lote_tree.yview)
        self.lote_tree.configure(yscrollcommand=vsb2.set)
        self.lote_tree.pack(side="left", fill="both", expand=True)
        vsb2.pack(side="right", fill="y")

        self.lote_tree.tag_configure("ok", foreground=COLOR_BCB_BLUE)
        self.lote_tree.tag_configure("err", background="#fdecea",
                                    foreground="#8a1f1c")
        self.lote_tree.tag_configure("highlight", font=F(9, "bold"))

        self.lote_resultados = []

    def _lote_add_row(self, descricao="", indice="IPCA", di="", df="", valor=""):
        rowf = tk.Frame(self.lote_rows_frame, bg=COLOR_PANEL)
        rowf.pack(fill="x", pady=2)

        num = len(self.lote_rows) + 1
        lbl = tk.Label(rowf, text=str(num), bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                      font=F(9), width=4)
        lbl.pack(side="left", padx=2)

        e_desc = _entry_make(rowf, width=18, placeholder="(opcional)")
        e_desc.pack(side="left", padx=3)
        if descricao:
            _entry_set(e_desc, descricao)

        cb_idx = ttk.Combobox(rowf, values=list(INDICES.keys()),
                             state="readonly", width=10)
        cb_idx.set(indice if indice in INDICES else "IPCA")
        cb_idx.pack(side="left", padx=3)

        e_di = _entry_make(rowf, width=12, placeholder="MM/AAAA")
        e_di.pack(side="left", padx=3)
        _mask_month_year(e_di)
        if di:
            _entry_set(e_di, di)

        e_df = _entry_make(rowf, width=12, placeholder="MM/AAAA")
        e_df.pack(side="left", padx=3)
        _mask_month_year(e_df)
        if df:
            _entry_set(e_df, df)

        e_val = _entry_make(rowf, width=14, placeholder="0,00")
        e_val.pack(side="left", padx=3)
        _bind_valor_format(e_val)
        if valor:
            _entry_set(e_val, valor)

        row_data = {
            "frame": rowf, "lbl": lbl,
            "desc": e_desc, "indice": cb_idx,
            "di": e_di, "df": e_df, "val": e_val,
        }

        btn_rm = _botao_remover(rowf, lambda r=row_data: self._lote_remove_row(r))
        btn_rm.pack(side="left", padx=4)
        row_data["btn_rm"] = btn_rm

        self.lote_rows.append(row_data)
        self.lote_cab.alinhar([lbl, e_desc, cb_idx, e_di, e_df, e_val])

    def _lote_remove_row(self, row_data):
        row_data["frame"].destroy()
        self.lote_rows.remove(row_data)
        # renumerar
        for i, r in enumerate(self.lote_rows, start=1):
            r["lbl"].config(text=str(i))

    def _lote_clear(self):
        if not messagebox.askyesno("Limpar", "Remover todas as linhas?"):
            return
        for r in list(self.lote_rows):
            r["frame"].destroy()
        self.lote_rows.clear()
        for item in self.lote_tree.get_children():
            self.lote_tree.delete(item)
        self.lote_resultados = []
        self.lbl_lote_status.config(text="")

    def _lote_import(self, fmt):
        if fmt == "csv":
            path = filedialog.askopenfilename(
                title="Importar CSV",
                filetypes=[("CSV", "*.csv"), ("Todos", "*.*")],
            )
        else:
            path = filedialog.askopenfilename(
                title="Importar XLSX",
                filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")],
            )
        if not path:
            return
        try:
            if fmt == "csv":
                linhas = importar_csv_lote(path)
            else:
                linhas = importar_xlsx_lote(path)
        except Exception as e:
            messagebox.showerror("Erro ao importar", str(e))
            return

        if not linhas:
            messagebox.showwarning(
                "Importação",
                "Nenhuma linha encontrada. Verifique se o arquivo tem cabeçalho "
                "com colunas tipo: Descrição, Índice, Data Inicial, Data Final, Valor.")
            return

        # limpar linhas atuais
        for r in list(self.lote_rows):
            r["frame"].destroy()
        self.lote_rows.clear()

        for linha in linhas:
            self._lote_add_row(
                descricao=linha.get("descricao", ""),
                indice=linha.get("indice", "IPCA"),
                di=linha.get("data_ini", ""),
                df=linha.get("data_fim", ""),
                valor=linha.get("valor", ""),
            )
        self.lbl_lote_status.config(
            text=f"✓ {len(linhas)} linha(s) importada(s) de {os.path.basename(path)}")

    def _lote_export(self, fmt):
        if not self.lote_resultados:
            messagebox.showwarning("Exportar", "Calcule os resultados primeiro.")
            return
        if fmt == "csv":
            path = filedialog.asksaveasfilename(
                title="Salvar CSV", defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                initialfile="lote-correcoes.csv",
            )
        elif fmt == "xlsx":
            path = filedialog.asksaveasfilename(
                title="Salvar XLSX", defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                initialfile="lote-correcoes.xlsx",
            )
        elif fmt == "pdf":
            path = filedialog.asksaveasfilename(
                title="Salvar PDF", defaultextension=".pdf",
                filetypes=[("PDF", "*.pdf")],
                initialfile="lote-correcoes.pdf",
            )
        else:
            return
        if not path:
            return
        try:
            dp = self._coletar_dados_processo("lote")
            if fmt == "csv":
                exportar_csv_lote(path, self.lote_resultados)
            elif fmt == "xlsx":
                exportar_xlsx_lote(path, self.lote_resultados, dados_processo=dp)
            elif fmt == "pdf":
                exportar_pdf_lote(path, self.lote_resultados, dados_processo=dp)
            messagebox.showinfo("Exportar",
                              f"Arquivo salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro ao exportar", str(e))

    def _lote_calc(self):
        # Validar e coletar linhas
        linhas_input = []
        for i, r in enumerate(self.lote_rows, start=1):
            desc = _entry_value(r["desc"]).strip()
            idx_key = r["indice"].get()
            di = _entry_value(r["di"]).strip()
            df = _entry_value(r["df"]).strip()
            val_raw = _entry_value(r["val"]).strip()

            # ignorar linhas totalmente vazias
            if not any([desc, di, df, val_raw]):
                continue

            ini = parse_month_year(di)
            fim = parse_month_year(df)
            if not ini or not fim:
                messagebox.showerror(
                    "Validação",
                    f"Linha {i}: data inválida. Use MM/AAAA.")
                return
            try:
                valor = parse_valor_br(val_raw) if val_raw else None
            except ValueError:
                messagebox.showerror(
                    "Validação", f"Linha {i}: valor inválido.")
                return

            linhas_input.append({
                "descricao": desc, "indice_key": idx_key,
                "mes_ini": ini[0], "ano_ini": ini[1],
                "mes_fim": fim[0], "ano_fim": fim[1],
                "valor": valor,
            })

        if not linhas_input:
            messagebox.showwarning("Lote", "Nenhuma linha preenchida para calcular.")
            return

        self.btn_lote_calc.config(state="disabled")
        self.lbl_lote_status.config(text="Calculando...")
        for item in self.lote_tree.get_children():
            self.lote_tree.delete(item)

        # Limpar cache da API pra forçar nova consulta
        limpar_cache_api()

        def progress(msg):
            self.after(0, lambda: self.lbl_lote_status.config(text=msg))

        def worker():
            try:
                resultados = calcular_lote(linhas_input, progress_cb=progress)
                self.after(0, lambda: self._render_lote_results(resultados))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: messagebox.showerror("Erro no cálculo", err))
            finally:
                self.after(0, lambda: self.btn_lote_calc.config(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _render_lote_results(self, resultados):
        self.lote_resultados = resultados
        for item in self.lote_tree.get_children():
            self.lote_tree.delete(item)

        total_corrigido = Decimal("0")
        ok_count = 0
        err_count = 0
        for r in resultados:
            if r["ok"]:
                ok_count += 1
                if r.get("valor_corrigido"):
                    total_corrigido += r["valor_corrigido"]
                self.lote_tree.insert("", "end", values=(
                    r.get("descricao", ""),
                    r.get("indice_key", ""),
                    r.get("periodo", ""),
                    r.get("meses", ""),
                    fmt_fator(r.get("fator")) if r.get("fator") else "",
                    fmt_percent(r.get("variacao")) + " %" if r.get("variacao") else "",
                    fmt_brl(r.get("valor_informado")) if r.get("valor_informado") else "—",
                    fmt_brl(r.get("valor_corrigido")) if r.get("valor_corrigido") else "—",
                    "OK",
                ), tags=("ok",))
            else:
                err_count += 1
                self.lote_tree.insert("", "end", values=(
                    r.get("descricao", ""),
                    r.get("indice_key", ""),
                    "", "", "", "", "", "",
                    "ERRO: " + (r.get("erro") or "")[:50],
                ), tags=("err",))

        # Linha de total
        if total_corrigido > 0:
            self.lote_tree.insert("", "end", values=(
                "TOTAL", "", "", "", "", "", "",
                fmt_brl(total_corrigido), "",
            ), tags=("highlight",))

        status = f"✓ {ok_count} cálculo(s) realizado(s)"
        if err_count:
            status += f"  ·  {err_count} com erro"
        if total_corrigido > 0:
            status += f"  ·  Total corrigido: R$ {fmt_brl(total_corrigido)}"
        self.lbl_lote_status.config(text=status)
        self._mostrar_resultado(self.lote_tree.master.master)

    # ================================================================
    # Tab: Demonstrativo Previdenciário
    # ================================================================
    def _build_demo_tab(self):
        tab_outer = ttk.Frame(self.notebook, style="BCB.TFrame")
        self.notebook.add(tab_outer, text="Demonstrativo Previdenciário")
        tab = self._pagina(tab_outer, preencher=True)

        ttk.Label(
            tab,
            text=("Calcula demonstrativo de contribuições previdenciárias com "
                  "correção monetária, juros de mora e (Selic) multa."),
            style="Info.TLabel"
        ).pack(fill="x", pady=(0, 6))

        # ── Layout ESTÁTICO (sem divisor arrastável) ──────────────────────
        # As entradas ficam em cima com a altura natural (sempre totalmente
        # visíveis) e o resultado ocupa o espaço restante logo abaixo. A lista
        # de Competências e a tabela de Resultado têm rolagem própria, então
        # ao abrir já está tudo no lugar — sem precisar arrastar nada.
        inp = tk.Frame(tab, bg=COLOR_BG)
        inp.pack(fill="x", side="top")
        res = tk.Frame(tab, bg=COLOR_BG)
        res.pack(fill="both", expand=True, side="top", pady=(6, 0))

        # Seção: Dados do Processo (cabeçalho do relatório)
        faixa = tk.Frame(inp, bg=COLOR_BG)
        faixa.pack(fill="x")
        faixa.columnconfigure((0, 1), weight=1)
        esquerda = tk.Frame(faixa, bg=COLOR_BG)
        esquerda.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        self._build_processo_section(esquerda, scope="demo", collapsible=True, start_open=False)

        # === Configurações ===
        cfg_frame = _cartao(inp, "Configurações")
        cfg_frame.pack(fill="x", pady=(0, 10))

        cfg_inner = tk.Frame(cfg_frame, bg=COLOR_PANEL)
        cfg_inner.pack(fill="x")

        # linha 1
        tk.Label(cfg_inner, text="Índice:", bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(row=0, column=0, sticky="e", padx=4)
        self.cb_demo_indice = ttk.Combobox(
            cfg_inner, values=["IPCA", "IGP-M", "IGP-DI", "INPC",
                              "IPCA-E", "IPC-BR", "IPC-SP", "SELIC"],
            state="readonly", width=10
        )
        self.cb_demo_indice.set("IPCA")
        self.cb_demo_indice.grid(row=0, column=1, columnspan=2, sticky="w", padx=4)
        self.cb_demo_indice.bind("<<ComboboxSelected>>", self._demo_toggle_selic_fields)

        tk.Label(cfg_inner, text="Data de Atualização:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=0, column=3, sticky="e", padx=(20, 4))
        self.e_demo_dataatu = _entry_make(cfg_inner, width=14, placeholder="DD/MM/AAAA")
        self.e_demo_dataatu.grid(row=0, column=4, columnspan=2, sticky="w", padx=4)
        _mask_full_date(self.e_demo_dataatu)
        # default = hoje
        _entry_set(self.e_demo_dataatu, date.today().strftime("%d/%m/%Y"))

        tk.Label(cfg_inner, text="Dia do Vencimento:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=2, column=3, sticky="e", padx=(20, 4), pady=(8, 0))
        self.e_demo_diavenc = _entry_make(cfg_inner, width=6, placeholder="5")
        self.e_demo_diavenc.grid(row=2, column=4, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_demo_diavenc, "5")
        tk.Label(cfg_inner, text="(do mês seguinte)", bg=COLOR_PANEL,
                fg=COLOR_SUBTLE, font=F(9)).grid(
            row=2, column=5, columnspan=3, sticky="w", pady=(8, 0))

        # linha 2 - alíquotas
        tk.Label(cfg_inner, text="Alíquota Segurado:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=1, column=0, sticky="e", padx=4, pady=(8, 0))
        self.e_demo_aliqseg = _entry_make(cfg_inner, width=8, placeholder="14")
        self.e_demo_aliqseg.grid(row=1, column=1, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_demo_aliqseg, "14")
        tk.Label(cfg_inner, text="%", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                font=F(9)).grid(row=1, column=2,
                sticky="w", padx=(0, 8), pady=(8, 0))

        tk.Label(cfg_inner, text="Alíquota Patronal:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=1, column=3, sticky="e", padx=(20, 4), pady=(8, 0))
        self.e_demo_aliqpat = _entry_make(cfg_inner, width=8, placeholder="28")
        self.e_demo_aliqpat.grid(row=1, column=4, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_demo_aliqpat, "28")
        tk.Label(cfg_inner, text="%", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                font=F(9)).grid(row=1, column=5,
                sticky="w", padx=(0, 8), pady=(8, 0))

        # linha 3 - juros mensais
        tk.Label(cfg_inner, text="Juros Mensais:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=2, column=0, sticky="e", padx=4, pady=(8, 0))
        self.e_demo_juros_mes = _entry_make(cfg_inner, width=8, placeholder="1")
        self.e_demo_juros_mes.grid(row=2, column=1, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_demo_juros_mes, "1")
        tk.Label(cfg_inner, text="% a.m.", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                font=F(9)).grid(row=2, column=2,
                sticky="w", padx=(0, 8), pady=(8, 0))
        tk.Label(cfg_inner,
                text="Juros mensais — IPCA: × meses de atraso. Selic: 1% no mês do pagamento.",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
                row=5, column=0, columnspan=8, sticky="w",
                padx=4, pady=(8, 0))

        # linha 4 - multa Selic (diária + limite)
        tk.Label(cfg_inner, text="Multa Diária:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=3, column=0, sticky="e", padx=4, pady=(8, 0))
        self.e_demo_multa_dia = _entry_make(cfg_inner, width=8, placeholder="0,33")
        self.e_demo_multa_dia.grid(row=3, column=1, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_demo_multa_dia, "0,33")
        self.lbl_demo_multadia_hint = tk.Label(
            cfg_inner, text="% a.d.", bg=COLOR_PANEL,
            fg=COLOR_SUBTLE, font=F(9))
        self.lbl_demo_multadia_hint.grid(row=3, column=2, sticky="w",
                padx=(0, 8), pady=(8, 0))

        tk.Label(cfg_inner, text="Limite Multa:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=3, column=3, sticky="e", padx=(20, 4), pady=(8, 0))
        self.e_demo_multa = _entry_make(cfg_inner, width=8, placeholder="20")
        self.e_demo_multa.grid(row=3, column=4, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_demo_multa, "20")
        self.lbl_demo_multa_hint = tk.Label(
            cfg_inner, text="% (só Selic — multa diária × dias, até este teto)",
            bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9))
        self.lbl_demo_multa_hint.grid(row=3, column=5, columnspan=3,
                sticky="w", padx=(0, 4), pady=(8, 0))

        # linha 5 - honorários
        self.honor_var = tk.BooleanVar(value=False)
        self.chk_honor = ttk.Checkbutton(
            cfg_inner, text="Aplicar honorários sobre o débito atualizado",
            variable=self.honor_var,
            command=lambda: self._demo_toggle_honor_state())
        self.chk_honor.grid(row=4, column=0, columnspan=3, sticky="w",
                          padx=4, pady=(10, 0))

        self.e_demo_honor_pct = _entry_make(cfg_inner, width=8, placeholder="10")
        self.e_demo_honor_pct.grid(row=4, column=3, sticky="w",
                                  padx=(20, 4), pady=(10, 0))
        _entry_set(self.e_demo_honor_pct, "10")
        self.e_demo_honor_pct.configure(state="disabled")  # começa desabilitado
        tk.Label(cfg_inner, text="% sobre o total geral atualizado",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
                row=4, column=4, columnspan=4, sticky="w",
                padx=(0, 4), pady=(10, 0))


        # ===== Alíquotas por Período (opcional) — editor em POPUP =====
        # A barra na aba fica compacta (checkbox + botão). O editor das linhas
        # de período abre numa JANELA, para NÃO ocupar espaço vertical na aba
        # e o Resultado não encolher quando esta opção é ativada.
        self._periodos_frame = _cartao(faixa, "Alíquotas por Período (IPREM)")
        self._periodos_frame.grid(row=0, column=1, sticky="nsew", pady=(0, 10))

        self.usar_periodos_var = tk.BooleanVar(value=False)
        chk_p = ttk.Checkbutton(
            self._periodos_frame,
            text="Usar alíquotas diferenciadas por período",
            variable=self.usar_periodos_var,
            command=self._demo_toggle_periodos)
        chk_p.pack(side="left", padx=(8, 4), pady=6)

        ttk.Button(self._periodos_frame, text="Configurar períodos…",
                   style="BCBSmall.TButton",
                   command=self._demo_abrir_periodos).pack(
                       side="left", padx=4, pady=6)

        self._periodos_status = tk.Label(
            self._periodos_frame, text="", bg=COLOR_PANEL,
            fg=COLOR_SUBTLE, font=F(9))
        self._periodos_status.pack(side="left", padx=8)

        # Janela (popup) com o editor — criada oculta; mantém as linhas vivas.
        self._periodos_win = tk.Toplevel(self)
        self._periodos_win.title("Alíquotas por Período (IPREM)")
        self._periodos_win.configure(bg=COLOR_PANEL)
        self._periodos_win.withdraw()
        self._periodos_win.protocol("WM_DELETE_WINDOW", self._demo_fechar_periodos)

        self._periodos_inner = tk.Frame(self._periodos_win, bg=COLOR_PANEL)
        self._periodos_inner.pack(fill="both", expand=True, padx=12, pady=12)
        # Header
        self._periodos_cab = _Cabecalho(
            self._periodos_inner,
            ["Data início", "Data fim (vazio = aberto)", "Alíq. seg. %", "Alíq. pat. %"],
            [12, 22, 10, 10])
        self._periodos_cab.pack(fill="x")
        self._periodos_rows_frame = tk.Frame(self._periodos_inner, bg=COLOR_PANEL)
        self._periodos_rows_frame.pack(fill="x")

        _pbtns = tk.Frame(self._periodos_inner, bg=COLOR_PANEL)
        _pbtns.pack(fill="x", pady=(8, 0))
        ttk.Button(_pbtns, text="+ Adicionar período",
                   style="BCBSmall.TButton",
                   command=self._demo_add_periodo).pack(side="left", padx=4)
        ttk.Button(_pbtns, text="Padrão IPREM/SP",
                   style="BCBSmall.TButton",
                   command=self._demo_reset_periodos_iprem).pack(side="left", padx=4)
        ttk.Button(_pbtns, text="Fechar", style="BCB.TButton",
                   command=self._demo_fechar_periodos).pack(side="right", padx=4)
        self.periodos_rows = []
        self._demo_atualizar_status_periodos()

        # Botões topo
        top_bar = tk.Frame(inp, bg=COLOR_BG)
        top_bar.pack(fill="x", pady=(0, 10))
        ttk.Button(top_bar, text="+ Competência",
                  style="BCBSmall.TButton",
                  command=self._demo_add_row).pack(side="left", padx=(0, 4))
        ttk.Button(top_bar, text="Importar CSV…",
                  style="BCBSmall.TButton",
                  command=lambda: self._demo_import("csv")).pack(side="left", padx=2)
        if HAS_XLSX:
            ttk.Button(top_bar, text="Importar XLSX…",
                      style="BCBSmall.TButton",
                      command=lambda: self._demo_import("xlsx")).pack(side="left", padx=2)
        ttk.Button(top_bar, text="Limpar tudo",
                  style="BCBSmall.TButton",
                  command=self._demo_clear).pack(side="left", padx=(8, 2))

        self.btn_demo_calc = ttk.Button(top_bar, text="Calcular demonstrativo",
                                        style="BCB.TButton",
                                        command=self._demo_calc)
        self.btn_demo_calc.pack(side="right", padx=2)

        # Tabela competências
        comp_frame = _cartao(inp, "Competências")
        comp_frame.pack(fill="x", pady=(0, 10))

        self.demo_cab = _Cabecalho(
            comp_frame, ["#", "Competência", "Descrição", "Base de cálculo (R$)"],
            [2, 20, 28, 20])
        self.demo_cab.pack(fill="x")

        canvas_frame = tk.Frame(comp_frame, bg=COLOR_PANEL)
        canvas_frame.pack(fill="x")
        self.demo_canvas = tk.Canvas(canvas_frame, bg=COLOR_PANEL,
                                    height=118, highlightthickness=0)
        self.demo_canvas.pack(side="left", fill="x", expand=True)
        vsb = ttk.Scrollbar(canvas_frame, orient="vertical",
                           command=self.demo_canvas.yview)
        vsb.pack(side="right", fill="y")
        self.demo_canvas.configure(yscrollcommand=vsb.set)

        self.demo_rows_frame = tk.Frame(self.demo_canvas, bg=COLOR_PANEL)
        self.demo_canvas.create_window((0, 0), window=self.demo_rows_frame, anchor="nw")
        self.demo_rows_frame.bind(
            "<Configure>",
            lambda e: self.demo_canvas.configure(scrollregion=self.demo_canvas.bbox("all"))
        )


        self.demo_rows = []
        # 3 linhas exemplo
        for _ in range(3):
            self._demo_add_row()

        # Resultado
        result_frame = _cartao(res, "Resultado do Demonstrativo")
        result_frame.pack(fill="both", expand=True)

        toolbar = tk.Frame(result_frame, bg=COLOR_PANEL)
        toolbar.pack(fill="x", pady=(0, 8))
        self.lbl_demo_status = tk.Label(toolbar, text="",
                                        bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                                        font=F(9))
        self.lbl_demo_status.pack(side="bottom", anchor="w", pady=(6, 0))

        ttk.Button(toolbar, text="Exportar CSV…", style="BCBSmall.TButton",
                  command=lambda: self._demo_export("csv")).pack(side="right", padx=2)
        if HAS_XLSX:
            ttk.Button(toolbar, text="Exportar XLSX…", style="BCBSmall.TButton",
                      command=lambda: self._demo_export("xlsx")).pack(side="right", padx=2)
        if HAS_PDF:
            ttk.Button(toolbar, text="Exportar PDF…", style="BCBSmall.TButton",
                      command=lambda: self._demo_export("pdf")).pack(side="right", padx=2)

        tv_frame = tk.Frame(result_frame, bg=COLOR_PANEL)
        tv_frame.pack(fill="both", expand=True)

        # Treeview com colunas adaptadas
        self.demo_tree_frame = tv_frame
        self._demo_build_tree(eh_selic=False)  # default IPCA

        self.demo_resultado = None

    def _demo_build_tree(self, eh_selic):
        # remover treeview anterior
        for w in self.demo_tree_frame.winfo_children():
            w.destroy()

        if eh_selic:
            columns = ("comp", "desc", "base", "venc", "fator",
                      "dev_seg", "atu_seg", "j_seg", "m_seg", "t_seg",
                      "dev_pat", "atu_pat", "j_pat", "m_pat", "t_pat",
                      "geral", "sit")
            headings = {
                "comp": "Competência", "desc": "Descr.", "base": "Base",
                "venc": "Venc.", "fator": "Fator Selic",
                "dev_seg": "Dev.Seg", "atu_seg": "Atu.Seg",
                "j_seg": "1%Seg", "m_seg": "Multa Seg", "t_seg": "Total Seg",
                "dev_pat": "Dev.Pat", "atu_pat": "Atu.Pat",
                "j_pat": "1%Pat", "m_pat": "Multa Pat", "t_pat": "Total Pat",
                "geral": "Total Geral", "sit": "Situação",
            }
            widths = {"comp": 90, "desc": 100, "base": 80, "venc": 80,
                     "fator": 80, "dev_seg": 70, "atu_seg": 75, "j_seg": 60,
                     "m_seg": 65, "t_seg": 80, "dev_pat": 70, "atu_pat": 75,
                     "j_pat": 60, "m_pat": 65, "t_pat": 80,
                     "geral": 90, "sit": 80}
        else:
            columns = ("comp", "desc", "base", "venc", "fator", "meses",
                      "dev_seg", "atu_seg", "j_seg", "t_seg",
                      "dev_pat", "atu_pat", "j_pat", "t_pat",
                      "geral", "sit")
            headings = {
                "comp": "Competência", "desc": "Descr.", "base": "Base",
                "venc": "Venc.", "fator": "Fator Índice", "meses": "Meses",
                "dev_seg": "Dev.Seg", "atu_seg": "Atu.Seg",
                "j_seg": "Juros Seg", "t_seg": "Total Seg",
                "dev_pat": "Dev.Pat", "atu_pat": "Atu.Pat",
                "j_pat": "Juros Pat", "t_pat": "Total Pat",
                "geral": "Total Geral", "sit": "Situação",
            }
            widths = {"comp": 100, "desc": 110, "base": 80, "venc": 80,
                     "fator": 85, "meses": 50, "dev_seg": 75, "atu_seg": 80,
                     "j_seg": 70, "t_seg": 85, "dev_pat": 75, "atu_pat": 80,
                     "j_pat": 70, "t_pat": 85, "geral": 95, "sit": 90}

        self.demo_tree = ttk.Treeview(
            self.demo_tree_frame, columns=columns,
            show="headings", style="BCB.Treeview", height=10,
        )
        for c in columns:
            self.demo_tree.heading(c, text=headings[c])
            anchor = "w" if c in ("desc", "sit") else "e"
            self.demo_tree.column(c, width=int(widths[c] * _ESCALA_FONTE),
                                  anchor=anchor)

        # scroll H+V
        vsb = ttk.Scrollbar(self.demo_tree_frame, orient="vertical",
                           command=self.demo_tree.yview)
        hsb = ttk.Scrollbar(self.demo_tree_frame, orient="horizontal",
                           command=self.demo_tree.xview)
        self.demo_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.demo_tree.pack(side="left", fill="both", expand=True)

        self.demo_tree.tag_configure("totais", background="#dde7f0",
                                    foreground=COLOR_BCB_BLUE,
                                    font=F(9, "bold"))
        self.demo_tree.tag_configure("alt", background=COLOR_TABLE_ALT)

    def _demo_toggle_honor_state(self):
        """Habilita/desabilita campo de percentual conforme checkbox."""
        if self.honor_var.get():
            self.e_demo_honor_pct.configure(state="normal")
        else:
            self.e_demo_honor_pct.configure(state="disabled")

    def _demo_toggle_periodos(self):
        if self.usar_periodos_var.get():
            if not self.periodos_rows:
                self._demo_reset_periodos_iprem()
            self._demo_abrir_periodos()
        else:
            self._demo_fechar_periodos()
        self._demo_atualizar_status_periodos()

    def _demo_abrir_periodos(self):
        """Abre a janela (popup) de edição das alíquotas por período."""
        if not self.usar_periodos_var.get():
            self.usar_periodos_var.set(True)
        if not self.periodos_rows:
            self._demo_reset_periodos_iprem()
        win = self._periodos_win
        win.deiconify()
        win.transient(self)
        try:
            win.resizable(True, True)
        except Exception:
            pass
        win.update_idletasks()
        try:
            rw, rh = win.winfo_reqwidth(), win.winfo_reqheight()
            x = self.winfo_rootx() + (self.winfo_width() - rw) // 2
            y = self.winfo_rooty() + 120
            win.geometry(f"{rw}x{rh}+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass
        win.lift()
        win.focus_set()
        self._demo_atualizar_status_periodos()

    def _demo_fechar_periodos(self):
        """Fecha (oculta) a janela de períodos; as linhas continuam guardadas."""
        try:
            self._periodos_win.withdraw()
        except Exception:
            pass
        self._demo_atualizar_status_periodos()

    def _demo_atualizar_status_periodos(self):
        lbl = getattr(self, "_periodos_status", None)
        if lbl is None:
            return
        usar = getattr(self, "usar_periodos_var", None)
        n = len(getattr(self, "periodos_rows", []))
        if usar is not None and usar.get() and n:
            lbl.config(text=f"✓ {n} período(s) configurado(s)", fg=COLOR_VERDE)
        else:
            lbl.config(text="(usando as das Configurações)",
                       fg=COLOR_SUBTLE)

    def _demo_ajustar_janela_periodos(self):
        """Reajusta o tamanho da janela de períodos ao conteúdo, para que os
        botões (+ Adicionar, Padrão, Fechar) fiquem sempre visíveis ao
        adicionar/remover linhas."""
        win = getattr(self, "_periodos_win", None)
        if win is None:
            return
        try:
            if win.state() != "normal":
                return
        except Exception:
            return
        try:
            win.update_idletasks()
            # Só o tamanho (sem posição): o Windows mantém a janela no lugar e
            # ela cresce/encolhe para sempre mostrar os botões.
            win.geometry(f"{win.winfo_reqwidth()}x{win.winfo_reqheight()}")
        except Exception:
            pass

    def _demo_reset_periodos_iprem(self):
        """Preenche com as alíquotas históricas padrão IPREM/SP."""
        for r in list(self.periodos_rows):
            r["frame"].destroy()
        self.periodos_rows.clear()
        padrao = [
            ("04/01/1990", "10/08/2005", "5", "2"),
            ("11/08/2005", "27/03/2019", "11", "22"),
            ("28/03/2019", "", "14", "28"),
        ]
        for ini, fim, seg, pat in padrao:
            self._demo_add_periodo(ini, fim, seg, pat)
        self._demo_atualizar_status_periodos()
        self._demo_ajustar_janela_periodos()

    def _demo_add_periodo(self, ini="", fim="", seg="", pat=""):
        """Adiciona uma linha de período de alíquota."""
        row_frame = tk.Frame(self._periodos_rows_frame, bg=COLOR_PANEL)
        row_frame.pack(fill="x", pady=2)

        e_ini = _entry_make(row_frame, width=12, placeholder="DD/MM/AAAA")
        e_ini.pack(side="left", padx=(4, 2))
        _mask_full_date(e_ini)
        if ini:
            _entry_set(e_ini, ini)

        e_fim = _entry_make(row_frame, width=22, placeholder="DD/MM/AAAA")
        e_fim.pack(side="left", padx=2)
        _mask_full_date(e_fim)
        if fim:
            _entry_set(e_fim, fim)

        e_seg = _entry_make(row_frame, width=8, placeholder="14")
        e_seg.pack(side="left", padx=(8, 2))
        if seg:
            _entry_set(e_seg, seg)
        tk.Label(row_frame, text="%", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                 font=F(9)).pack(side="left")

        e_pat = _entry_make(row_frame, width=8, placeholder="28")
        e_pat.pack(side="left", padx=(10, 2))
        if pat:
            _entry_set(e_pat, pat)
        tk.Label(row_frame, text="%", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                 font=F(9)).pack(side="left")

        row_data = {"frame": row_frame, "ini": e_ini, "fim": e_fim,
                    "seg": e_seg, "pat": e_pat}

        def remove_row(rd=row_data):
            rd["frame"].destroy()
            if rd in self.periodos_rows:
                self.periodos_rows.remove(rd)
            self._demo_atualizar_status_periodos()
            self._demo_ajustar_janela_periodos()

        _botao_remover(row_frame, remove_row).pack(side="left", padx=6)
        self.periodos_rows.append(row_data)
        self._periodos_cab.alinhar([e_ini, e_fim, e_seg, e_pat])
        self._demo_atualizar_status_periodos()
        self._demo_ajustar_janela_periodos()

    def _demo_toggle_selic_fields(self, event=None):
        is_selic = self.cb_demo_indice.get() == "SELIC"
        self.lbl_demo_multa_hint.config(
            text="% (teto da multa Selic)" if is_selic
            else "% (não usado p/ índice mensal)")
        self.lbl_demo_multadia_hint.config(
            text="% a.d.  (só Selic)" if is_selic
            else "% a.d.  (não usado p/ índice mensal)")

    def _demo_add_row(self, competencia="", descricao="", base=""):
        rowf = tk.Frame(self.demo_rows_frame, bg=COLOR_PANEL)
        rowf.pack(fill="x", pady=2)

        num = len(self.demo_rows) + 1
        lbl = tk.Label(rowf, text=str(num), bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                      font=F(9), width=4)
        lbl.pack(side="left", padx=2)

        e_comp = _entry_make(rowf, width=20, placeholder="MM/AAAA")
        e_comp.pack(side="left", padx=3)
        _mask_month_year(e_comp)
        if competencia:
            _entry_set(e_comp, competencia)

        e_desc = _entry_make(rowf, width=28, placeholder="(opcional)")
        e_desc.pack(side="left", padx=3)
        if descricao:
            _entry_set(e_desc, descricao)

        e_base = _entry_make(rowf, width=20, placeholder="0,00")
        e_base.pack(side="left", padx=3)
        _bind_valor_format(e_base)
        if base:
            _entry_set(e_base, base)

        row_data = {"frame": rowf, "lbl": lbl,
                   "comp": e_comp, "desc": e_desc, "base": e_base}

        btn_rm = _botao_remover(rowf, lambda r=row_data: self._demo_remove_row(r))
        btn_rm.pack(side="left", padx=4)
        row_data["btn_rm"] = btn_rm

        self.demo_rows.append(row_data)
        self.demo_cab.alinhar([lbl, e_comp, e_desc, e_base])

    def _demo_remove_row(self, row_data):
        row_data["frame"].destroy()
        self.demo_rows.remove(row_data)
        for i, r in enumerate(self.demo_rows, start=1):
            r["lbl"].config(text=str(i))

    def _demo_clear(self):
        if not messagebox.askyesno("Limpar", "Remover todas as competências?"):
            return
        for r in list(self.demo_rows):
            r["frame"].destroy()
        self.demo_rows.clear()
        if hasattr(self, "demo_tree"):
            for item in self.demo_tree.get_children():
                self.demo_tree.delete(item)
        self.demo_resultado = None
        self.lbl_demo_status.config(text="")

    def _demo_import(self, fmt):
        if fmt == "csv":
            path = filedialog.askopenfilename(
                title="Importar Competências (CSV)",
                filetypes=[("CSV", "*.csv"), ("Todos", "*.*")])
        else:
            path = filedialog.askopenfilename(
                title="Importar Competências (XLSX)",
                filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")])
        if not path:
            return
        try:
            if fmt == "csv":
                linhas = importar_csv_demo(path)
            else:
                linhas = importar_xlsx_demo(path)
        except Exception as e:
            messagebox.showerror("Erro ao importar", str(e))
            return
        if not linhas:
            messagebox.showwarning(
                "Importação",
                "Nenhuma competência encontrada. Verifique se o arquivo tem cabeçalho "
                "com colunas: Competência, Descrição, Base de Cálculo.")
            return

        for r in list(self.demo_rows):
            r["frame"].destroy()
        self.demo_rows.clear()

        for linha in linhas:
            self._demo_add_row(
                competencia=linha.get("competencia", ""),
                descricao=linha.get("descricao", ""),
                base=linha.get("base", ""),
            )
        self.lbl_demo_status.config(
            text=f"✓ {len(linhas)} competência(s) importada(s) de {os.path.basename(path)}")

    def _demo_export(self, fmt):
        if not self.demo_resultado:
            messagebox.showwarning("Exportar", "Calcule o demonstrativo primeiro.")
            return
        if fmt == "csv":
            path = filedialog.asksaveasfilename(
                title="Salvar CSV", defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                initialfile="demonstrativo.csv")
        elif fmt == "xlsx":
            path = filedialog.asksaveasfilename(
                title="Salvar XLSX", defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                initialfile="demonstrativo.xlsx")
        elif fmt == "pdf":
            path = filedialog.asksaveasfilename(
                title="Salvar PDF", defaultextension=".pdf",
                filetypes=[("PDF", "*.pdf")],
                initialfile="demonstrativo.pdf")
        else:
            return
        if not path:
            return
        try:
            dp = self._coletar_dados_processo("demo")
            if fmt == "csv":
                exportar_csv_demo(path, self.demo_resultado)
            elif fmt == "xlsx":
                exportar_xlsx_demo(path, self.demo_resultado, dados_processo=dp)
            elif fmt == "pdf":
                exportar_pdf_demo(path, self.demo_resultado, dados_processo=dp)
            messagebox.showinfo("Exportar", f"Arquivo salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro ao exportar", str(e))

    def _demo_calc(self):
        # ===== Validação por campo (mensagens específicas) =====
        indice_key = self.cb_demo_indice.get()

        data_atu = parse_date_br(_entry_value(self.e_demo_dataatu))
        if not data_atu:
            return messagebox.showerror(
                "Validação",
                "Data de Atualização inválida. Use o formato DD/MM/AAAA.")
        if data_atu.year < 1990 or data_atu.year > 2100:
            return messagebox.showerror(
                "Validação",
                f"Data de Atualização tem ano implausível ({data_atu.year}). "
                "Verifique se digitou corretamente (use o formato DD/MM/AAAA).")

        def _pct(entry, nome, default=None):
            v = _entry_value(entry).strip()
            if not v:
                if default is not None:
                    return Decimal(default) / Decimal("100")
                raise ValueError(f"O campo '{nome}' está vazio.")
            try:
                return Decimal(v.replace(",", ".")) / Decimal("100")
            except Exception:
                raise ValueError(
                    f"O campo '{nome}' tem valor inválido: '{v}'. "
                    "Use apenas números (ex: 14 ou 0,33).")

        try:
            aliq_seg = _pct(self.e_demo_aliqseg, "Alíquota Segurado")
            aliq_pat = _pct(self.e_demo_aliqpat, "Alíquota Patronal")
            juros_mes = _pct(self.e_demo_juros_mes, "Juros Mensais", default="1")
            multa_dia = _pct(self.e_demo_multa_dia, "Multa Diária", default="0.33")
            multa_lim = _pct(self.e_demo_multa, "Limite Multa", default="20")
        except ValueError as e:
            return messagebox.showerror("Validação", str(e))

        try:
            dia_v_str = _entry_value(self.e_demo_diavenc).strip() or "5"
            dia_venc = int(dia_v_str)
        except Exception:
            return messagebox.showerror(
                "Validação",
                f"Dia do Vencimento inválido: '{dia_v_str}'. "
                "Use um número inteiro entre 1 e 28.")

        if dia_venc < 1 or dia_venc > 28:
            return messagebox.showerror(
                "Validação",
                "Dia do Vencimento deve ser entre 1 e 28.")

        # Honorários
        aplicar_honor = bool(self.honor_var.get())
        honor_pct = Decimal("0")
        if aplicar_honor:
            try:
                honor_pct = _pct(self.e_demo_honor_pct, "Honorários", default="10")
            except ValueError as e:
                return messagebox.showerror("Validação", str(e))

        # ===== Coletar competências =====
        competencias = []
        for i, r in enumerate(self.demo_rows, start=1):
            comp = _entry_value(r["comp"]).strip()
            desc = _entry_value(r["desc"]).strip()
            base_raw = _entry_value(r["base"]).strip()
            if not any([comp, desc, base_raw]):
                continue
            my = parse_month_year(comp)
            if not my:
                return messagebox.showerror(
                    "Validação",
                    f"Linha {i}: competência inválida ('{comp}'). Use MM/AAAA.")
            try:
                base = parse_valor_br(base_raw)
                if base is None:
                    raise ValueError()
            except Exception:
                return messagebox.showerror(
                    "Validação",
                    f"Linha {i}: base de cálculo inválida ('{base_raw}').")
            competencias.append({
                "mes": my[0], "ano": my[1],
                "descricao": desc,
                "base_calculo": base,
            })

        if not competencias:
            return messagebox.showwarning(
                "Demonstrativo", "Adicione ao menos uma competência.")

        # Coletar períodos de alíquota se habilitado
        periodos_aliquota_cfg = None
        if getattr(self, "usar_periodos_var", None) and self.usar_periodos_var.get():
            periodos_aliquota_cfg = []
            for r in self.periodos_rows:
                ini_str = _entry_value(r["ini"]).strip()
                fim_str = _entry_value(r["fim"]).strip()
                seg_str = _entry_value(r["seg"]).strip()
                pat_str = _entry_value(r["pat"]).strip()
                if not ini_str or not seg_str or not pat_str:
                    continue
                d_ini = parse_date_br(ini_str)
                d_fim = parse_date_br(fim_str) if fim_str else None
                if not d_ini:
                    return messagebox.showerror(
                        "Validação", f"Período: data início inválida '{ini_str}'.")
                try:
                    alq_s = Decimal(seg_str.replace(",", ".")) / Decimal("100")
                    alq_p = Decimal(pat_str.replace(",", ".")) / Decimal("100")
                except Exception:
                    return messagebox.showerror(
                        "Validação", "Período: alíquota inválida. Use números (ex: 14).")
                periodos_aliquota_cfg.append({
                    "data_ini": d_ini,
                    "data_fim": d_fim,
                    "aliq_seg": alq_s,
                    "aliq_pat": alq_p,
                })

        config = {
            "indice_key": indice_key,
            "data_atualizacao": data_atu,
            "aliquota_seg": aliq_seg,
            "aliquota_pat": aliq_pat,
            "dia_vencimento": dia_venc,
            "juros_mensais_pct": juros_mes,    # editável (IPCA e Selic)
            "multa_diaria_pct": multa_dia,     # editável (só Selic)
            "multa_limite_pct": multa_lim,     # editável (teto Selic)
            "aplicar_honorarios": aplicar_honor,
            "honorarios_pct": honor_pct,
            "periodos_aliquota": periodos_aliquota_cfg or [],
        }

        self.btn_demo_calc.config(state="disabled")
        self.lbl_demo_status.config(text="Calculando...")
        self._demo_build_tree(eh_selic=(indice_key == "SELIC"))

        # Limpar cache da API pra forçar nova consulta
        limpar_cache_api()

        def progress(msg):
            self.after(0, lambda: self.lbl_demo_status.config(text=msg))

        def worker():
            try:
                res = calcular_demonstrativo(config, competencias,
                                            progress_cb=progress)
                self.after(0, lambda: self._render_demo_results(res))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: messagebox.showerror("Erro no cálculo", err))
            finally:
                self.after(0, lambda: self.btn_demo_calc.config(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _render_demo_results(self, res):
        self.demo_resultado = res
        eh_selic = res["config"]["indice_key"] == "SELIC"

        for item in self.demo_tree.get_children():
            self.demo_tree.delete(item)

        for i, l in enumerate(res["linhas"]):
            tag = "alt" if i % 2 == 1 else ""
            if eh_selic:
                values = (
                    l["competencia"], l["descricao"][:18],
                    fmt_brl(l["base"]),
                    l["vencimento"].strftime("%d/%m/%y"),
                    fmt_fator(l["fator"]),
                    fmt_brl(l["valor_devido_seg"]),
                    fmt_brl(l["valor_atual_seg"]),
                    fmt_brl(l["juros_seg"]),
                    fmt_brl(l["multa_seg"]),
                    fmt_brl(l["total_seg"]),
                    fmt_brl(l["valor_devido_pat"]),
                    fmt_brl(l["valor_atual_pat"]),
                    fmt_brl(l["juros_pat"]),
                    fmt_brl(l["multa_pat"]),
                    fmt_brl(l["total_pat"]),
                    fmt_brl(l["total_geral"]),
                    l["situacao"],
                )
            else:
                values = (
                    l["competencia"], l["descricao"][:18],
                    fmt_brl(l["base"]),
                    l["vencimento"].strftime("%d/%m/%y"),
                    fmt_fator(l["fator"]),
                    f"{float(l['meses_atraso']):.2f}".replace(".", ","),
                    fmt_brl(l["valor_devido_seg"]),
                    fmt_brl(l["valor_atual_seg"]),
                    fmt_brl(l["juros_seg"]),
                    fmt_brl(l["total_seg"]),
                    fmt_brl(l["valor_devido_pat"]),
                    fmt_brl(l["valor_atual_pat"]),
                    fmt_brl(l["juros_pat"]),
                    fmt_brl(l["total_pat"]),
                    fmt_brl(l["total_geral"]),
                    l["situacao"],
                )
            self.demo_tree.insert("", "end", values=values, tags=(tag,))

        # Linha de totais
        t = res["totais"]
        if eh_selic:
            tot_values = (
                "TOTAIS", "", fmt_brl(t["base_total"]), "", "",
                fmt_brl(t["valor_devido_seg"]),
                fmt_brl(t["valor_atual_seg"]),
                fmt_brl(t["juros_seg"]),
                fmt_brl(t["multa_seg"]),
                fmt_brl(t["total_seg"]),
                fmt_brl(t["valor_devido_pat"]),
                fmt_brl(t["valor_atual_pat"]),
                fmt_brl(t["juros_pat"]),
                fmt_brl(t["multa_pat"]),
                fmt_brl(t["total_pat"]),
                fmt_brl(t["total_geral"]),
                "",
            )
        else:
            tot_values = (
                "TOTAIS", "", fmt_brl(t["base_total"]), "", "", "",
                fmt_brl(t["valor_devido_seg"]),
                fmt_brl(t["valor_atual_seg"]),
                fmt_brl(t["juros_seg"]),
                fmt_brl(t["total_seg"]),
                fmt_brl(t["valor_devido_pat"]),
                fmt_brl(t["valor_atual_pat"]),
                fmt_brl(t["juros_pat"]),
                fmt_brl(t["total_pat"]),
                fmt_brl(t["total_geral"]),
                "",
            )
        self.demo_tree.insert("", "end", values=tot_values, tags=("totais",))

        # Linhas extras de honorários
        if t.get("aplicar_honorarios") and t.get("honorarios", Decimal("0")) > 0:
            n_cols = len(self.demo_tree["columns"])
            pct = float(t["honorarios_pct"]) * 100
            label_honor = f"HONORÁRIOS ({pct:.1f}% sobre o total)".replace(".", ",")
            valores_honor = [""] * n_cols
            valores_honor[0] = label_honor
            # Penúltima coluna (Total Geral) recebe o valor
            valores_honor[-2] = fmt_brl(t["honorarios"])
            self.demo_tree.insert("", "end", values=valores_honor, tags=("honor",))

            valores_total = [""] * n_cols
            valores_total[0] = "TOTAL + HONORÁRIOS"
            valores_total[-2] = fmt_brl(t["total_com_honorarios"])
            self.demo_tree.insert("", "end", values=valores_total, tags=("totais",))

        # Tags de estilo
        self.demo_tree.tag_configure("honor", background="#FFF9E0",
                                    foreground="#9C7700",
                                    font=F(9, "bold"))

        # Status final
        if t.get("aplicar_honorarios") and t.get("honorarios", Decimal("0")) > 0:
            status_txt = (f"✓ Demonstrativo calculado ({t['qtd_competencias']} competências)  ·  "
                         f"Total: R$ {fmt_brl(t['total_geral'])}  +  "
                         f"Honorários: R$ {fmt_brl(t['honorarios'])}  =  "
                         f"R$ {fmt_brl(t['total_com_honorarios'])}")
        else:
            status_txt = (f"✓ Demonstrativo calculado ({t['qtd_competencias']} competências)  ·  "
                         f"TOTAL GERAL: R$ {fmt_brl(t['total_geral'])}")
        self.lbl_demo_status.config(text=status_txt)
        self._mostrar_resultado(self.demo_tree_frame.master)


    # ================================================================
    # Tab: Patronais Especial e Extraordinária
    # ================================================================
    def _build_pesp_tab(self):
        tab_outer = ttk.Frame(self.notebook, style="BCB.TFrame")
        self.notebook.add(tab_outer, text="Patronais Esp./Extraord.")
        tab = self._pagina(tab_outer, preencher=True)

        ttk.Label(
            tab,
            text=("Contribuições PATRONAIS Especial (6%) e Extraordinária "
                  "(alíquota variável por ano), com correção monetária, juros de "
                  "mora e (Selic) multa. Vencimento pode ser o último dia do mês."),
            style="Info.TLabel"
        ).pack(fill="x", pady=(0, 6))

        inp = tk.Frame(tab, bg=COLOR_BG)
        inp.pack(fill="x", side="top")
        res = tk.Frame(tab, bg=COLOR_BG)
        res.pack(fill="both", expand=True, side="top", pady=(6, 0))

        self._build_processo_section(inp, scope="pesp", collapsible=True, start_open=False)

        # === Configurações ===
        cfg_frame = _cartao(inp, "Configurações")
        cfg_frame.pack(fill="x", pady=(0, 10))
        cfg_inner = tk.Frame(cfg_frame, bg=COLOR_PANEL)
        cfg_inner.pack(fill="x")

        # linha 0: índice + data atualização
        tk.Label(cfg_inner, text="Índice:", bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(row=0, column=0, sticky="e", padx=4)
        self.cb_pesp_indice = ttk.Combobox(
            cfg_inner, values=["IPCA", "IGP-M", "IGP-DI", "INPC",
                              "IPCA-E", "IPC-BR", "IPC-SP", "SELIC"],
            state="readonly", width=10)
        self.cb_pesp_indice.set("IPCA")
        self.cb_pesp_indice.grid(row=0, column=1, columnspan=2, sticky="w", padx=4)
        self.cb_pesp_indice.bind("<<ComboboxSelected>>", self._pesp_toggle_selic_fields)

        tk.Label(cfg_inner, text="Data de Atualização:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=0, column=3, sticky="e", padx=(20, 4))
        self.e_pesp_dataatu = _entry_make(cfg_inner, width=14, placeholder="DD/MM/AAAA")
        self.e_pesp_dataatu.grid(row=0, column=4, columnspan=2, sticky="w", padx=4)
        _mask_full_date(self.e_pesp_dataatu)
        _entry_set(self.e_pesp_dataatu, date.today().strftime("%d/%m/%Y"))

        # linha 1: vencimento (último dia do mês OU dia N)
        self.pesp_ultimo_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            cfg_inner, text="Vencimento no ÚLTIMO dia do mês seguinte",
            variable=self.pesp_ultimo_var,
            command=self._pesp_toggle_venc_state).grid(
                row=1, column=0, columnspan=4, sticky="w", padx=4, pady=(8, 0))
        tk.Label(cfg_inner, text="ou Dia:", bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(row=1, column=4, sticky="e",
                padx=(20, 4), pady=(8, 0))
        self.e_pesp_diavenc = _entry_make(cfg_inner, width=6, placeholder="1..31")
        self.e_pesp_diavenc.grid(row=1, column=5, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_pesp_diavenc, "5")
        tk.Label(cfg_inner, text="(do mês seguinte, 1 a 31)", bg=COLOR_PANEL,
                fg=COLOR_SUBTLE, font=F(9)).grid(
                row=1, column=6, columnspan=3, sticky="w", pady=(8, 0))

        # linha 2: patronal ESPECIAL (incluir + alíquota)
        self.pesp_incl_esp_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            cfg_inner, text="Incluir Patronal ESPECIAL", variable=self.pesp_incl_esp_var,
            command=self._pesp_toggle_esp_state).grid(
                row=2, column=0, columnspan=3, sticky="w", padx=4, pady=(10, 0))
        tk.Label(cfg_inner, text="Alíquota Especial:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=2, column=3, sticky="e", padx=(20, 4), pady=(10, 0))
        self.e_pesp_aliqesp = _entry_make(cfg_inner, width=8, placeholder="6")
        self.e_pesp_aliqesp.grid(row=2, column=4, sticky="w", padx=4, pady=(10, 0))
        _entry_set(self.e_pesp_aliqesp, "6")
        tk.Label(cfg_inner, text="%", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                font=F(9)).grid(row=2, column=5, sticky="w", pady=(10, 0))

        # linha 3: patronal EXTRAORDINÁRIA (incluir + alíquota padrão + botão períodos)
        self.pesp_incl_ext_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            cfg_inner, text="Incluir Patronal EXTRAORDINÁRIA", variable=self.pesp_incl_ext_var,
            command=self._pesp_toggle_ext_state).grid(
                row=3, column=0, columnspan=3, sticky="w", padx=4, pady=(10, 0))
        tk.Label(cfg_inner, text="Alíq. padrão:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=3, column=3, sticky="e", padx=(20, 4), pady=(10, 0))
        self.e_pesp_aliqext = _entry_make(cfg_inner, width=8, placeholder="0")
        self.e_pesp_aliqext.grid(row=3, column=4, sticky="w", padx=4, pady=(10, 0))
        _entry_set(self.e_pesp_aliqext, "0")
        tk.Label(cfg_inner, text="%", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                font=F(9)).grid(row=3, column=5, sticky="w", pady=(10, 0))
        self.btn_pesp_periodos = ttk.Button(
            cfg_inner, text="Alíquotas por ano…", style="BCBSmall.TButton",
            command=self._pesp_abrir_periodos)
        self.btn_pesp_periodos.grid(row=3, column=6, columnspan=2, sticky="w",
                                    padx=(10, 0), pady=(10, 0))
        self._pesp_periodos_status = tk.Label(
            cfg_inner, text="", bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9))
        self._pesp_periodos_status.grid(row=4, column=4, columnspan=5, sticky="w", padx=4)

        # linha 5: juros mensais
        tk.Label(cfg_inner, text="Juros Mensais:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=5, column=0, sticky="e", padx=4, pady=(8, 0))
        self.e_pesp_juros_mes = _entry_make(cfg_inner, width=8, placeholder="1")
        self.e_pesp_juros_mes.grid(row=5, column=1, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_pesp_juros_mes, "1")
        tk.Label(cfg_inner, text="% a.m.", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                font=F(9)).grid(row=5, column=2, sticky="w", pady=(8, 0))
        tk.Label(cfg_inner,
                text="(IPCA: × meses de atraso. Selic: 1% no mês do pagamento)",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
                row=5, column=3, columnspan=5, sticky="w", padx=(20, 4), pady=(8, 0))

        # linha 6: multa Selic (diária + limite)
        tk.Label(cfg_inner, text="Multa Diária:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=6, column=0, sticky="e", padx=4, pady=(8, 0))
        self.e_pesp_multa_dia = _entry_make(cfg_inner, width=8, placeholder="0,33")
        self.e_pesp_multa_dia.grid(row=6, column=1, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_pesp_multa_dia, "0,33")
        self.lbl_pesp_multadia_hint = tk.Label(
            cfg_inner, text="% a.d.", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
            font=F(9))
        self.lbl_pesp_multadia_hint.grid(row=6, column=2, sticky="w", pady=(8, 0))
        tk.Label(cfg_inner, text="Limite Multa:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=6, column=3, sticky="e", padx=(20, 4), pady=(8, 0))
        self.e_pesp_multa = _entry_make(cfg_inner, width=8, placeholder="20")
        self.e_pesp_multa.grid(row=6, column=4, sticky="w", padx=4, pady=(8, 0))
        _entry_set(self.e_pesp_multa, "20")
        self.lbl_pesp_multa_hint = tk.Label(
            cfg_inner, text="% (só Selic)", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
            font=F(9))
        self.lbl_pesp_multa_hint.grid(row=6, column=5, columnspan=3, sticky="w", pady=(8, 0))

        # linha 7: honorários
        self.pesp_honor_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            cfg_inner, text="Aplicar honorários sobre o débito atualizado",
            variable=self.pesp_honor_var,
            command=self._pesp_toggle_honor_state).grid(
                row=7, column=0, columnspan=3, sticky="w", padx=4, pady=(10, 0))
        self.e_pesp_honor_pct = _entry_make(cfg_inner, width=8, placeholder="10")
        self.e_pesp_honor_pct.grid(row=7, column=3, sticky="w", padx=(20, 4), pady=(10, 0))
        _entry_set(self.e_pesp_honor_pct, "10")
        self.e_pesp_honor_pct.configure(state="disabled")
        tk.Label(cfg_inner, text="% sobre o total geral atualizado",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
                row=7, column=4, columnspan=4, sticky="w", pady=(10, 0))

        # Popup de alíquotas da EXTRAORDINÁRIA por ano
        self._pesp_periodos_win = tk.Toplevel(self)
        self._pesp_periodos_win.title("Alíquotas da Extraordinária por ano")
        self._pesp_periodos_win.configure(bg=COLOR_PANEL)
        self._pesp_periodos_win.withdraw()
        self._pesp_periodos_win.protocol("WM_DELETE_WINDOW", self._pesp_fechar_periodos)
        pin = tk.Frame(self._pesp_periodos_win, bg=COLOR_PANEL)
        pin.pack(fill="both", expand=True, padx=12, pady=12)
        tk.Label(pin, text=("Informe a alíquota da EXTRAORDINÁRIA vigente por ano. "
                            "Deixe 'Ano Fim' vazio para vigência aberta."),
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9),
                wraplength=420, justify="left").pack(fill="x", pady=(0, 6))
        self._pesp_periodos_cab = _Cabecalho(
            pin, ["Ano início", "Ano fim (vazio = aberto)", "Alíq. extraord. %"],
            [12, 22, 14])
        self._pesp_periodos_cab.pack(fill="x")
        self._pesp_periodos_rows_frame = tk.Frame(pin, bg=COLOR_PANEL)
        self._pesp_periodos_rows_frame.pack(fill="x")
        pbtns = tk.Frame(pin, bg=COLOR_PANEL)
        pbtns.pack(fill="x", pady=(8, 0))
        ttk.Button(pbtns, text="+ Adicionar ano", style="BCBSmall.TButton",
                   command=self._pesp_add_periodo).pack(side="left", padx=4)
        ttk.Button(pbtns, text="Fechar", style="BCB.TButton",
                   command=self._pesp_fechar_periodos).pack(side="right", padx=4)
        self.pesp_periodos_rows = []

        # Botões topo
        top_bar = tk.Frame(inp, bg=COLOR_BG)
        top_bar.pack(fill="x", pady=(0, 10))
        ttk.Button(top_bar, text="+ Competência", style="BCBSmall.TButton",
                  command=self._pesp_add_row).pack(side="left", padx=(0, 4))
        ttk.Button(top_bar, text="Importar CSV…", style="BCBSmall.TButton",
                  command=lambda: self._pesp_import("csv")).pack(side="left", padx=2)
        if HAS_XLSX:
            ttk.Button(top_bar, text="Importar XLSX…", style="BCBSmall.TButton",
                      command=lambda: self._pesp_import("xlsx")).pack(side="left", padx=2)
        ttk.Button(top_bar, text="Limpar tudo", style="BCBSmall.TButton",
                  command=self._pesp_clear).pack(side="left", padx=(8, 2))
        self.btn_pesp_calc = ttk.Button(top_bar, text="Calcular",
                                        style="BCB.TButton", command=self._pesp_calc)
        self.btn_pesp_calc.pack(side="right", padx=2)

        # Tabela competências
        comp_frame = _cartao(inp, "Competências")
        comp_frame.pack(fill="x", pady=(0, 10))
        self.pesp_cab = _Cabecalho(
            comp_frame, ["#", "Competência", "Descrição", "Base de cálculo (R$)"],
            [2, 20, 28, 20])
        self.pesp_cab.pack(fill="x")
        canvas_frame = tk.Frame(comp_frame, bg=COLOR_PANEL)
        canvas_frame.pack(fill="x")
        self.pesp_canvas = tk.Canvas(canvas_frame, bg=COLOR_PANEL,
                                    height=118, highlightthickness=0)
        self.pesp_canvas.pack(side="left", fill="x", expand=True)
        vsb = ttk.Scrollbar(canvas_frame, orient="vertical",
                           command=self.pesp_canvas.yview)
        vsb.pack(side="right", fill="y")
        self.pesp_canvas.configure(yscrollcommand=vsb.set)
        self.pesp_rows_frame = tk.Frame(self.pesp_canvas, bg=COLOR_PANEL)
        self.pesp_canvas.create_window((0, 0), window=self.pesp_rows_frame, anchor="nw")
        self.pesp_rows_frame.bind(
            "<Configure>",
            lambda e: self.pesp_canvas.configure(scrollregion=self.pesp_canvas.bbox("all")))
        self.pesp_rows = []
        for _ in range(3):
            self._pesp_add_row()

        # Resultado
        result_frame = _cartao(res, "Resultado — Patronais Especial e Extraordinária")
        result_frame.pack(fill="both", expand=True)
        toolbar = tk.Frame(result_frame, bg=COLOR_PANEL)
        toolbar.pack(fill="x", pady=(0, 8))
        self.lbl_pesp_status = tk.Label(toolbar, text="", bg=COLOR_PANEL,
                                        fg=COLOR_SUBTLE, font=F(9))
        self.lbl_pesp_status.pack(side="bottom", anchor="w", pady=(6, 0))
        ttk.Button(toolbar, text="Exportar CSV…", style="BCBSmall.TButton",
                  command=lambda: self._pesp_export("csv")).pack(side="right", padx=2)
        if HAS_XLSX:
            ttk.Button(toolbar, text="Exportar XLSX…", style="BCBSmall.TButton",
                      command=lambda: self._pesp_export("xlsx")).pack(side="right", padx=2)
        if HAS_PDF:
            ttk.Button(toolbar, text="Exportar PDF…", style="BCBSmall.TButton",
                      command=lambda: self._pesp_export("pdf")).pack(side="right", padx=2)
        tv_frame = tk.Frame(result_frame, bg=COLOR_PANEL)
        tv_frame.pack(fill="both", expand=True)
        self.pesp_tree_frame = tv_frame
        self._pesp_build_tree(eh_selic=False)
        self.pesp_resultado = None
        self._pesp_toggle_venc_state()
        self._pesp_atualizar_status_periodos()

    def _pesp_build_tree(self, eh_selic):
        for w in self.pesp_tree_frame.winfo_children():
            w.destroy()
        if eh_selic:
            columns = ("comp", "desc", "base", "venc", "fator",
                      "dev_seg", "atu_seg", "j_seg", "m_seg", "t_seg",
                      "dev_pat", "atu_pat", "j_pat", "m_pat", "t_pat",
                      "geral", "sit")
            headings = {
                "comp": "Competência", "desc": "Descr.", "base": "Base",
                "venc": "Venc.", "fator": "Fator Selic",
                "dev_seg": "Dev.Esp", "atu_seg": "Atu.Esp",
                "j_seg": "1%Esp", "m_seg": "Multa Esp", "t_seg": "Total Esp",
                "dev_pat": "Dev.Extr", "atu_pat": "Atu.Extr",
                "j_pat": "1%Extr", "m_pat": "Multa Extr", "t_pat": "Total Extr",
                "geral": "Total Geral", "sit": "Situação"}
            widths = {"comp": 90, "desc": 100, "base": 80, "venc": 80,
                     "fator": 80, "dev_seg": 70, "atu_seg": 75, "j_seg": 60,
                     "m_seg": 65, "t_seg": 80, "dev_pat": 70, "atu_pat": 75,
                     "j_pat": 60, "m_pat": 65, "t_pat": 80, "geral": 90, "sit": 80}
        else:
            columns = ("comp", "desc", "base", "venc", "fator", "meses",
                      "dev_seg", "atu_seg", "j_seg", "t_seg",
                      "dev_pat", "atu_pat", "j_pat", "t_pat", "geral", "sit")
            headings = {
                "comp": "Competência", "desc": "Descr.", "base": "Base",
                "venc": "Venc.", "fator": "Fator Índice", "meses": "Meses",
                "dev_seg": "Dev.Esp", "atu_seg": "Atu.Esp",
                "j_seg": "Juros Esp", "t_seg": "Total Esp",
                "dev_pat": "Dev.Extr", "atu_pat": "Atu.Extr",
                "j_pat": "Juros Extr", "t_pat": "Total Extr",
                "geral": "Total Geral", "sit": "Situação"}
            widths = {"comp": 100, "desc": 110, "base": 80, "venc": 80,
                     "fator": 85, "meses": 50, "dev_seg": 75, "atu_seg": 80,
                     "j_seg": 70, "t_seg": 85, "dev_pat": 75, "atu_pat": 80,
                     "j_pat": 70, "t_pat": 85, "geral": 95, "sit": 90}
        self.pesp_tree = ttk.Treeview(self.pesp_tree_frame, columns=columns,
                                      show="headings", style="BCB.Treeview", height=10)
        for c in columns:
            self.pesp_tree.heading(c, text=headings[c])
            anchor = "w" if c in ("desc", "sit") else "e"
            self.pesp_tree.column(c, width=int(widths[c] * _ESCALA_FONTE),
                                  anchor=anchor)
        vsb = ttk.Scrollbar(self.pesp_tree_frame, orient="vertical",
                           command=self.pesp_tree.yview)
        hsb = ttk.Scrollbar(self.pesp_tree_frame, orient="horizontal",
                           command=self.pesp_tree.xview)
        self.pesp_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.pesp_tree.pack(side="left", fill="both", expand=True)
        self.pesp_tree.tag_configure("totais", background="#dde7f0",
                                    foreground=COLOR_BCB_BLUE, font=F(9, "bold"))
        self.pesp_tree.tag_configure("alt", background=COLOR_TABLE_ALT)
        self.pesp_tree.tag_configure("honor", background="#FFF9E0",
                                    foreground="#9C7700", font=F(9, "bold"))

    def _pesp_toggle_venc_state(self):
        st = "disabled" if self.pesp_ultimo_var.get() else "normal"
        try:
            self.e_pesp_diavenc.configure(state=st)
        except Exception:
            pass

    def _pesp_toggle_esp_state(self):
        st = "normal" if self.pesp_incl_esp_var.get() else "disabled"
        self.e_pesp_aliqesp.configure(state=st)

    def _pesp_toggle_ext_state(self):
        st = "normal" if self.pesp_incl_ext_var.get() else "disabled"
        self.e_pesp_aliqext.configure(state=st)
        self.btn_pesp_periodos.configure(state=("normal" if self.pesp_incl_ext_var.get() else "disabled"))

    def _pesp_toggle_honor_state(self):
        self.e_pesp_honor_pct.configure(
            state="normal" if self.pesp_honor_var.get() else "disabled")

    def _pesp_toggle_selic_fields(self, event=None):
        is_selic = self.cb_pesp_indice.get() == "SELIC"
        self.lbl_pesp_multa_hint.config(
            text="% (teto da multa Selic)" if is_selic else "% (não usado p/ índice mensal)")
        self.lbl_pesp_multadia_hint.config(
            text="% a.d.  (só Selic)" if is_selic else "% a.d.  (não usado p/ índice mensal)")

    def _pesp_abrir_periodos(self):
        if not self.pesp_periodos_rows:
            self._pesp_add_periodo()
        win = self._pesp_periodos_win
        win.deiconify()
        win.transient(self)
        win.update_idletasks()
        try:
            rw, rh = win.winfo_reqwidth(), win.winfo_reqheight()
            x = self.winfo_rootx() + (self.winfo_width() - rw) // 2
            y = self.winfo_rooty() + 120
            win.geometry(f"{rw}x{rh}+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass
        win.lift()
        win.focus_set()

    def _pesp_fechar_periodos(self):
        try:
            self._pesp_periodos_win.withdraw()
        except Exception:
            pass
        self._pesp_atualizar_status_periodos()

    def _pesp_atualizar_status_periodos(self):
        lbl = getattr(self, "_pesp_periodos_status", None)
        if lbl is None:
            return
        n = len([r for r in getattr(self, "pesp_periodos_rows", [])])
        if n:
            lbl.config(text=f"✓ {n} ano(s) configurado(s)", fg=COLOR_VERDE)
        else:
            lbl.config(text="(usando alíquota padrão da Extraordinária)", fg=COLOR_SUBTLE)

    def _pesp_add_periodo(self, ini="", fim="", aliq=""):
        row_frame = tk.Frame(self._pesp_periodos_rows_frame, bg=COLOR_PANEL)
        row_frame.pack(fill="x", pady=2)
        e_ini = _entry_make(row_frame, width=12, placeholder="AAAA")
        e_ini.pack(side="left", padx=(4, 2))
        if ini:
            _entry_set(e_ini, ini)
        e_fim = _entry_make(row_frame, width=22, placeholder="AAAA")
        e_fim.pack(side="left", padx=2)
        if fim:
            _entry_set(e_fim, fim)
        e_aliq = _entry_make(row_frame, width=14, placeholder="0")
        e_aliq.pack(side="left", padx=(8, 2))
        if aliq:
            _entry_set(e_aliq, aliq)
        tk.Label(row_frame, text="%", bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                 font=F(9)).pack(side="left")
        row_data = {"frame": row_frame, "ini": e_ini, "fim": e_fim, "aliq": e_aliq}
        def remove_row(rd=row_data):
            rd["frame"].destroy()
            if rd in self.pesp_periodos_rows:
                self.pesp_periodos_rows.remove(rd)
            self._pesp_atualizar_status_periodos()
        _botao_remover(row_frame, remove_row).pack(side="left", padx=6)
        self.pesp_periodos_rows.append(row_data)
        self._pesp_periodos_cab.alinhar([e_ini, e_fim, e_aliq])
        self._pesp_atualizar_status_periodos()

    def _pesp_add_row(self, competencia="", descricao="", base=""):
        rowf = tk.Frame(self.pesp_rows_frame, bg=COLOR_PANEL)
        rowf.pack(fill="x", pady=2)
        num = len(self.pesp_rows) + 1
        lbl = tk.Label(rowf, text=str(num), bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                      font=F(9), width=4)
        lbl.pack(side="left", padx=2)
        e_comp = _entry_make(rowf, width=20, placeholder="MM/AAAA")
        e_comp.pack(side="left", padx=3)
        _mask_month_year(e_comp)
        if competencia:
            _entry_set(e_comp, competencia)
        e_desc = _entry_make(rowf, width=28, placeholder="(opcional)")
        e_desc.pack(side="left", padx=3)
        if descricao:
            _entry_set(e_desc, descricao)
        e_base = _entry_make(rowf, width=20, placeholder="0,00")
        e_base.pack(side="left", padx=3)
        _bind_valor_format(e_base)
        if base:
            _entry_set(e_base, base)
        row_data = {"frame": rowf, "lbl": lbl, "comp": e_comp, "desc": e_desc, "base": e_base}
        btn_rm = _botao_remover(rowf, lambda r=row_data: self._pesp_remove_row(r))
        btn_rm.pack(side="left", padx=4)
        row_data["btn_rm"] = btn_rm
        self.pesp_rows.append(row_data)
        self.pesp_cab.alinhar([lbl, e_comp, e_desc, e_base])

    def _pesp_remove_row(self, row_data):
        row_data["frame"].destroy()
        self.pesp_rows.remove(row_data)
        for i, r in enumerate(self.pesp_rows, start=1):
            r["lbl"].config(text=str(i))

    def _pesp_clear(self):
        if not messagebox.askyesno("Limpar", "Remover todas as competências?"):
            return
        for r in list(self.pesp_rows):
            r["frame"].destroy()
        self.pesp_rows.clear()
        if hasattr(self, "pesp_tree"):
            for item in self.pesp_tree.get_children():
                self.pesp_tree.delete(item)
        self.pesp_resultado = None
        self.lbl_pesp_status.config(text="")

    def _pesp_import(self, fmt):
        if fmt == "csv":
            path = filedialog.askopenfilename(
                title="Importar Competências (CSV)",
                filetypes=[("CSV", "*.csv"), ("Todos", "*.*")])
        else:
            path = filedialog.askopenfilename(
                title="Importar Competências (XLSX)",
                filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")])
        if not path:
            return
        try:
            linhas = importar_csv_demo(path) if fmt == "csv" else importar_xlsx_demo(path)
        except Exception as e:
            messagebox.showerror("Erro ao importar", str(e))
            return
        if not linhas:
            messagebox.showwarning("Importação",
                "Nenhuma competência encontrada. Verifique o cabeçalho: "
                "Competência, Descrição, Base de Cálculo.")
            return
        for r in list(self.pesp_rows):
            r["frame"].destroy()
        self.pesp_rows.clear()
        for linha in linhas:
            self._pesp_add_row(competencia=linha.get("competencia", ""),
                               descricao=linha.get("descricao", ""),
                               base=linha.get("base", ""))
        self.lbl_pesp_status.config(
            text=f"✓ {len(linhas)} competência(s) importada(s) de {os.path.basename(path)}")

    def _pesp_export(self, fmt):
        if not self.pesp_resultado:
            messagebox.showwarning("Exportar", "Calcule primeiro.")
            return
        if fmt == "csv":
            path = filedialog.asksaveasfilename(
                title="Salvar CSV", defaultextension=".csv",
                filetypes=[("CSV", "*.csv")], initialfile="patronais_esp_ext.csv")
        elif fmt == "xlsx":
            path = filedialog.asksaveasfilename(
                title="Salvar XLSX", defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")], initialfile="patronais_esp_ext.xlsx")
        elif fmt == "pdf":
            path = filedialog.asksaveasfilename(
                title="Salvar PDF", defaultextension=".pdf",
                filetypes=[("PDF", "*.pdf")], initialfile="patronais_esp_ext.pdf")
        else:
            return
        if not path:
            return
        try:
            dp = self._coletar_dados_processo("pesp")
            if fmt == "csv":
                exportar_csv_demo(path, self.pesp_resultado)
            elif fmt == "xlsx":
                exportar_xlsx_demo(path, self.pesp_resultado, dados_processo=dp)
            elif fmt == "pdf":
                exportar_pdf_demo(path, self.pesp_resultado, dados_processo=dp)
            messagebox.showinfo("Exportar", f"Arquivo salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro ao exportar", str(e))

    def _pesp_calc(self):
        indice_key = self.cb_pesp_indice.get()
        data_atu = parse_date_br(_entry_value(self.e_pesp_dataatu))
        if not data_atu:
            return messagebox.showerror("Validação",
                "Data de Atualização inválida. Use DD/MM/AAAA.")
        if data_atu.year < 1990 or data_atu.year > 2100:
            return messagebox.showerror("Validação",
                f"Data de Atualização com ano implausível ({data_atu.year}).")

        incl_esp = bool(self.pesp_incl_esp_var.get())
        incl_ext = bool(self.pesp_incl_ext_var.get())
        if not incl_esp and not incl_ext:
            return messagebox.showerror("Validação",
                "Selecione ao menos uma patronal (Especial e/ou Extraordinária).")

        def _pct(entry, nome, default=None):
            v = _entry_value(entry).strip()
            if not v:
                if default is not None:
                    return Decimal(default) / Decimal("100")
                raise ValueError(f"O campo '{nome}' está vazio.")
            try:
                return Decimal(v.replace(",", ".")) / Decimal("100")
            except Exception:
                raise ValueError(f"O campo '{nome}' tem valor inválido: '{v}'.")

        try:
            aliq_esp = _pct(self.e_pesp_aliqesp, "Alíquota Especial", default="6") if incl_esp else Decimal("0")
            aliq_ext = _pct(self.e_pesp_aliqext, "Alíq. padrão Extraordinária", default="0") if incl_ext else Decimal("0")
            juros_mes = _pct(self.e_pesp_juros_mes, "Juros Mensais", default="1")
            multa_dia = _pct(self.e_pesp_multa_dia, "Multa Diária", default="0.33")
            multa_lim = _pct(self.e_pesp_multa, "Limite Multa", default="20")
        except ValueError as e:
            return messagebox.showerror("Validação", str(e))

        usar_ultimo = bool(self.pesp_ultimo_var.get())
        dia_venc = 5
        if not usar_ultimo:
            dia_str = _entry_value(self.e_pesp_diavenc).strip() or "5"
            try:
                dia_venc = int(dia_str)
            except Exception:
                return messagebox.showerror("Validação",
                    f"Dia do Vencimento inválido: '{dia_str}'. Use inteiro de 1 a 31.")
            if dia_venc < 1 or dia_venc > 31:
                return messagebox.showerror("Validação",
                    "Dia do Vencimento deve ser entre 1 e 31.")

        aplicar_honor = bool(self.pesp_honor_var.get())
        honor_pct = Decimal("0")
        if aplicar_honor:
            try:
                honor_pct = _pct(self.e_pesp_honor_pct, "Honorários", default="10")
            except ValueError as e:
                return messagebox.showerror("Validação", str(e))

        # Períodos (alíquotas da Extraordinária por ano)
        periodos_cfg = []
        if incl_ext:
            for r in self.pesp_periodos_rows:
                ai = _entry_value(r["ini"]).strip()
                af = _entry_value(r["fim"]).strip()
                aq = _entry_value(r["aliq"]).strip()
                if not ai or not aq:
                    continue
                try:
                    y1 = int(ai)
                    y2 = int(af) if af else None
                except Exception:
                    return messagebox.showerror("Validação",
                        f"Ano inválido na tabela de alíquotas: '{ai}'/'{af}'.")
                try:
                    alq = Decimal(aq.replace(",", ".")) / Decimal("100")
                except Exception:
                    return messagebox.showerror("Validação",
                        f"Alíquota da Extraordinária inválida: '{aq}'.")
                d_ini = date(y1, 1, 1)
                d_fim = date(y2, 12, 31) if y2 else None
                periodos_cfg.append({"data_ini": d_ini, "data_fim": d_fim, "aliq_pat": alq})

        competencias = []
        for i, r in enumerate(self.pesp_rows, start=1):
            comp = _entry_value(r["comp"]).strip()
            desc = _entry_value(r["desc"]).strip()
            base_raw = _entry_value(r["base"]).strip()
            if not any([comp, desc, base_raw]):
                continue
            my = parse_month_year(comp)
            if not my:
                return messagebox.showerror("Validação",
                    f"Linha {i}: competência inválida ('{comp}'). Use MM/AAAA.")
            try:
                base = parse_valor_br(base_raw)
                if base is None:
                    raise ValueError()
            except Exception:
                return messagebox.showerror("Validação",
                    f"Linha {i}: base de cálculo inválida ('{base_raw}').")
            competencias.append({"mes": my[0], "ano": my[1],
                                 "descricao": desc, "base_calculo": base})
        if not competencias:
            return messagebox.showwarning("Cálculo", "Adicione ao menos uma competência.")

        config = {
            "indice_key": indice_key,
            "data_atualizacao": data_atu,
            "aliquota_especial": aliq_esp,
            "aliquota_extraordinaria": aliq_ext,
            "incluir_especial": incl_esp,
            "incluir_extraordinaria": incl_ext,
            "usar_ultimo_dia_venc": usar_ultimo,
            "dia_vencimento": dia_venc,
            "juros_mensais_pct": juros_mes,
            "multa_diaria_pct": multa_dia,
            "multa_limite_pct": multa_lim,
            "aplicar_honorarios": aplicar_honor,
            "honorarios_pct": honor_pct,
            "periodos_aliquota": periodos_cfg,
        }

        self.btn_pesp_calc.config(state="disabled")
        self.lbl_pesp_status.config(text="Calculando...")
        self._pesp_build_tree(eh_selic=(indice_key == "SELIC"))
        limpar_cache_api()

        def progress(msg):
            self.after(0, lambda: self.lbl_pesp_status.config(text=msg))

        def worker():
            try:
                res = calcular_patronais_esp_ext(config, competencias, progress_cb=progress)
                self.after(0, lambda: self._render_pesp_results(res))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: messagebox.showerror("Erro no cálculo", err))
            finally:
                self.after(0, lambda: self.btn_pesp_calc.config(state="normal"))
        threading.Thread(target=worker, daemon=True).start()

    def _render_pesp_results(self, res):
        self.pesp_resultado = res
        eh_selic = res["config"]["indice_key"] == "SELIC"
        for item in self.pesp_tree.get_children():
            self.pesp_tree.delete(item)
        for i, l in enumerate(res["linhas"]):
            tag = "alt" if i % 2 == 1 else ""
            if eh_selic:
                values = (l["competencia"], l["descricao"][:18], fmt_brl(l["base"]),
                    l["vencimento"].strftime("%d/%m/%y"), fmt_fator(l["fator"]),
                    fmt_brl(l["valor_devido_seg"]), fmt_brl(l["valor_atual_seg"]),
                    fmt_brl(l["juros_seg"]), fmt_brl(l["multa_seg"]), fmt_brl(l["total_seg"]),
                    fmt_brl(l["valor_devido_pat"]), fmt_brl(l["valor_atual_pat"]),
                    fmt_brl(l["juros_pat"]), fmt_brl(l["multa_pat"]), fmt_brl(l["total_pat"]),
                    fmt_brl(l["total_geral"]), l["situacao"])
            else:
                values = (l["competencia"], l["descricao"][:18], fmt_brl(l["base"]),
                    l["vencimento"].strftime("%d/%m/%y"), fmt_fator(l["fator"]),
                    f"{float(l['meses_atraso']):.2f}".replace(".", ","),
                    fmt_brl(l["valor_devido_seg"]), fmt_brl(l["valor_atual_seg"]),
                    fmt_brl(l["juros_seg"]), fmt_brl(l["total_seg"]),
                    fmt_brl(l["valor_devido_pat"]), fmt_brl(l["valor_atual_pat"]),
                    fmt_brl(l["juros_pat"]), fmt_brl(l["total_pat"]),
                    fmt_brl(l["total_geral"]), l["situacao"])
            self.pesp_tree.insert("", "end", values=values, tags=(tag,))
        t = res["totais"]
        if eh_selic:
            tot_values = ("TOTAIS", "", fmt_brl(t["base_total"]), "", "",
                fmt_brl(t["valor_devido_seg"]), fmt_brl(t["valor_atual_seg"]),
                fmt_brl(t["juros_seg"]), fmt_brl(t["multa_seg"]), fmt_brl(t["total_seg"]),
                fmt_brl(t["valor_devido_pat"]), fmt_brl(t["valor_atual_pat"]),
                fmt_brl(t["juros_pat"]), fmt_brl(t["multa_pat"]), fmt_brl(t["total_pat"]),
                fmt_brl(t["total_geral"]), "")
        else:
            tot_values = ("TOTAIS", "", fmt_brl(t["base_total"]), "", "", "",
                fmt_brl(t["valor_devido_seg"]), fmt_brl(t["valor_atual_seg"]),
                fmt_brl(t["juros_seg"]), fmt_brl(t["total_seg"]),
                fmt_brl(t["valor_devido_pat"]), fmt_brl(t["valor_atual_pat"]),
                fmt_brl(t["juros_pat"]), fmt_brl(t["total_pat"]),
                fmt_brl(t["total_geral"]), "")
        self.pesp_tree.insert("", "end", values=tot_values, tags=("totais",))
        if t.get("aplicar_honorarios") and t.get("honorarios", Decimal("0")) > 0:
            n_cols = len(self.pesp_tree["columns"])
            pct = float(t["honorarios_pct"]) * 100
            vhon = [""] * n_cols
            vhon[0] = f"HONORÁRIOS ({pct:.1f}% sobre o total)".replace(".", ",")
            vhon[-2] = fmt_brl(t["honorarios"])
            self.pesp_tree.insert("", "end", values=vhon, tags=("honor",))
            vtot = [""] * n_cols
            vtot[0] = "TOTAL + HONORÁRIOS"
            vtot[-2] = fmt_brl(t["total_com_honorarios"])
            self.pesp_tree.insert("", "end", values=vtot, tags=("totais",))
        if t.get("aplicar_honorarios") and t.get("honorarios", Decimal("0")) > 0:
            status_txt = (f"✓ Calculado ({t['qtd_competencias']} competências)  ·  "
                         f"Total: R$ {fmt_brl(t['total_geral'])}  +  Honor.: "
                         f"R$ {fmt_brl(t['honorarios'])}  =  R$ {fmt_brl(t['total_com_honorarios'])}")
        else:
            status_txt = (f"✓ Calculado ({t['qtd_competencias']} competências)  ·  "
                         f"TOTAL GERAL: R$ {fmt_brl(t['total_geral'])}")
        self.lbl_pesp_status.config(text=status_txt)
        self._mostrar_resultado(self.pesp_tree_frame.master)

    # ================================================================
    # Tab: Cobrança Amigável
    # ================================================================
    def _build_cobranca_tab(self):
        tab_outer = ttk.Frame(self.notebook, style="BCB.TFrame")
        self.notebook.add(tab_outer, text="Cobrança Amigável")

        # Página rolável, para que em telas menores o usuário consiga rolar
        # até o botão Calcular e o resultado.
        tab = self._pagina(tab_outer)

        # === Bloco: Débito ===
        deb_frame = _cartao(
            tab, "Débito Original",
            info="Atualização de débito único do termo (valor cheio) por IPCA, "
                 "com multa, juros, honorários e abatimentos opcionais.")
        deb_frame.pack(fill="x", pady=(0, 10))

        deb_inner = tk.Frame(deb_frame, bg=COLOR_PANEL)
        deb_inner.pack(fill="x")

        tk.Label(deb_inner, text="Data de Origem:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=0, column=0, sticky="e", padx=4)
        self.e_cob_data_origem = _entry_make(deb_inner, width=14,
                                            placeholder="DD/MM/AAAA")
        self.e_cob_data_origem.grid(row=0, column=1, sticky="w", padx=4)
        _mask_full_date(self.e_cob_data_origem)

        tk.Label(deb_inner, text="Valor Original (R$):", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=0, column=2, sticky="e", padx=(20, 4))
        self.e_cob_valor_origem = _entry_make(deb_inner, width=16,
                                             placeholder="0,00")
        self.e_cob_valor_origem.grid(row=0, column=3, sticky="w", padx=4)
        _bind_valor_format(self.e_cob_valor_origem)

        tk.Label(deb_inner, text="Data de Atualização:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=1, column=0, sticky="e", padx=4, pady=(8, 0))
        self.e_cob_data_atual = _entry_make(deb_inner, width=14,
                                           placeholder="DD/MM/AAAA")
        self.e_cob_data_atual.grid(row=1, column=1, sticky="w", padx=4, pady=(8, 0))
        _mask_full_date(self.e_cob_data_atual)
        _entry_set(self.e_cob_data_atual, date.today().strftime("%d/%m/%Y"))

        tk.Label(deb_inner, text="Índice:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=1, column=2, sticky="e", padx=(20, 4), pady=(8, 0))
        self.cb_cob_indice = ttk.Combobox(
            deb_inner, values=["IPCA", "IGP-M", "IGP-DI", "INPC",
                              "IPCA-E", "IPC-BR", "IPC-SP"],
            state="readonly", width=10)
        self.cb_cob_indice.set("IPCA")
        self.cb_cob_indice.grid(row=1, column=3, sticky="w", padx=4, pady=(8, 0))

        # === Bloco: Várias competências (opcional) ===
        comp_frame = _cartao(
            tab, "Débito em várias competências (opcional)",
            info="Quando marcado, cada competência é tratada individualmente: "
                 "corrigida pelo IPCA da sua própria data até a Data de Atualização "
                 "e com juros calculados em MESES INTEIROS (igual ao SEI). "
                 "Importante: digite na Data de Atualização a data exata do "
                 "relatório/cálculo, pois é ela que define os meses de juros.")
        comp_frame.pack(fill="x", pady=(0, 10))
        comp_inner = tk.Frame(comp_frame, bg=COLOR_PANEL)
        comp_inner.pack(fill="x")
        comp_inner.columnconfigure(0, minsize=740)   # largura da tabela

        self.cob_multimes_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            comp_inner, text="Lançar débito em várias competências (mês a mês)",
            variable=self.cob_multimes_var,
            command=self._cob_toggle_multimes).grid(
            row=0, column=0, sticky="w", padx=4, columnspan=3)

        # Cabeçalho da tabela
        self.cob_comp_header = _Cabecalho(
            comp_inner, ["#", "Competência", "Descrição", "Valor (R$)"],
            [2, 22, 26, 14])
        self.cob_comp_header.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 0))

        self.cob_comp_rows_frame = tk.Frame(comp_inner, bg=COLOR_PANEL)
        self.cob_comp_rows_frame.grid(row=3, column=0, columnspan=3, sticky="ew")
        self.cob_comp_rows = []

        self.btn_cob_add_comp = ttk.Button(
            comp_inner, text="+ Adicionar competência",
            style="BCBSmall.TButton", command=self._cob_add_comp_row)
        self.btn_cob_add_comp.grid(row=4, column=0, sticky="w", padx=4, pady=(4, 0))

        # Estado inicial: tabela desabilitada (modo débito único)
        self._cob_toggle_multimes()

        # === Bloco: Multa ===
        multa_frame = _cartao(tab, "Multa")
        multa_frame.pack(fill="x", pady=(0, 10))
        multa_inner = tk.Frame(multa_frame, bg=COLOR_PANEL)
        multa_inner.pack(fill="x")

        self.cob_multa_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(multa_inner, text="Aplicar multa",
                      variable=self.cob_multa_var,
                      command=self._cob_toggle_multa).grid(
            row=0, column=0, sticky="w", padx=4)

        self.e_cob_multa_pct = _entry_make(multa_inner, width=6, placeholder="10")
        self.e_cob_multa_pct.grid(row=0, column=1, sticky="w", padx=4)
        _entry_set(self.e_cob_multa_pct, "10")
        self.e_cob_multa_pct.configure(state="disabled")
        tk.Label(multa_inner, text="% sobre:", bg=COLOR_PANEL,
                fg=COLOR_SUBTLE, font=F(9)).grid(
            row=0, column=2, sticky="w", padx=(0, 4))

        self.cob_multa_sobre = tk.StringVar(value="atualizado")
        self.rb_multa_atu = ttk.Radiobutton(
            multa_inner, text="Valor atualizado",
            variable=self.cob_multa_sobre, value="atualizado",
            state="disabled")
        self.rb_multa_atu.grid(row=0, column=3, sticky="w", padx=4)
        self.rb_multa_ori = ttk.Radiobutton(
            multa_inner, text="Valor original",
            variable=self.cob_multa_sobre, value="original",
            state="disabled")
        self.rb_multa_ori.grid(row=0, column=4, sticky="w", padx=4)

        # === Bloco: Juros ===
        juros_frame = _cartao(
            tab, "Juros de Mora",
            info="Juros de mora habilitados por padrão. Correm a partir da "
                 "Data de Notificação (Portaria IPREM 51/2022, art. 28), 1% a cada "
                 "mês COMPLETO (ex.: notificado em 13/11 → 1% a partir de 13/12). "
                 "Se ainda não houve notificação formal, desmarque ou selecione "
                 "\"Data de origem do débito\".")
        juros_frame.pack(fill="x", pady=(0, 10))
        juros_inner = tk.Frame(juros_frame, bg=COLOR_PANEL)
        juros_inner.pack(fill="x")

        self.cob_juros_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(juros_inner, text="Aplicar juros",
                      variable=self.cob_juros_var,
                      command=self._cob_toggle_juros).grid(
            row=0, column=0, sticky="w", padx=4)

        self.e_cob_juros_pct = _entry_make(juros_inner, width=6, placeholder="1")
        self.e_cob_juros_pct.grid(row=0, column=1, sticky="w", padx=4)
        _entry_set(self.e_cob_juros_pct, "1")
        tk.Label(juros_inner, text="% a.m.  a partir de:", bg=COLOR_PANEL,
                fg=COLOR_SUBTLE, font=F(9)).grid(
            row=0, column=2, sticky="w", padx=(0, 4))

        self.cob_juros_desde = tk.StringVar(value="notificacao")
        self.rb_juros_notif = ttk.Radiobutton(
            juros_inner, text="Data de Notificação:",
            variable=self.cob_juros_desde, value="notificacao")
        self.rb_juros_notif.grid(row=0, column=3, sticky="w", padx=4)
        self.e_cob_data_notif = _entry_make(juros_inner, width=14,
                                           placeholder="DD/MM/AAAA")
        self.e_cob_data_notif.grid(row=0, column=4, sticky="w", padx=4)
        _mask_full_date(self.e_cob_data_notif)
        self.rb_juros_orig = ttk.Radiobutton(
            juros_inner, text="Data de origem do débito",
            variable=self.cob_juros_desde, value="origem")
        self.rb_juros_orig.grid(row=0, column=5, sticky="w", padx=4)

        # === Bloco: Honorários ===
        honor_frame = _cartao(tab, "Honorários")
        honor_frame.pack(fill="x", pady=(0, 10))
        honor_inner = tk.Frame(honor_frame, bg=COLOR_PANEL)
        honor_inner.pack(fill="x")

        self.cob_honor_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(honor_inner, text="Aplicar honorários",
                      variable=self.cob_honor_var,
                      command=self._cob_toggle_honor).grid(
            row=0, column=0, sticky="w", padx=4)
        self.e_cob_honor_pct = _entry_make(honor_inner, width=6, placeholder="10")
        self.e_cob_honor_pct.grid(row=0, column=1, sticky="w", padx=4)
        _entry_set(self.e_cob_honor_pct, "10")
        self.e_cob_honor_pct.configure(state="disabled")
        tk.Label(honor_inner, text="% sobre subtotal (atualizado + multa + juros)",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
            row=0, column=2, sticky="w", padx=(0, 4))

        # === Bloco: Abatimentos (parcelas + 13º) ===
        abat_frame = _cartao(tab, "Abatimentos (opcionais)")
        abat_frame.pack(fill="x", pady=(0, 10))
        abat_inner = tk.Frame(abat_frame, bg=COLOR_PANEL)
        abat_inner.pack(fill="x")

        # Parcelas pagas
        self.cob_parcelas_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(abat_inner, text="Abater parcelas pagas",
                      variable=self.cob_parcelas_var,
                      command=self._cob_toggle_parcelas).grid(
            row=0, column=0, sticky="w", padx=4)

        self.cob_parcelas_corrigir = tk.StringVar(value="sim")
        self.rb_parc_sim = ttk.Radiobutton(
            abat_inner, text="Corrigir cada parcela (IPCA da data de pgto)",
            variable=self.cob_parcelas_corrigir, value="sim",
            state="disabled")
        self.rb_parc_sim.grid(row=0, column=1, sticky="w", padx=(20, 4))
        self.rb_parc_nao = ttk.Radiobutton(
            abat_inner, text="Soma simples (sem correção)",
            variable=self.cob_parcelas_corrigir, value="nao",
            state="disabled")
        self.rb_parc_nao.grid(row=0, column=2, sticky="w", padx=4)

        # Tabelinha de parcelas
        self.parc_frame = tk.Frame(abat_inner, bg=COLOR_PANEL)
        self.parc_frame.grid(row=1, column=0, columnspan=3, sticky="ew",
                            padx=4, pady=(6, 0))

        self.parc_cab = _Cabecalho(
            self.parc_frame, ["#", "Data de pagamento", "Valor (R$)"], [2, 24, 14])
        self.parc_cab.pack(fill="x")

        self.parc_rows_frame = tk.Frame(self.parc_frame, bg=COLOR_PANEL)
        self.parc_rows_frame.pack(fill="x")
        self.cob_parcelas = []  # lista de dicts {data, valor, frame, lbl}

        btn_parc = tk.Frame(self.parc_frame, bg=COLOR_PANEL)
        btn_parc.pack(fill="x", pady=(2, 0))
        self.btn_add_parc = ttk.Button(btn_parc, text="+ Adicionar parcela",
                                       style="BCBSmall.TButton",
                                       command=self._cob_add_parcela)
        self.btn_add_parc.pack(side="left")
        self._cob_toggle_parcelas()   # começa escondida

        # Linha 2: 13º crédito
        sep = ttk.Separator(abat_inner, orient="horizontal")
        sep.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(8, 6))

        self.cob_c13_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(abat_inner, text="13º Salário (mesmo índice do débito)",
                      variable=self.cob_c13_var,
                      command=self._cob_toggle_c13).grid(
            row=3, column=0, sticky="w", padx=4)
        c13_inner = tk.Frame(abat_inner, bg=COLOR_PANEL)
        c13_inner.grid(row=3, column=1, columnspan=2, sticky="w", padx=4)
        c13_campos = tk.Frame(abat_inner, bg=COLOR_PANEL)
        c13_campos.grid(row=4, column=1, columnspan=2, sticky="w", padx=4, pady=(4, 0))

        # Operação: Somar ou Subtrair
        self.cob_c13_op = tk.StringVar(value="subtrair")
        self.rb_c13_subtr = ttk.Radiobutton(
            c13_inner, text="Subtrair (−)", variable=self.cob_c13_op,
            value="subtrair", state="disabled")
        self.rb_c13_subtr.pack(side="left", padx=(0, 4))
        self.rb_c13_somar = ttk.Radiobutton(
            c13_inner, text="Somar (+)", variable=self.cob_c13_op,
            value="somar", state="disabled")
        self.rb_c13_somar.pack(side="left", padx=(0, 12))

        tk.Label(c13_campos, text="Data do Fato Gerador:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).pack(side="left")
        self.e_cob_c13_data = _entry_make(c13_campos, width=14,
                                         placeholder="DD/MM/AAAA")
        self.e_cob_c13_data.pack(side="left", padx=4)
        _mask_full_date(self.e_cob_c13_data)
        self.e_cob_c13_data.configure(state="disabled")
        tk.Label(c13_campos, text="Valor (R$):", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).pack(
            side="left", padx=(10, 4))
        self.e_cob_c13_valor = _entry_make(c13_campos, width=14, placeholder="0,00")
        self.e_cob_c13_valor.pack(side="left", padx=4)
        _bind_valor_format(self.e_cob_c13_valor)
        self.e_cob_c13_valor.configure(state="disabled")

        # === Botão Calcular ===
        btn_bar = tk.Frame(tab, bg=COLOR_BG)
        btn_bar.pack(fill="x", pady=(4, 4))
        self.btn_cob_calc = ttk.Button(btn_bar, text="Calcular cobrança",
                                       style="BCB.TButton",
                                       command=self._cob_calc)
        self.btn_cob_calc.pack(side="right")
        ttk.Button(btn_bar, text="Limpar tudo", style="BCBSecondary.TButton",
                  command=self._cob_clear).pack(side="right", padx=(0, 6))
        # Botão à esquerda: abrir simulador IRPF
        ttk.Button(btn_bar, text="Simulador IRPF (Receita Federal)",
                  style="BCBSecondary.TButton",
                  command=self._abrir_simulador_irpf).pack(side="left")

        # === Resultado ===
        self.cob_result_frame = tk.Frame(tab, bg=COLOR_BG)
        self.cob_result_frame.pack(fill="both", expand=True, pady=(4, 0))

        self.cob_resultado = None

    def _abrir_simulador_irpf(self):
        """Abre janela modal com o simulador de IRPF (alíquotas efetivas
        oficiais da Receita Federal). Resultado pode ser copiado para
        a área de transferência ou exportado em PDF."""
        win = tk.Toplevel(self)
        win.title("Simulador IRPF — Alíquota Efetiva (Receita Federal)")
        win.configure(bg=COLOR_PANEL)
        win.transient(self)
        win.grab_set()
        # Dimensiona a janela sem ultrapassar a tela (importante em notebooks,
        # onde 780 px de altura não cabem). Como o corpo já tem rolagem, o
        # conteúdo continua todo acessível.
        try:
            self.update_idletasks()
            sw = win.winfo_screenwidth()
            sh = win.winfo_screenheight()
            larg = min(760, max(640, sw - 80))
            alt = min(780, max(480, sh - 120))
            x = self.winfo_rootx() + 40
            y = self.winfo_rooty() + 20
            # Não deixar a janela nascer fora da tela
            if y + alt > sh:
                y = max(0, sh - alt - 40)
            if x + larg > sw:
                x = max(0, sw - larg - 20)
            win.geometry(f"{larg}x{alt}+{x}+{y}")
        except Exception:
            win.geometry("760x600")
        win.minsize(620, 460)

        # Cabeçalho azul
        hdr = tk.Frame(win, bg=COLOR_BCB_BLUE)
        hdr.pack(fill="x")
        tk.Label(hdr, text="Simulador de Alíquota Efetiva — IRPF",
                bg=COLOR_BCB_BLUE, fg="white",
                font=F(12, "bold"), padx=14, pady=10).pack(anchor="w")
        tk.Label(hdr, text="Reproduz o cálculo do simulador oficial da Receita "
                "Federal (https://www27.receita.fazenda.gov.br/simulador-irpf/). "
                "Usa as tabelas progressivas mensais publicadas em lei.",
                bg=COLOR_BCB_BLUE, fg="#cfe0f5",
                font=F(9), wraplength=680, justify="left",
                padx=14, pady=8).pack(anchor="w", pady=(0, 8))

        # Body rolável (Canvas + Scrollbar)
        outer = tk.Frame(win, bg=COLOR_PANEL)
        outer.pack(fill="both", expand=True)

        canvas = tk.Canvas(outer, bg=COLOR_PANEL, highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical",
                                  command=canvas.yview)
        body = tk.Frame(canvas, bg=COLOR_PANEL, padx=18, pady=14)

        body.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        body_window = canvas.create_window((0, 0), window=body, anchor="nw")

        def _resize_body(event):
            canvas.itemconfig(body_window, width=event.width)
        canvas.bind("<Configure>", _resize_body)

        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # === Bloco entradas ===
        ent_frame = _cartao(body, "Dados informados")
        ent_frame.pack(fill="x", pady=(0, 10))

        grid = tk.Frame(ent_frame, bg=COLOR_PANEL)
        grid.pack(fill="x", padx=12, pady=10)

        # Ano e mês
        tk.Label(grid, text="Ano-calendário:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=0, column=0, sticky="e", padx=4, pady=4)
        anos_disp = ["2023", "2024", "2025", "2026"]
        self.cb_irpf_ano = ttk.Combobox(grid, values=anos_disp,
                                       state="readonly", width=10)
        self.cb_irpf_ano.set("2026")
        self.cb_irpf_ano.grid(row=0, column=1, sticky="w", padx=4, pady=4)

        tk.Label(grid, text="Mês:", bg=COLOR_PANEL,
                fg=COLOR_LABEL, font=F(10)).grid(
            row=0, column=2, sticky="e", padx=(20, 4), pady=4)
        meses_nomes = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio",
                      "Junho", "Julho", "Agosto", "Setembro", "Outubro",
                      "Novembro", "Dezembro"]
        self.cb_irpf_mes = ttk.Combobox(grid, values=meses_nomes,
                                       state="readonly", width=14)
        self.cb_irpf_mes.set(meses_nomes[date.today().month - 1])
        self.cb_irpf_mes.grid(row=0, column=3, sticky="w", padx=4, pady=4)

        # Rendimentos
        tk.Label(grid, text="1. Rendimentos tributáveis:",
                bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(
            row=1, column=0, columnspan=2, sticky="e", padx=4, pady=4)
        self.e_irpf_rend = _entry_make(grid, width=16, placeholder="0,00")
        self.e_irpf_rend.grid(row=1, column=2, columnspan=2,
                             sticky="w", padx=4, pady=4)
        _bind_valor_format(self.e_irpf_rend)
        tk.Label(grid,
                text="(salário, pensão etc — sem incluir parcela isenta de aposentado 65+)",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
            row=2, column=0, columnspan=4, sticky="w", padx=4)

        # Linha divisória
        ttk.Separator(grid, orient="horizontal").grid(
            row=3, column=0, columnspan=4, sticky="ew", pady=(8, 4))

        tk.Label(grid, text="2. Deduções", bg=COLOR_PANEL,
                fg=COLOR_BCB_BLUE, font=F(10, "bold")).grid(
            row=4, column=0, columnspan=4, sticky="w", padx=4, pady=(0, 4))

        # Previdência oficial
        tk.Label(grid, text="2.1 Previdência oficial:",
                bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(
            row=5, column=0, columnspan=2, sticky="e", padx=4, pady=2)
        self.e_irpf_prev = _entry_make(grid, width=16, placeholder="0,00")
        self.e_irpf_prev.grid(row=5, column=2, columnspan=2,
                             sticky="w", padx=4, pady=2)
        _bind_valor_format(self.e_irpf_prev)

        # Dependentes
        tk.Label(grid, text="2.2 Dependentes (quantidade):",
                bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(
            row=6, column=0, columnspan=2, sticky="e", padx=4, pady=2)
        self.e_irpf_deps = _entry_make(grid, width=8, placeholder="0")
        self.e_irpf_deps.grid(row=6, column=2, sticky="w", padx=4, pady=2)
        _entry_set(self.e_irpf_deps, "0")
        tk.Label(grid, text="× R$ 189,59 mensais por dependente",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
            row=6, column=3, sticky="w", padx=4)

        # Pensão alimentícia
        tk.Label(grid, text="2.3 Pensão alimentícia:",
                bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(
            row=7, column=0, columnspan=2, sticky="e", padx=4, pady=2)
        self.e_irpf_pensao = _entry_make(grid, width=16, placeholder="0,00")
        self.e_irpf_pensao.grid(row=7, column=2, columnspan=2,
                               sticky="w", padx=4, pady=2)
        _bind_valor_format(self.e_irpf_pensao)

        # Outras deduções
        tk.Label(grid, text="2.4 Outras deduções:",
                bg=COLOR_PANEL, fg=COLOR_LABEL,
                font=F(10)).grid(
            row=8, column=0, columnspan=2, sticky="e", padx=4, pady=2)
        self.e_irpf_outras = _entry_make(grid, width=16, placeholder="0,00")
        self.e_irpf_outras.grid(row=8, column=2, columnspan=2,
                               sticky="w", padx=4, pady=2)
        _bind_valor_format(self.e_irpf_outras)
        tk.Label(grid,
                text="(Previdência privada, Funpresp, FAPI, Carnê-Leão, Livro Caixa)",
                bg=COLOR_PANEL, fg=COLOR_SUBTLE, font=F(9)).grid(
            row=9, column=0, columnspan=4, sticky="w", padx=4)

        # Botões
        btn_bar = tk.Frame(body, bg=COLOR_PANEL)
        btn_bar.pack(fill="x", pady=(0, 8))
        ttk.Button(btn_bar, text="Calcular IRPF",
                  style="BCB.TButton",
                  command=lambda: self._irpf_calc(win)).pack(side="right")
        ttk.Button(btn_bar, text="Limpar",
                  style="BCBSecondary.TButton",
                  command=self._irpf_limpar).pack(side="right", padx=(0, 6))
        ttk.Button(btn_bar, text="Fechar",
                  style="BCBSecondary.TButton",
                  command=win.destroy).pack(side="left")

        # Resultado
        self.irpf_result_frame = tk.Frame(body, bg=COLOR_PANEL,
                                         highlightthickness=1,
                                         highlightbackground=COLOR_BORDA)
        self.irpf_result_frame.pack(fill="both", expand=True)
        self._irpf_win = win

    def _irpf_limpar(self):
        for e in [self.e_irpf_rend, self.e_irpf_prev, self.e_irpf_pensao,
                 self.e_irpf_outras]:
            _entry_set(e, "")
        _entry_set(self.e_irpf_deps, "0")
        for w in self.irpf_result_frame.winfo_children():
            w.destroy()

    def _irpf_calc(self, win):
        # Coleta
        try:
            ano = int(self.cb_irpf_ano.get())
        except Exception:
            return messagebox.showerror("Validação", "Ano inválido.", parent=win)
        meses_nomes = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio",
                      "Junho", "Julho", "Agosto", "Setembro", "Outubro",
                      "Novembro", "Dezembro"]
        try:
            mes = meses_nomes.index(self.cb_irpf_mes.get()) + 1
        except Exception:
            return messagebox.showerror("Validação", "Mês inválido.", parent=win)

        def _num(entry, label, obrig=True):
            v = _entry_value(entry).strip()
            if not v:
                if obrig:
                    raise ValueError(f"Informe o campo '{label}'.")
                return Decimal("0")
            val = parse_valor_br(v)
            if val is None or val < 0:
                raise ValueError(f"Valor inválido em '{label}'.")
            return val

        try:
            rend = _num(self.e_irpf_rend, "Rendimentos tributáveis")
            prev = _num(self.e_irpf_prev, "Previdência oficial", obrig=False)
            pensao = _num(self.e_irpf_pensao, "Pensão alimentícia", obrig=False)
            outras = _num(self.e_irpf_outras, "Outras deduções", obrig=False)
            deps_s = _entry_value(self.e_irpf_deps).strip() or "0"
            deps = int(deps_s)
            if deps < 0:
                raise ValueError("Dependentes não pode ser negativo.")
        except ValueError as e:
            return messagebox.showerror("Validação", str(e), parent=win)
        except Exception:
            return messagebox.showerror("Validação",
                "Quantidade de dependentes inválida.", parent=win)

        try:
            res = calcular_irpf({
                "ano": ano, "mes": mes,
                "rendimentos": rend,
                "previdencia_oficial": prev,
                "dependentes": deps,
                "pensao_alimenticia": pensao,
                "outras_deducoes": outras,
            })
        except Exception as e:
            return messagebox.showerror("Erro no cálculo", str(e), parent=win)

        self._render_irpf_result(res)

    def _render_irpf_result(self, res):
        for w in self.irpf_result_frame.winfo_children():
            w.destroy()

        # Cabeçalho do resultado
        tk.Label(self.irpf_result_frame,
                text=f"Cálculo IRPF — {res['mes']:02d}/{res['ano']}",
                bg=COLOR_BCB_BLUE, fg="white",
                font=F(11, "bold"),
                padx=10, pady=6, anchor="w").pack(fill="x")

        body = tk.Frame(self.irpf_result_frame, bg=COLOR_RESULT_BG)
        body.pack(fill="both", expand=True, padx=2, pady=2)

        grid = tk.Frame(body, bg=COLOR_RESULT_BG)
        grid.pack(fill="x", padx=14, pady=10)
        grid.columnconfigure(0, weight=1)
        grid.columnconfigure(1, weight=1)

        def linha(r, label, value, bold=False, color=COLOR_BCB_BLUE):
            tk.Label(grid, text=label, bg=COLOR_RESULT_BG, fg=COLOR_SUBTLE,
                    font=F(10), anchor="w").grid(
                row=r, column=0, sticky="ew", padx=6, pady=1)
            tk.Label(grid, text=value, bg=COLOR_RESULT_BG, fg=color,
                    font=F(10, "bold" if bold else "normal"),
                    anchor="e").grid(
                row=r, column=1, sticky="ew", padx=6, pady=1)

        r = 0
        linha(r, "Rendimentos tributáveis:",
              f"R$ {fmt_brl(res['rendimentos'])}"); r += 1
        linha(r, "Previdência oficial:",
              f"R$ {fmt_brl(res['previdencia_oficial'])}"); r += 1
        if res['dependentes'] > 0:
            linha(r, f"Dependentes ({res['dependentes']} × R$ 189,59):",
                  f"R$ {fmt_brl(res['deducao_dependentes'])}"); r += 1
        if res['pensao_alimenticia'] > 0:
            linha(r, "Pensão alimentícia:",
                  f"R$ {fmt_brl(res['pensao_alimenticia'])}"); r += 1
        if res['outras_deducoes'] > 0:
            linha(r, "Outras deduções:",
                  f"R$ {fmt_brl(res['outras_deducoes'])}"); r += 1

        linha(r, "Total deduções (completo):",
              f"R$ {fmt_brl(res['deducoes_completas'])}"); r += 1
        if res['desconto_simplificado_disponivel'] > 0:
            linha(r, "Desconto simplificado disponível:",
                  f"R$ {fmt_brl(res['desconto_simplificado_disponivel'])}"); r += 1
        regime_str = ("Simplificado (mais benéfico)" if res['regime'] == "simplificado"
                     else "Completo (mais benéfico)")
        linha(r, "Regime adotado:", regime_str, bold=True); r += 1
        linha(r, "Dedução utilizada:",
              f"R$ {fmt_brl(res['deducao_utilizada'])}"); r += 1

        ttk.Separator(body, orient="horizontal").pack(fill="x", padx=14)

        grid2 = tk.Frame(body, bg=COLOR_RESULT_BG)
        grid2.pack(fill="x", padx=14, pady=10)
        grid2.columnconfigure(0, weight=1)
        grid2.columnconfigure(1, weight=1)

        def linha2(r, label, value, bold=False, color=COLOR_BCB_BLUE):
            tk.Label(grid2, text=label, bg=COLOR_RESULT_BG, fg=COLOR_SUBTLE,
                    font=F(10), anchor="w").grid(
                row=r, column=0, sticky="ew", padx=6, pady=1)
            tk.Label(grid2, text=value, bg=COLOR_RESULT_BG, fg=color,
                    font=F(10, "bold" if bold else "normal"),
                    anchor="e").grid(
                row=r, column=1, sticky="ew", padx=6, pady=1)

        r = 0
        linha2(r, "3. Base de cálculo (1 − 2):",
              f"R$ {fmt_brl(res['base_calculo'])}", bold=True); r += 1

        # === Demonstrativo da Apuração do Imposto (5 faixas) ===
        sep = ttk.Separator(body, orient="horizontal")
        sep.pack(fill="x", padx=14, pady=(4, 6))

        tk.Label(body, text="4. Demonstrativo da Apuração do Imposto",
                bg=COLOR_RESULT_BG, fg=COLOR_BCB_BLUE,
                font=F(10, "bold"),
                padx=14).pack(anchor="w")

        tbl = tk.Frame(body, bg=COLOR_RESULT_BG)
        tbl.pack(fill="x", padx=14, pady=(2, 8))

        # Cabeçalho da tabela
        hdr_bg = COLOR_TABLE_HEADER
        col_widths = [16, 16, 12, 16]
        cols = ["Faixa da Base de Cálculo", "Base na faixa", "Alíquota",
               "Valor do Imposto"]
        for j, label in enumerate(cols):
            tk.Label(tbl, text=label, bg=hdr_bg, fg=COLOR_BCB_BLUE,
                    font=F(9, "bold"),
                    padx=6, pady=4, width=col_widths[j]).grid(row=0, column=j, sticky="ew")

        # Linhas (5 faixas)
        for i, f in enumerate(res['demonstrativo_faixas']):
            row = i + 1
            faixa_nome = ["1ª Faixa", "2ª Faixa", "3ª Faixa",
                         "4ª Faixa", "5ª Faixa"][i]
            tk.Label(tbl, text=faixa_nome, bg="white", fg=COLOR_TEXT,
                    font=F(9), padx=6, pady=3,
                    width=col_widths[0],
                    anchor="w").grid(row=row, column=0, sticky="ew")
            tk.Label(tbl, text=f"R$ {fmt_brl(f['base_faixa'])}",
                    bg="white", fg=COLOR_BCB_BLUE,
                    font=F(10), padx=6, pady=3,
                    width=col_widths[1],
                    anchor="e").grid(row=row, column=1, sticky="ew")
            aliq_str = f"{float(f['aliquota']) * 100:.1f}%".replace(".", ",")
            tk.Label(tbl, text=aliq_str, bg="white", fg=COLOR_BCB_BLUE,
                    font=F(10), padx=6, pady=3,
                    width=col_widths[2],
                    anchor="center").grid(row=row, column=2, sticky="ew")
            tk.Label(tbl, text=f"R$ {fmt_brl(f['valor_imposto'])}",
                    bg="white", fg=COLOR_BCB_BLUE,
                    font=F(10), padx=6, pady=3,
                    width=col_widths[3],
                    anchor="e").grid(row=row, column=3, sticky="ew")

        # Linha Total
        row_total = len(res['demonstrativo_faixas']) + 1
        tk.Label(tbl, text="Total", bg=hdr_bg, fg=COLOR_BCB_BLUE,
                font=F(9, "bold"), padx=6, pady=4,
                width=col_widths[0],
                anchor="w").grid(row=row_total, column=0, sticky="ew")
        tk.Label(tbl, text="", bg=hdr_bg, padx=6, pady=4,
                width=col_widths[1]).grid(row=row_total, column=1, sticky="ew")
        tk.Label(tbl, text="—", bg=hdr_bg, fg=COLOR_BCB_BLUE,
                font=F(9, "bold"), padx=6, pady=4,
                width=col_widths[2],
                anchor="center").grid(row=row_total, column=2, sticky="ew")
        tk.Label(tbl, text=f"R$ {fmt_brl(res['imposto_bruto'])}",
                bg=hdr_bg, fg=COLOR_BCB_BLUE,
                font=F(10, "bold"), padx=6, pady=4,
                width=col_widths[3],
                anchor="e").grid(row=row_total, column=3, sticky="ew")

        # Parcela a deduzir (forma "simplificada" - validação)
        aliq_faixa_str = f"{float(res['aliquota_faixa']) * 100:.1f}%".replace(".", ",")
        tk.Label(body,
                text=f"  Forma simplificada: base × {aliq_faixa_str} "
                f"− parcela a deduzir R$ {fmt_brl(res['parcela_a_deduzir'])} "
                f"= R$ {fmt_brl(res['imposto_bruto'])}",
                bg=COLOR_RESULT_BG, fg=COLOR_SUBTLE,
                font=F(9, "italic"),
                padx=14).pack(anchor="w", pady=(0, 4))

        # Redutor Lei 15.270/2025 (se aplicável)
        if res['redutor_lei_15270'] > 0:
            red_box = tk.Frame(body, bg="#FFF6D5",
                              highlightthickness=1,
                              highlightbackground="#C4A93B")
            red_box.pack(fill="x", padx=14, pady=(0, 6))
            tk.Label(red_box,
                    text=" Redutor (Lei nº 15.270/2025 - Reforma da Renda):",
                    bg="#FFF6D5", fg="#9C7700",
                    font=F(10, "bold"),
                    padx=10, pady=6).pack(side="left")
            tk.Label(red_box,
                    text=f"−  R$ {fmt_brl(res['redutor_lei_15270'])}",
                    bg="#FFF6D5", fg="#9C7700",
                    font=F(11, "bold"),
                    padx=10, pady=6).pack(side="right")

        # Imposto destacado
        imp_box = tk.Frame(body, bg=COLOR_BCB_BLUE)
        imp_box.pack(fill="x", padx=14, pady=(4, 4))
        label_imp = ("4. Imposto devido (após redutor)"
                    if res['redutor_lei_15270'] > 0
                    else "4. Imposto devido")
        tk.Label(imp_box, text=label_imp,
                bg=COLOR_BCB_BLUE, fg="white",
                font=F(11, "bold"), padx=12, pady=6).pack(side="left")
        tk.Label(imp_box, text=f"R$ {fmt_brl(res['imposto'])}",
                bg=COLOR_BCB_BLUE, fg="white",
                font=F(14, "bold"), padx=12, pady=6).pack(side="right")

        # Alíquota efetiva destacada
        aef_box = tk.Frame(body, bg="#E8F4E8")
        aef_box.pack(fill="x", padx=14, pady=(0, 10))
        aliq_ef_str = f"{res['aliquota_efetiva_pct']}%".replace(".", ",")
        tk.Label(aef_box, text="5. Alíquota efetiva (% do imposto sobre rendimentos)",
                bg="#E8F4E8", fg="#2A7A2A",
                font=F(10, "bold"), padx=12, pady=6).pack(side="left")
        tk.Label(aef_box, text=aliq_ef_str,
                bg="#E8F4E8", fg="#2A7A2A",
                font=F(13, "bold"), padx=12, pady=6).pack(side="right")

    def _cob_toggle_multa(self):
        st = "normal" if self.cob_multa_var.get() else "disabled"
        self.e_cob_multa_pct.configure(state=st)
        self.rb_multa_atu.configure(state=st)
        self.rb_multa_ori.configure(state=st)

    def _cob_toggle_juros(self):
        st = "normal" if self.cob_juros_var.get() else "disabled"
        self.e_cob_juros_pct.configure(state=st)
        self.rb_juros_notif.configure(state=st)
        self.rb_juros_orig.configure(state=st)
        self.e_cob_data_notif.configure(state=st)

    def _cob_toggle_honor(self):
        st = "normal" if self.cob_honor_var.get() else "disabled"
        self.e_cob_honor_pct.configure(state=st)

    def _cob_toggle_parcelas(self):
        st = "normal" if self.cob_parcelas_var.get() else "disabled"
        self.rb_parc_sim.configure(state=st)
        self.rb_parc_nao.configure(state=st)
        self.btn_add_parc.configure(state=st)
        # A tabela só aparece com a opção marcada
        if self.cob_parcelas_var.get():
            self.parc_frame.grid()
        else:
            self.parc_frame.grid_remove()
        for p in self.cob_parcelas:
            p["data"].configure(state=st)
            p["valor"].configure(state=st)
            p["btn_rm"].configure(state=st)

    def _cob_toggle_c13(self):
        st = "normal" if self.cob_c13_var.get() else "disabled"
        self.e_cob_c13_data.configure(state=st)
        self.e_cob_c13_valor.configure(state=st)
        self.rb_c13_somar.configure(state=st)
        self.rb_c13_subtr.configure(state=st)

    def _cob_add_parcela(self):
        rowf = tk.Frame(self.parc_rows_frame, bg=COLOR_PANEL)
        rowf.pack(fill="x", pady=2)

        num = len(self.cob_parcelas) + 1
        lbl = tk.Label(rowf, text=str(num), bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                      font=F(9), width=4)
        lbl.pack(side="left", padx=2)

        e_data = _entry_make(rowf, width=24, placeholder="DD/MM/AAAA")
        e_data.pack(side="left", padx=3)
        _mask_full_date(e_data)

        e_valor = _entry_make(rowf, width=14, placeholder="0,00")
        e_valor.pack(side="left", padx=3)
        _bind_valor_format(e_valor)

        row_data = {"frame": rowf, "lbl": lbl, "data": e_data, "valor": e_valor}

        btn_rm = _botao_remover(rowf, lambda r=row_data: self._cob_remove_parcela(r))
        btn_rm.pack(side="left", padx=4)
        row_data["btn_rm"] = btn_rm

        self.cob_parcelas.append(row_data)
        self.parc_cab.alinhar([lbl, e_data, e_valor])

    def _cob_remove_parcela(self, row_data):
        row_data["frame"].destroy()
        self.cob_parcelas.remove(row_data)
        for i, r in enumerate(self.cob_parcelas, start=1):
            r["lbl"].config(text=str(i))

    # ---- Várias competências (opcional) ----
    def _cob_toggle_multimes(self):
        ativo = self.cob_multimes_var.get()
        estado = "normal" if ativo else "disabled"
        try:
            self.btn_cob_add_comp.config(state=estado)
        except Exception:
            pass
        # A tabela só aparece com a opção marcada
        for w in (self.cob_comp_header, self.cob_comp_rows_frame,
                  self.btn_cob_add_comp):
            w.grid() if ativo else w.grid_remove()
        # Habilita/desabilita os campos das linhas existentes
        for r in getattr(self, "cob_comp_rows", []):
            for k in ("comp", "desc", "valor"):
                try:
                    r[k].config(state=estado)
                except Exception:
                    pass
            try:
                r["btn_rm"].config(state=estado)
            except Exception:
                pass
        # Ao ativar pela 1ª vez, já cria uma linha em branco
        if ativo and not self.cob_comp_rows:
            self._cob_add_comp_row()
        # Habilita/desabilita os campos do Débito Original (modo único)
        estado_unico = "disabled" if ativo else "normal"
        for w in (self.e_cob_data_origem, self.e_cob_valor_origem):
            try:
                w.config(state=estado_unico)
            except Exception:
                pass

    def _cob_add_comp_row(self):
        rowf = tk.Frame(self.cob_comp_rows_frame, bg=COLOR_PANEL)
        rowf.pack(fill="x", pady=2)

        num = len(self.cob_comp_rows) + 1
        lbl = tk.Label(rowf, text=str(num), bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                      font=F(9), width=4)
        lbl.pack(side="left", padx=2)

        e_comp = _entry_make(rowf, width=22, placeholder="MM/AAAA")
        e_comp.pack(side="left", padx=3)
        _mask_month_year(e_comp)

        e_desc = _entry_make(rowf, width=26, placeholder="(opcional)")
        e_desc.pack(side="left", padx=3)

        e_valor = _entry_make(rowf, width=14, placeholder="0,00")
        e_valor.pack(side="left", padx=3)
        _bind_valor_format(e_valor)

        row_data = {"frame": rowf, "lbl": lbl, "comp": e_comp,
                   "desc": e_desc, "valor": e_valor}

        btn_rm = _botao_remover(rowf, lambda r=row_data: self._cob_remove_comp_row(r))
        btn_rm.pack(side="left", padx=4)
        row_data["btn_rm"] = btn_rm

        self.cob_comp_rows.append(row_data)
        self.cob_comp_header.alinhar([lbl, e_comp, e_desc, e_valor])

    def _cob_remove_comp_row(self, row_data):
        row_data["frame"].destroy()
        self.cob_comp_rows.remove(row_data)
        for i, r in enumerate(self.cob_comp_rows, start=1):
            r["lbl"].config(text=str(i))

    def _cob_limpar_resultado(self):
        """Apaga só o resultado exibido; os campos digitados ficam."""
        for w in self.cob_result_frame.winfo_children():
            w.destroy()
        self.cob_resultado = None

    def _cob_clear(self):
        if not messagebox.askyesno("Limpar tudo",
                "Deseja limpar todos os campos da Cobrança Amigável?"):
            return
        # 1) Limpa o resultado e seus dados
        self._cob_limpar_resultado()

        # 2) Débito Original
        for e in (self.e_cob_data_origem, self.e_cob_valor_origem):
            try:
                e.configure(state="normal")
                _entry_set(e, "")
            except Exception:
                pass
        # Data de atualização volta para hoje (default original)
        try:
            _entry_set(self.e_cob_data_atual,
                      date.today().strftime("%d/%m/%Y"))
        except Exception:
            pass
        try:
            self.cb_cob_indice.set("IPCA")
        except Exception:
            pass

        # 3) Várias competências (desmarca, esvazia a tabela)
        try:
            self.cob_multimes_var.set(False)
        except Exception:
            pass
        for r in list(getattr(self, "cob_comp_rows", [])):
            try:
                r["frame"].destroy()
            except Exception:
                pass
        self.cob_comp_rows = []
        # Reaplica o estado (libera o Débito Original e oculta as linhas)
        try:
            self._cob_toggle_multimes()
        except Exception:
            pass

        # 4) Multa
        try:
            self.cob_multa_var.set(False)
            _entry_set(self.e_cob_multa_pct, "10")
            self.cob_multa_sobre.set("atualizado")
            self._cob_toggle_multa()
        except Exception:
            pass

        # 5) Juros (volta ao default: ligado, 1%, desde notificação)
        try:
            self.cob_juros_var.set(True)
            _entry_set(self.e_cob_juros_pct, "1")
            self.cob_juros_desde.set("notificacao")
            _entry_set(self.e_cob_data_notif, "")
            self._cob_toggle_juros()
        except Exception:
            pass

        # 6) Honorários
        try:
            self.cob_honor_var.set(False)
            _entry_set(self.e_cob_honor_pct, "10")
            self._cob_toggle_honor()
        except Exception:
            pass

        # 7) Abatimentos: parcelas pagas e 13º
        try:
            self.cob_parcelas_var.set(False)
            self.cob_parcelas_corrigir.set("sim")
        except Exception:
            pass
        for p in list(getattr(self, "cob_parcelas", [])):
            try:
                p["frame"].destroy()
            except Exception:
                pass
        self.cob_parcelas = []
        try:
            self.cob_c13_var.set(False)
            self.cob_c13_op.set("subtrair")
            _entry_set(self.e_cob_c13_data, "")
            _entry_set(self.e_cob_c13_valor, "")
            self._cob_toggle_parcelas()
            self._cob_toggle_c13()
        except Exception:
            pass

    def _cob_calc(self):
        modo_multimes = self.cob_multimes_var.get()

        if modo_multimes:
            # Lê as competências da tabela
            competencias = []
            for i, r in enumerate(self.cob_comp_rows, start=1):
                comp_txt = _entry_value(r["comp"]).strip()
                valor_txt = _entry_value(r["valor"]).strip()
                # Pula linhas totalmente vazias
                if not comp_txt and not valor_txt:
                    continue
                my = parse_month_year(comp_txt)
                if not my:
                    return messagebox.showerror("Validação",
                        f"Competência da linha {i} inválida. Use MM/AAAA.")
                try:
                    cval = parse_valor_br(valor_txt)
                    if not cval or cval <= 0:
                        raise ValueError()
                except Exception:
                    return messagebox.showerror("Validação",
                        f"Valor da linha {i} inválido. Use formato 1.234,56.")
                mes, ano = my
                competencias.append({
                    "data": date(ano, mes, 1),
                    "valor": cval,
                    "descricao": _entry_value(r["desc"]).strip(),
                })
            if not competencias:
                return messagebox.showerror("Validação",
                    "Adicione pelo menos uma competência com mês e valor, "
                    "ou desmarque \"Lançar débito em várias competências\".")
            data_atual = parse_date_br(_entry_value(self.e_cob_data_atual))
            if not data_atual:
                return messagebox.showerror("Validação",
                    "Data de Atualização inválida.")
            # data_origem/valor_origem derivam das competências (na função)
            config = {
                "competencias": competencias,
                "data_origem": min(c["data"] for c in competencias),
                "valor_origem": Decimal("0"),
                "data_atualizacao": data_atual,
                "indice_key": self.cb_cob_indice.get(),
            }
        else:
            # Validação do modo de débito único (comportamento original)
            data_origem = parse_date_br(_entry_value(self.e_cob_data_origem))
            if not data_origem:
                return messagebox.showerror("Validação",
                    "Data de Origem inválida. Use DD/MM/AAAA.")
            try:
                valor_origem = parse_valor_br(_entry_value(self.e_cob_valor_origem))
                if not valor_origem or valor_origem <= 0:
                    raise ValueError()
            except Exception:
                return messagebox.showerror("Validação",
                    "Valor Original inválido. Use formato 1.234,56.")

            data_atual = parse_date_br(_entry_value(self.e_cob_data_atual))
            if not data_atual:
                return messagebox.showerror("Validação",
                    "Data de Atualização inválida.")
            if data_atual < data_origem:
                return messagebox.showerror("Validação",
                    "Data de Atualização deve ser posterior à Data de Origem.")

            config = {
                "data_origem": data_origem,
                "valor_origem": valor_origem,
                "data_atualizacao": data_atual,
                "indice_key": self.cb_cob_indice.get(),
            }

        # Multa
        if self.cob_multa_var.get():
            try:
                pct_str = _entry_value(self.e_cob_multa_pct).replace(",", ".") or "10"
                config["aplicar_multa"] = True
                config["multa_pct"] = Decimal(pct_str) / Decimal("100")
                config["multa_sobre"] = self.cob_multa_sobre.get()
            except Exception:
                return messagebox.showerror("Validação", "Percentual de multa inválido.")

        # Juros
        if self.cob_juros_var.get():
            try:
                pct_str = _entry_value(self.e_cob_juros_pct).replace(",", ".") or "1"
                config["aplicar_juros"] = True
                config["juros_mensais_pct"] = Decimal(pct_str) / Decimal("100")
                config["juros_desde"] = self.cob_juros_desde.get()
                if self.cob_juros_desde.get() == "notificacao":
                    dn = parse_date_br(_entry_value(self.e_cob_data_notif))
                    if not dn:
                        return messagebox.showerror("Validação",
                            "Data de Notificação inválida.")
                    config["data_notificacao"] = dn
            except Exception:
                return messagebox.showerror("Validação", "Percentual de juros inválido.")

        # Honorários
        if self.cob_honor_var.get():
            try:
                pct_str = _entry_value(self.e_cob_honor_pct).replace(",", ".") or "10"
                config["aplicar_honorarios"] = True
                config["honorarios_pct"] = Decimal(pct_str) / Decimal("100")
            except Exception:
                return messagebox.showerror("Validação", "Percentual de honorários inválido.")

        # Parcelas
        if self.cob_parcelas_var.get():
            parcs = []
            for i, p in enumerate(self.cob_parcelas, start=1):
                d_str = _entry_value(p["data"]).strip()
                v_str = _entry_value(p["valor"]).strip()
                if not d_str and not v_str:
                    continue
                dt = parse_date_br(d_str)
                if not dt:
                    return messagebox.showerror("Validação",
                        f"Parcela {i}: data inválida.")
                try:
                    val = parse_valor_br(v_str)
                    if val is None or val <= 0:
                        raise ValueError()
                except Exception:
                    return messagebox.showerror("Validação",
                        f"Parcela {i}: valor inválido.")
                parcs.append({"data": dt, "valor": val})
            config["parcelas_pagas"] = parcs
            config["parcelas_corrigir"] = (self.cob_parcelas_corrigir.get() == "sim")

        # 13º
        if self.cob_c13_var.get():
            d13 = parse_date_br(_entry_value(self.e_cob_c13_data))
            if not d13:
                return messagebox.showerror("Validação",
                    "Data do Fato Gerador do 13º inválida.")
            try:
                v13 = parse_valor_br(_entry_value(self.e_cob_c13_valor))
                if not v13 or v13 <= 0:
                    raise ValueError()
            except Exception:
                return messagebox.showerror("Validação", "Valor do 13º inválido.")
            config["credito_13"] = {
                "data_fato_gerador": d13,
                "valor": v13,
                "operacao": self.cob_c13_op.get(),   # "somar" ou "subtrair"
            }

        # Executar
        self.btn_cob_calc.config(state="disabled")
        self._cob_limpar_resultado()
        loading = tk.Label(self.cob_result_frame,
                          text="Calculando...", bg=COLOR_PANEL,
                          fg=COLOR_BCB_BLUE, font=F(10, "italic"),
                          pady=20)
        loading.pack()
        limpar_cache_api()

        def progress(msg):
            try:
                self.after(0, lambda: loading.config(text="" + msg))
            except Exception:
                pass

        def worker():
            try:
                res = calcular_cobranca_amigavel(config, progress_cb=progress)
                self.after(0, lambda: self._render_cob_result(res))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: messagebox.showerror("Erro no cálculo", err))
            finally:
                self.after(0, lambda: self.btn_cob_calc.config(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _render_cob_result(self, res):
        self._cob_limpar_resultado()
        self.cob_resultado = res

        box = _cartao(self.cob_result_frame, "Resultado da Cobrança Amigável")
        box.pack(fill="both", expand=True)

        # Barra de exportação
        toolbar = tk.Frame(box, bg=COLOR_RESULT_BG)
        toolbar.pack(fill="x")
        tk.Label(toolbar, text="Exportar:", bg=COLOR_RESULT_BG, fg=COLOR_SUBTLE,
                font=F(9)).pack(side="left", padx=(0, 6))
        ttk.Button(toolbar, text="CSV…", style="BCBSmall.TButton",
                  command=self._cob_export_csv).pack(side="left", padx=2)
        if HAS_XLSX:
            ttk.Button(toolbar, text="XLSX…", style="BCBSmall.TButton",
                      command=self._cob_export_xlsx).pack(side="left", padx=2)
        if HAS_PDF:
            ttk.Button(toolbar, text="PDF…", style="BCBSmall.TButton",
                      command=self._cob_export_pdf).pack(side="left", padx=2)

        grid = tk.Frame(box, bg=COLOR_RESULT_BG)
        grid.pack(fill="x", padx=14, pady=12)
        grid.columnconfigure(0, weight=1)
        grid.columnconfigure(1, weight=1)

        def linha(row, label, value, bold=False, color=COLOR_BCB_BLUE):
            tk.Label(grid, text=label, bg=COLOR_RESULT_BG, fg=COLOR_SUBTLE,
                    font=F(10), anchor="w").grid(
                row=row, column=0, sticky="ew", padx=6, pady=2)
            tk.Label(grid, text=value, bg=COLOR_RESULT_BG, fg=color,
                    font=F(10, "bold" if bold else "normal"),
                    anchor="e").grid(
                row=row, column=1, sticky="ew", padx=6, pady=2)

        r = 0
        linha(r, "Período de correção:",
              f"{res['data_origem'].strftime('%d/%m/%Y')} → "
              f"{res['data_atualizacao'].strftime('%d/%m/%Y')}"); r += 1
        linha(r, "Índice:", res['indice_nome']); r += 1
        linha(r, "Fator de correção:", fmt_fator(res['fator'])); r += 1
        linha(r, "Valor original:", f"R$ {fmt_brl(res['valor_origem'])}"); r += 1
        linha(r, "Valor atualizado:", f"R$ {fmt_brl(res['valor_atualizado'])}",
              bold=True); r += 1

        if res["aplicar_multa"]:
            sobre = "atualizado" if res["multa_sobre"] == "atualizado" else "original"
            pct = float(res["multa_pct"]) * 100
            linha(r, f"Multa ({pct:.0f}% sobre valor {sobre}):",
                  f"R$ {fmt_brl(res['multa'])}"); r += 1
        if res["aplicar_juros"]:
            pct = float(res["juros_mensais_pct"]) * 100
            linha(r, f"Juros ({pct:.1f}% a.m. × {float(res['meses_atraso_juros']):.2f} meses):".replace(".", ",").replace("a,m,", "a.m."),
                  f"R$ {fmt_brl(res['juros'])}"); r += 1

        linha(r, "Subtotal:", f"R$ {fmt_brl(res['subtotal'])}", bold=True); r += 1

        if res["aplicar_honorarios"]:
            pct = float(res["honorarios_pct"]) * 100
            linha(r, f"Honorários ({pct:.0f}% sobre subtotal):",
                  f"R$ {fmt_brl(res['honorarios'])}"); r += 1

        if res["parcelas_pagas"]:
            linha(r, f"(−) Parcelas pagas ({len(res['parcelas_pagas'])}):",
                  f"R$ {fmt_brl(res['total_parcelas_corrigido'])}",
                  color=COLOR_ERROR); r += 1
            for i, p in enumerate(res["parcelas_pagas"], start=1):
                linha(r, f"     #{i} pgto {p['data'].strftime('%d/%m/%Y')} "
                      f"(orig R$ {fmt_brl(p['valor'])}, fator {fmt_fator(p['fator'])}):",
                      f"R$ {fmt_brl(p['valor_corrigido'])}",
                      color=COLOR_SUBTLE); r += 1

        if res["credito_13"]:
            c13 = res["credito_13"]
            op_c13 = c13.get("operacao", "subtrair")
            sinal_c13 = "(+)" if op_c13 == "somar" else "(−)"
            cor_c13 = COLOR_VERDE if op_c13 == "somar" else COLOR_ERROR
            linha(r, f"{sinal_c13} 13º salário ({c13.get('indice', res.get('indice_nome',''))}, fator {fmt_fator(c13['fator'])}):",
                  f"R$ {fmt_brl(c13['valor_corrigido'])}",
                  color=cor_c13); r += 1
            c13_juros = c13.get("juros", Decimal("0.00"))
            if c13_juros and c13_juros > 0:
                pct = float(res["juros_mensais_pct"]) * 100
                linha(r, f"(+) Juros do 13º ({pct:.1f}% a.m. × {float(c13.get('meses_juros', 0)):.2f} meses):".replace(".", ",").replace("a,m,", "a.m."),
                      f"R$ {fmt_brl(c13_juros)}",
                      color=COLOR_VERDE); r += 1

        ttk.Separator(box, orient="horizontal").pack(fill="x", padx=14)

        # Total final em destaque
        total_box = tk.Frame(box, bg=COLOR_BCB_BLUE)
        total_box.pack(fill="x", padx=14, pady=(8, 12))
        tk.Label(total_box, text="TOTAL FINAL", bg=COLOR_BCB_BLUE, fg="white",
                font=F(12, "bold"), padx=12, pady=8).pack(side="left")
        tk.Label(total_box, text=f"R$ {fmt_brl(res['total'])}",
                bg=COLOR_BCB_BLUE, fg="white",
                font=F(16, "bold"), padx=12, pady=8).pack(side="right")

        # Detalhamento mês a mês (colapsável) — só aparece em modo competências
        competencias = res.get("competencias") or []
        if competencias:
            det_header = tk.Frame(box, bg=COLOR_RESULT_BG)
            det_header.pack(fill="x", padx=14, pady=(4, 0))
            det_visible = tk.BooleanVar(value=False)
            det_frame = tk.Frame(box, bg=COLOR_RESULT_BG)

            def _toggle_det(dv=det_visible, df=det_frame, dh=det_header):
                if dv.get():
                    df.pack_forget()
                    dv.set(False)
                    for w in dh.winfo_children():
                        w.destroy()
                    _build_det_btn(dh, dv, df)
                else:
                    dv.set(True)
                    df.pack(fill="x", padx=14, pady=(0, 8))
                    for w in dh.winfo_children():
                        w.destroy()
                    _build_det_btn(dh, dv, df)

            def _build_det_btn(dh, dv, df):
                arrow = "▼" if dv.get() else "▶"
                tk.Button(dh,
                    text=f"{arrow}  Detalhamento mês a mês ({len(competencias)} competências)",
                    bg=COLOR_RESULT_BG, fg=COLOR_BCB_BLUE,
                    font=F(9, "underline"),
                    relief="flat", cursor="hand2", bd=0,
                    command=lambda: _toggle_det()
                ).pack(side="left")

            _build_det_btn(det_header, det_visible, det_frame)

            # Preenche a tabela quando expandida
            def _fill_det_table(df=det_frame, comps=competencias, res=res):
                for w in df.winfo_children():
                    w.destroy()
                aplica_juros = res.get("aplicar_juros", False)
                cols = ["Competência", "Descrição", "Valor Original", "Fator",
                        "Valor Corrigido"]
                if aplica_juros:
                    cols += ["Meses Juros", "Juros"]

                tbl = tk.Frame(df, bg=COLOR_RESULT_BG)
                tbl.pack(fill="x")

                hdr_bg = COLOR_TABLE_HEADER
                for ci, ch in enumerate(cols):
                    tk.Label(tbl, text=ch, bg=hdr_bg, fg=COLOR_LABEL,
                             font=F(9, "bold"),
                             padx=6, pady=4, anchor="center",
                             relief="flat").grid(
                        row=0, column=ci, sticky="ew", padx=1, pady=(0, 1))
                    tbl.columnconfigure(ci, weight=1)

                for ri, det in enumerate(comps, start=1):
                    bg = COLOR_TABLE_ALT if ri % 2 == 0 else COLOR_PANEL
                    competencia = det["data"].strftime("%m/%Y")
                    descricao   = det.get("descricao", "") or ""
                    v_orig      = f"R$ {fmt_brl(det['valor'])}"
                    v_fator     = fmt_fator(det["fator"])
                    v_corr      = f"R$ {fmt_brl(det['valor_corrigido'])}"

                    vals = [competencia, descricao, v_orig, v_fator, v_corr]
                    if aplica_juros:
                        mj = det.get("meses_juros", 0)
                        jj = det.get("juros", 0)
                        vals += [f"{float(mj):.0f}", f"R$ {fmt_brl(jj)}"]

                    for ci, val in enumerate(vals):
                        anchor = "e" if ci >= 2 else "w"
                        tk.Label(tbl, text=val, bg=bg,
                                 font=F(9),
                                 fg=COLOR_TEXT,
                                 padx=6, pady=3,
                                 anchor=anchor).grid(
                            row=ri, column=ci, sticky="ew", padx=1, pady=0)

            # Monkey-patch toggle para também preencher a tabela
            orig_toggle = _toggle_det
            def _toggle_with_fill(dv=det_visible, df=det_frame, dh=det_header):
                was_visible = dv.get()
                orig_toggle()
                if not was_visible:
                    _fill_det_table(df)
            for w in det_header.winfo_children():
                w.configure(command=_toggle_with_fill)

        # Aviso de saldo credor (total negativo)
        if res["total"] < 0:
            warn = tk.Frame(box, bg="#FFF6D5",
                           highlightthickness=1, highlightbackground="#C4A93B")
            warn.pack(fill="x", padx=14, pady=(0, 12))
            tk.Label(
                warn,
                text=(" ⚠  SALDO CREDOR: a soma de parcelas pagas e "
                      "abatimentos é MAIOR que o débito atualizado. "
                      "Verifique se as parcelas estão corretas — o devedor "
                      "pode ter pago a mais. "),
                bg="#FFF6D5", fg="#9C7700",
                font=F(9, "bold"),
                wraplength=900, justify="left", pady=8, padx=8
            ).pack(fill="x")

        self._mostrar_resultado(box)

    def _cob_export_csv(self):
        if not self.cob_resultado:
            return messagebox.showwarning("Exportar",
                "Calcule a cobrança antes de exportar.")
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            initialfile="cobranca_amigavel.csv")
        if not path:
            return
        try:
            exportar_csv_cobranca(path, self.cob_resultado)
            messagebox.showinfo("Exportar", f"CSV salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def _cob_export_xlsx(self):
        if not self.cob_resultado:
            return messagebox.showwarning("Exportar",
                "Calcule a cobrança antes de exportar.")
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="cobranca_amigavel.xlsx")
        if not path:
            return
        try:
            exportar_xlsx_cobranca(path, self.cob_resultado)
            messagebox.showinfo("Exportar", f"XLSX salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def _cob_export_pdf(self):
        if not self.cob_resultado:
            return messagebox.showwarning("Exportar",
                "Calcule a cobrança antes de exportar.")
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile="cobranca_amigavel.pdf")
        if not path:
            return
        try:
            exportar_pdf_cobranca(path, self.cob_resultado)
            messagebox.showinfo("Exportar", f"PDF salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    # ===================== Aba: Atraso de Parcela ========================= #

    def _build_atraso_tab(self):
        tab_outer = ttk.Frame(self.notebook, style="BCB.TFrame")
        self.notebook.add(tab_outer, text="Atraso de Parcela")

        pag = self._pagina(tab_outer)
        ttk.Label(pag,
                 text=("Atualiza uma parcela contratual em atraso: "
                       "correção monetária + multa 10% + juros 1% a.m."),
                 style="Info.TLabel").pack(fill="x", pady=(0, 10))
        pad = _cartao(pag, "Atraso de Parcela — Lei 13.275/2002")
        pad.pack(fill="x")

        # Formulário
        form = tk.Frame(pad, bg=COLOR_PANEL)
        form.pack(fill="x")

        def lbl(parent, txt, row, col, **kw):
            tk.Label(parent, text=txt, bg=COLOR_PANEL, fg=COLOR_TEXT,
                     font=F(10), anchor="w", **kw).grid(
                row=row, column=col, sticky="w", padx=(0, 8), pady=4)

        # Valor da parcela
        lbl(form, "Valor da parcela (R$):", 0, 0)
        self.e_atr_valor = _entry_make(form, width=16, placeholder="0,00")
        _bind_valor_format(self.e_atr_valor)
        self.e_atr_valor.grid(row=0, column=1, sticky="w", pady=4)

        # Data de vencimento
        lbl(form, "Data de vencimento:", 1, 0)
        self.e_atr_venc = _entry_make(form, width=14, placeholder="DD/MM/AAAA")
        _mask_full_date(self.e_atr_venc)
        self.e_atr_venc.grid(row=1, column=1, sticky="w", pady=4)

        # Data de pagamento
        lbl(form, "Data de pagamento / atualização:", 2, 0)
        self.e_atr_pag = _entry_make(form, width=14, placeholder="DD/MM/AAAA")
        _mask_full_date(self.e_atr_pag)
        self.e_atr_pag.grid(row=2, column=1, sticky="w", pady=4)
        tk.Label(form, text="(data em que a parcela foi ou será paga)",
                 bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                 font=F(9)).grid(row=2, column=2, sticky="w", padx=4)

        # Índice
        lbl(form, "Índice de correção:", 3, 0)
        self.cb_atr_indice = ttk.Combobox(
            form, state="readonly", width=22,
            values=[v["name"] for v in INDICES.values() if v["serie"] != 11])
        self.cb_atr_indice.set(INDICES["IPCA"]["name"])
        self.cb_atr_indice.grid(row=3, column=1, sticky="w", pady=4)

        # Multa %
        lbl(form, "Multa (%):", 4, 0)
        self.e_atr_multa = _entry_make(form, width=8, placeholder="10")
        self.e_atr_multa.grid(row=4, column=1, sticky="w", pady=4)
        tk.Label(form, text="% sobre valor atualizado",
                 bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                 font=F(9)).grid(row=4, column=2, sticky="w", padx=4)

        # Juros %
        lbl(form, "Juros mensais (%):", 5, 0)
        self.e_atr_juros = _entry_make(form, width=8, placeholder="1")
        self.e_atr_juros.grid(row=5, column=1, sticky="w", pady=4)
        tk.Label(form, text="% a.m. sobre valor atualizado",
                 bg=COLOR_PANEL, fg=COLOR_SUBTLE,
                 font=F(9)).grid(row=5, column=2, sticky="w", padx=4)

        # Botões
        btn_bar = tk.Frame(pad, bg=COLOR_PANEL)
        btn_bar.pack(fill="x", pady=(16, 0))
        ttk.Button(btn_bar, text="Limpar",
                   style="BCBSmall.TButton",
                   command=self._atraso_limpar).pack(side="left", padx=(0, 8))
        self.btn_atr_calc = ttk.Button(
            btn_bar, text="Calcular atraso",
            style="BCB.TButton",
            command=self._atraso_calc)
        self.btn_atr_calc.pack(side="right")

        # Frame de resultado
        self.atr_result_frame = tk.Frame(pag, bg=COLOR_BG)
        self.atr_result_frame.pack(fill="x", pady=(4, 0))

    # ------------------------------------------------------------------ #
    # Exportar PDF — Atraso de Parcela                                    #
    # ------------------------------------------------------------------ #

    def _atraso_limpar(self):
        """Limpa todos os campos da aba Atraso de Parcela."""
        for entry, placeholder in [
            (self.e_atr_valor, "0,00"),
            (self.e_atr_venc,  "DD/MM/AAAA"),
            (self.e_atr_pag,   "DD/MM/AAAA"),
            (self.e_atr_multa, "10"),
            (self.e_atr_juros, "1"),
        ]:
            entry.delete(0, "end")
            entry.insert(0, placeholder)
            entry.configure(fg=COLOR_SUBTLE if hasattr(entry, "_is_placeholder")
                            else COLOR_TEXT)
        self.cb_atr_indice.set(INDICES["IPCA"]["name"])
        for w in self.atr_result_frame.winfo_children():
            w.destroy()

    def _atraso_calc(self):
        """Lê os campos da aba Atraso, valida e dispara o cálculo."""
        try:
            valor = parse_valor_br(_entry_value(self.e_atr_valor))
            if valor is None or valor <= 0:
                raise ValueError()
        except Exception:
            return messagebox.showerror("Validação", "Valor da parcela inválido.")

        data_venc = parse_date_br(_entry_value(self.e_atr_venc))
        if not data_venc:
            return messagebox.showerror("Validação", "Data de vencimento inválida.")
        data_pag = parse_date_br(_entry_value(self.e_atr_pag))
        if not data_pag:
            return messagebox.showerror("Validação", "Data de pagamento/atualização inválida.")

        try:
            multa_str = _entry_value(self.e_atr_multa).replace(",", ".")
            multa_pct = Decimal(multa_str) / Decimal("100")
        except Exception:
            multa_pct = Decimal("0.10")
        try:
            juros_str = _entry_value(self.e_atr_juros).replace(",", ".")
            juros_pct = Decimal(juros_str) / Decimal("100")
        except Exception:
            juros_pct = Decimal("0.01")

        indice_nome = self.cb_atr_indice.get()
        indice_key = next(
            (k for k, v in INDICES.items() if v["name"] == indice_nome), "IPCA")

        config = {
            "data_vencimento":   data_venc,
            "data_pagamento":    data_pag,
            "valor_parcela":     valor,
            "multa_pct":         multa_pct,
            "juros_mensais_pct": juros_pct,
            "indice_key":        indice_key,
        }

        for w in self.atr_result_frame.winfo_children():
            w.destroy()
        self.btn_atr_calc.config(state="disabled")
        loading = tk.Label(self.atr_result_frame,
                           text="Calculando...", bg=COLOR_PANEL,
                           fg=COLOR_BCB_BLUE, font=F(10, "italic"),
                           pady=20)
        loading.pack()
        limpar_cache_api()

        def progress(msg):
            try:
                self.after(0, lambda: loading.config(text="" + msg))
            except Exception:
                pass

        def worker():
            try:
                res = calcular_atraso_parcela(config, progress_cb=progress)
                self.after(0, lambda: self._render_atraso_result(res))
            except Exception as e:
                err = str(e)
                self.after(0, lambda: (
                    loading.destroy(),
                    messagebox.showerror("Erro no cálculo", err),
                    self.btn_atr_calc.config(state="normal")
                ))

        threading.Thread(target=worker, daemon=True).start()

    def _render_atraso_result(self, res):
        """Exibe o resultado do cálculo de atraso de parcela."""
        self.btn_atr_calc.config(state="normal")
        self.atr_resultado = res

        for w in self.atr_result_frame.winfo_children():
            w.destroy()

        frame = _cartao(self.atr_result_frame, "Resultado — Atraso de Parcela")
        frame.pack(fill="x", pady=(8, 0))

        def row(label, value, bold=False, color=COLOR_TEXT):
            r = tk.Frame(frame, bg=COLOR_RESULT_BG)
            r.pack(fill="x", padx=12, pady=2)
            tk.Label(r, text=label, bg=COLOR_RESULT_BG, fg=COLOR_SUBTLE,
                     font=F(9), anchor="w", width=34).pack(side="left")
            tk.Label(r, text=value, bg=COLOR_RESULT_BG, fg=color,
                     font=F(14, "bold") if bold else F(10),
                     anchor="e").pack(side="right")

        row("Índice utilizado:", res["indice_nome"])
        row("Valor original:", fmt_brl(res["valor_parcela"]))
        row("Fator de correção:", fmt_fator(res["fator"]))
        row("Valor atualizado:", fmt_brl(res["valor_atualizado"]))
        row(f"Multa ({float(res['multa_pct']*100):.0f}%):",
            fmt_brl(res["multa"]))
        row(f"Juros ({float(res['juros_mensais_pct']*100):.1f}% × "
            f"{float(res['meses_atraso']):.2f} meses):".replace(".", ","),
            fmt_brl(res["juros"]))

        tk.Frame(frame, bg=COLOR_BORDA, height=1).pack(fill="x", padx=12, pady=4)

        row("TOTAL A PAGAR:", fmt_brl(res["total"]),
            bold=True, color=COLOR_RESULT_OK)

        btn_row = tk.Frame(frame, bg=COLOR_RESULT_BG)
        btn_row.pack(fill="x", padx=12, pady=(8, 12))
        ttk.Button(btn_row, text="Exportar PDF",
                   style="BCBSmall.TButton",
                   command=self._atraso_export_pdf).pack(side="right")
        self._mostrar_resultado(frame)

    def _atraso_export_pdf(self):
        path = filedialog.asksaveasfilename(
                        title="Salvar PDF",
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialfile="atraso_parcela.pdf")
        if not path:
            return
        try:
            exportar_pdf_atraso(path, self.atr_resultado)
            messagebox.showinfo("Exportar", f"PDF salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))


# ===================== Ponto de entrada ===================== #

if __name__ == "__main__":
    app = CalculadoraApp()
    app.mainloop()
