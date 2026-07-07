import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import threading
import os
import re
import unicodedata
from datetime import datetime
from pathlib import Path

# ─────────────────────────────────────────────
# CONFIGURAÇÕES E MAPEAMENTO DE COLUNAS
# ─────────────────────────────────────────────
COLUNAS_SAIDA = [
    "DESTINO",
    "FILIAL",
    "NOME",
    "TIPO",
    "LOGRADOURO",
    "NÚMERO",
    "COMPLEMENTO",
    "CEP",
    "BAIRRO",
    "CIDADE",
    "UF",
    "NOME GERENTE",
    "E-MAIL NOMINAL GERENTE",
    "NOME CONS ADM LOJA",
    "E-MAIL CONS ADM LOJA NOMINAL",
]

# ─────────────────────────────────────────────
# LÓGICA DE LIMPEZA E ENDEREÇO (PONTO DE PIVÔ)
# ─────────────────────────────────────────────
def limpar_lixo_texto(texto):
    if not isinstance(texto, str):
        texto = str(texto) if pd.notna(texto) else ""
    t = texto.strip()
    if re.fullmatch(r"[0\s\-,().]+", t):
        return ""
    if t.lower() in ["nan", "nulo", "none", "nat"]:
        return ""
    return t

def normalizar_uf(texto):
    ufs_br = {
        "AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA",
        "MT", "MS", "MG", "PA", "PB", "PR", "PE", "PI", "RJ", "RN",
        "RS", "RO", "RR", "SC", "SP", "SE", "TO",
    }
    if isinstance(texto, str):
        t = texto.strip().upper()
        if t in ufs_br:
            return t
    return None

NOMES_UF_BR = {
    "AC": "ACRE", "AL": "ALAGOAS", "AP": "AMAPA", "AM": "AMAZONAS",
    "BA": "BAHIA", "CE": "CEARA", "DF": "DISTRITO FEDERAL", "ES": "ESPIRITO SANTO",
    "GO": "GOIAS", "MA": "MARANHAO", "MT": "MATO GROSSO", "MS": "MATO GROSSO DO SUL",
    "MG": "MINAS GERAIS", "PA": "PARA", "PB": "PARAIBA", "PR": "PARANA",
    "PE": "PERNAMBUCO", "PI": "PIAUI", "RJ": "RIO DE JANEIRO", "RN": "RIO GRANDE DO NORTE",
    "RS": "RIO GRANDE DO SUL", "RO": "RONDONIA", "RR": "RORAIMA", "SC": "SANTA CATARINA",
    "SP": "SAO PAULO", "SE": "SERGIPE", "TO": "TOCANTINS",
}

def normalizar_busca(texto):
    texto = limpar_lixo_texto(texto)
    if not texto:
        return ""
    texto = unicodedata.normalize("NFKD", str(texto))
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    texto = texto.upper()
    texto = re.sub(r"[^A-Z0-9]+", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()

def termos_uf_busca(uf):
    uf_norm = normalizar_busca(uf)
    termos = []
    if uf_norm:
        termos.append(uf_norm)
        if uf_norm in NOMES_UF_BR:
            termos.append(NOMES_UF_BR[uf_norm])
        else:
            for sigla, nome in NOMES_UF_BR.items():
                if uf_norm == nome:
                    termos.append(sigla)
                    break
    return termos

def parece_cep(texto, cep_referencia=""):
    texto = limpar_lixo_texto(texto)
    if not texto:
        return False

    cep_digits = re.sub(r"\D", "", texto)
    ref_digits = re.sub(r"\D", "", limpar_lixo_texto(cep_referencia))

    if re.fullmatch(r"\d{5}-?\d{3}", texto.strip()):
        return True
    if ref_digits and len(ref_digits) == 8 and cep_digits == ref_digits:
        return True
    if re.fullmatch(r"\d{7,8}", texto.strip()):
        return True

    return False

def extrair_cep_texto(texto):
    texto = limpar_lixo_texto(texto)
    if not texto:
        return ""

    m = re.search(r"\b(\d{5})[- ]?(\d{3})\b", texto)
    if m:
        return f"{m.group(1)}{m.group(2)}"

    return ""

def normalizar_cep_loja_encerrada(cep_raw, *campos_busca):
    cep = limpar_lixo_texto(cep_raw)
    cep_digits = re.sub(r"\D", "", cep)

    if not cep_digits or cep_digits == "0":
        for campo in campos_busca:
            cep_digits = extrair_cep_texto(campo)
            if cep_digits:
                break

    if len(cep_digits) == 8:
        return cep_digits
    if len(cep_digits) == 7:
        return cep_digits.zfill(8)
    if cep_digits == "0":
        return ""

    return cep_digits or cep

def remover_cep_texto(texto, cep_referencia=""):
    if not texto:
        return ""

    texto_limpo = str(texto)
    texto_limpo = re.sub(
        r"\s*,?\s*\bCEP\b\.?:?\s*\d{5}[- ]?\d{3}\b",
        " ",
        texto_limpo,
        flags=re.I,
    )
    texto_limpo = re.sub(r"\bCEP\b\.?:?", " ", texto_limpo, flags=re.I)

    cep_digits = re.sub(r"\D", "", limpar_lixo_texto(cep_referencia))
    if len(cep_digits) == 8:
        cep_fmt = rf"{cep_digits[:5]}[- ]?{cep_digits[5:]}"
        texto_limpo = re.sub(rf"\b{cep_fmt}\b", " ", texto_limpo)
        texto_limpo = re.sub(rf"\b{re.escape(cep_digits)}\b", " ", texto_limpo)

    return re.sub(r"\s+", " ", texto_limpo).strip(" ,-/")

def termo_para_regex_normalizado(termo):
    termo_norm = normalizar_busca(termo)
    if not termo_norm:
        return ""
    return r"\s*".join(re.escape(parte) for parte in termo_norm.split())

def remover_refs_endereco_normalizado(texto, bairro, cidade, uf, cep):
    texto_norm = normalizar_busca(texto)
    if not texto_norm:
        return ""

    texto_norm = re.sub(r"\bCEP\b", " ", texto_norm)
    texto_norm = re.sub(r"\b\d{5}\s?\d{3}\b", " ", texto_norm)

    cep_digits = re.sub(r"\D", "", limpar_lixo_texto(cep))
    termos = [bairro, cidade, *termos_uf_busca(uf)]
    if len(cep_digits) == 8:
        termos.extend([cep_digits, f"{cep_digits[:5]} {cep_digits[5:]}"])

    termos_norm = sorted(
        {normalizar_busca(termo) for termo in termos if normalizar_busca(termo)},
        key=len,
        reverse=True,
    )

    for termo in termos_norm:
        padrao = termo_para_regex_normalizado(termo)
        if not padrao:
            continue

        if len(termo) == 2 and termo.isalpha():
            texto_norm = re.sub(rf"(?<![A-Z0-9]){padrao}(?![A-Z0-9])|{padrao}$", " ", texto_norm)
        else:
            texto_norm = re.sub(padrao, " ", texto_norm)

    texto_norm = re.sub(r"\bB(?:AIRRO)?\b", " ", texto_norm)
    texto_norm = re.sub(r"[^A-Z0-9]+", " ", texto_norm)
    return re.sub(r"\s+", " ", texto_norm).strip()

def sobra_so_repete_endereco_loja(texto, bairro, cidade, uf, cep):
    texto_norm = normalizar_busca(texto)
    if not texto_norm:
        return True

    sobra_norm = remover_refs_endereco_normalizado(texto, bairro, cidade, uf, cep)
    if not sobra_norm:
        return True

    uf_norm = normalizar_busca(normalizar_uf(uf) or uf)
    if (
        uf_norm
        and re.search(rf"{re.escape(uf_norm)}$", texto_norm)
        and not re.search(r"\d", sobra_norm)
        and len(sobra_norm.split()) <= 3
    ):
        return True

    return False

def limpar_sobra_endereco_loja(texto, bairro, cidade, uf, cep):
    texto = limpar_lixo_texto(texto)
    if not texto:
        return ""
    if sobra_so_repete_endereco_loja(texto, bairro, cidade, uf, cep):
        return ""

    cep_digits = re.sub(r"\D", "", cep)
    termos = [
        bairro,
        cidade,
        *termos_uf_busca(uf),
        cep,
        cep_digits,
        f"{cep_digits[:5]}-{cep_digits[5:]}" if len(cep_digits) == 8 else "",
    ]

    texto = remover_cep_texto(texto, cep)
    texto = remover_repeticoes(texto, termos)
    texto = re.sub(r"\bB(?:AIRRO)?\.?\b", "", texto, flags=re.I)
    return re.sub(r"\s+", " ", texto).strip(" .,-/")

def texto_tem_marcador_complemento_loja(texto):
    texto_norm = normalizar_busca(texto)
    if not texto_norm:
        return False

    return bool(re.search(
        r"(?:^|\b)(?:LJ|LJS|LOJA|LOJAS|LUC|LUCS|SUC|SUCS|SL|SALA|SALAS|SALAO|BOX|PISO|PAV|PAVIMENTO|ANC|ANCORA|LC|ESPACO|COMERCIAL)(?:\b|\d)",
        texto_norm,
    ))

def texto_termina_com_marcador_complemento_loja(texto):
    texto_norm = normalizar_busca(texto)
    if not texto_norm:
        return False

    return bool(re.search(
        r"\b(?:LJ|LJS|LOJA|LOJAS|LUC|LUCS|SUC|SUCS|SL|SALA|SALAS|SALAO|BOX|PISO|PAV|PAVIMENTO|ANC|ANCORA|LC)$",
        texto_norm,
    ))

def remover_repeticoes(texto, lista_termos):
    if not texto:
        return ""
    texto_limpo = str(texto)
    for termo in lista_termos:
        termo = limpar_lixo_texto(termo)
        if termo and len(termo) > 1:
            padrao = rf'\b{re.escape(termo)}\b'
            texto_limpo = re.sub(padrao, '', texto_limpo, flags=re.IGNORECASE)
    
    texto_limpo = re.sub(r'[,/\-]\s*[,/\-]', ',', texto_limpo)
    return texto_limpo.strip(' ,-/')

def parse_endereco_cd(end_raw, num_raw, comp_raw,
                      bairro_raw, cidade_raw, uf_raw, cep_raw):

    logradouro = limpar_lixo_texto(end_raw)
    numero = limpar_lixo_texto(num_raw)
    complemento = limpar_lixo_texto(comp_raw)
    bairro = limpar_lixo_texto(bairro_raw)
    cidade = limpar_lixo_texto(cidade_raw)
    uf = limpar_lixo_texto(uf_raw)
    cep = limpar_lixo_texto(cep_raw)

    logradouro = logradouro.upper().strip()
    numero = numero.upper().strip()
    complemento = complemento.upper().strip()

    numero = re.sub(r'\bMETROS\b', '', numero).strip()
    if complemento == "METROS":
        complemento = ""

    if numero == "S" and complemento.startswith("N"):
        numero = "S/N"
        complemento = re.sub(r'^N[\s,\-]*', '', complemento)

    if "AVENIDA Z" in logradouro and "150" in logradouro:
        logradouro = "AVENIDA Z"
        if "ARMAZ" in numero:
            numero = "150"
            complemento = "ARMAZÉM 24"

    if not re.fullmatch(r'\d+\s*-\s*\d+', numero):
        m = re.match(
            r'^(S/N|KM\s*[\d+.,]+|\d+[A-Z]?)\s*[-,/]+\s*(.+)$',
            numero,
            re.I
        )
        if m:
            numero = m.group(1).strip()
            extra = m.group(2).strip()
            if complemento:
                complemento = f"{extra}, {complemento}"
            else:
                complemento = extra

    if re.match(r'^(QUADRA|QD|LOTE|LT)\b', numero, re.I):
        if complemento:
            complemento = f"{numero}, {complemento}"
        else:
            complemento = numero
        numero = "S/N"

    if numero and numero != "S/N":
        num_esc = re.escape(numero)
        m = re.match(
            rf'^(.*?)\s*,?\s*{num_esc}\b(.*)$',
            logradouro,
            re.I
        )
        if m:
            novo_log = m.group(1).strip(" ,-")
            sobra = m.group(2).strip(" ,-")
            if novo_log:
                logradouro = novo_log
            if sobra:
                if complemento:
                    complemento = f"{sobra}, {complemento}"
                else:
                    complemento = sobra

    if "KM" in numero:
        km_match = re.search(r'(\d+)', numero)
        if km_match:
            n = km_match.group(1)
            logradouro = re.sub(
                rf',\s*{n}\b',
                '',
                logradouro,
                flags=re.I
            )

    if not cep:
        for campo in [logradouro, complemento]:
            m = re.search(
                r'(\d{5})[- ]?(\d{3})',
                campo
            )
            if m:
                cep = f"{m.group(1)}-{m.group(2)}"
                break

    cep_digits = re.sub(r'\D', '', cep)
    termos = [
        bairro,
        cidade,
        uf,
        cep,
        cep_digits,
        f"{cep_digits[:5]}-{cep_digits[5:]}"
        if len(cep_digits) == 8 else ""
    ]

    logradouro = remover_repeticoes(logradouro, termos)
    complemento = remover_repeticoes(complemento, termos)

    if "FERNÃO DIAS" in logradouro:
        complemento = re.sub(
            r'(?i)ROD\.?\s*FERN[ÃA]O\s*DIAS',
            '',
            complemento
        )
        complemento = re.sub(
            r'\b\d{5}-?\d{3}\b',
            '',
            complemento
        )
        complemento = complemento.strip(" ,-")
        if complemento == "937":
            complemento = "KM 937"

    if re.fullmatch(r'(\d+)\s*,\s*\1', complemento):
        complemento = ""

    logradouro = re.sub(r'\s+', ' ', logradouro).strip(" ,-")
    numero = re.sub(r'\s+', ' ', numero).strip(" ,-")
    complemento = re.sub(r'\s+', ' ', complemento).strip(" ,-")

    return {
        "logradouro": logradouro.title(),
        "numero": numero.upper(),
        "complemento": complemento.title(),
        "bairro": bairro.title(),
        "cidade": cidade.title(),
        "uf": uf.upper(),
        "cep": cep
    }

def parse_endereco_loja(end_raw, num_raw, comp_raw,
                        bairro_raw, cidade_raw, uf_raw, cep_raw):

    logradouro = limpar_lixo_texto(end_raw)
    numero = limpar_lixo_texto(num_raw)
    complemento = limpar_lixo_texto(comp_raw)
    bairro = limpar_lixo_texto(bairro_raw)
    cidade = limpar_lixo_texto(cidade_raw)
    uf = limpar_lixo_texto(uf_raw)
    cep = limpar_lixo_texto(cep_raw)

    if parece_cep(numero, cep):
        if not cep:
            cep = extrair_cep_texto(numero) or numero
        numero = ""

    if not cep:
        cep = extrair_cep_texto(logradouro) or extrair_cep_texto(complemento)

    logradouro = remover_cep_texto(logradouro, cep)
    complemento = remover_cep_texto(complemento, cep)

    def adicionar_sobra(sobra):
        nonlocal complemento
        sobra = limpar_sobra_endereco_loja(sobra, bairro, cidade, uf, cep)
        if not sobra:
            return
        sobra_norm = re.sub(r"\s+", "", normalizar_busca(sobra))
        complemento_norm = re.sub(r"\s+", "", normalizar_busca(complemento))
        if complemento_norm and (
            sobra_norm == complemento_norm
            or sobra_norm in complemento_norm
            or complemento_norm in sobra_norm
        ):
            return
        if complemento:
            complemento = f"{complemento}, {sobra}"
        else:
            complemento = sobra

    if logradouro:
        logradouro = re.sub(r',?\s*(?:N[°ºo]?\.?|Número)\s+(?=\d|S/N)', ', ', logradouro, flags=re.I)

    if numero and logradouro:
        num_esc = re.escape(numero)
        matches = list(re.finditer(rf"\s*,?\s*{num_esc}\b", logradouro, re.I))
        if matches:
            match = matches[-1]
            novo_log = logradouro[:match.start()].strip(" ,-/")
            sobra = logradouro[match.end():].strip(" ,-/")
            if novo_log:
                logradouro = novo_log
                adicionar_sobra(sobra)

    if not numero and logradouro:
        numero_pattern = r"(S/N|\d{1,6}(?:-\d{1,6})?(?:[A-Z](?![A-Z0-9]))?)"
        match = None

        match = re.search(rf"^(.*?),\s*{numero_pattern}[\s,\-]*(.*)$", logradouro, re.I)

        if not match:
            match = re.search(r"^(.*?)\s+(S/N)(?:\b|[\s,\-]+)(.*)$", logradouro, re.I)

        if match:
            candidato = match.group(2).strip()
            if not parece_cep(candidato, cep):
                logradouro = match.group(1).strip(" ,-/")
                numero = candidato
                adicionar_sobra(match.group(3).strip() if len(match.groups()) > 2 else "")

        if not numero:
            candidatos = list(re.finditer(r"(?<![A-Z0-9])(\d{1,6}(?:-\d{1,6})?[A-Z]?)(?![A-Z0-9])", logradouro, re.I))
            for cand in reversed(candidatos):
                candidato = cand.group(1).strip()
                if parece_cep(candidato, cep):
                    continue

                novo_log = logradouro[:cand.start()].strip(" ,-/")
                sobra_raw = logradouro[cand.end():]
                sobra = sobra_raw.strip(" ,-/")
                tem_separador_complemento = bool(re.match(r"\s*[-,]\s*", sobra_raw))
                sobra_limpa = limpar_sobra_endereco_loja(sobra, bairro, cidade, uf, cep)
                tem_complemento_sem_separador = (
                    texto_tem_marcador_complemento_loja(sobra)
                    or texto_tem_marcador_complemento_loja(sobra_limpa)
                )

                if not novo_log:
                    continue
                if texto_termina_com_marcador_complemento_loja(novo_log):
                    continue
                if (
                    sobra
                    and not tem_separador_complemento
                    and not sobra_so_repete_endereco_loja(sobra, bairro, cidade, uf, cep)
                    and not tem_complemento_sem_separador
                ):
                    continue

                logradouro = novo_log
                numero = candidato
                adicionar_sobra(sobra)
                break

    if not numero:
        numero = "S/N"

    if " - " in logradouro:
        partes = logradouro.split(" - ", 1)
        logradouro = partes[0].strip()
        sobra_hifen = limpar_sobra_endereco_loja(partes[1].strip(), bairro, cidade, uf, cep)
        
        if sobra_hifen:
            if complemento:
                complemento = f"{complemento}, {sobra_hifen}"
            else:
                complemento = sobra_hifen

    cep_digits = re.sub(r'\D', '', cep)
    termos_repetidos = [
        bairro,
        cidade,
        uf,
        cep,
        cep_digits,
        f"{cep_digits[:5]}-{cep_digits[5:]}" if len(cep_digits) == 8 else ""
    ]

    logradouro = remover_repeticoes(logradouro, termos_repetidos)
    complemento = remover_repeticoes(complemento, termos_repetidos)

    logradouro = re.sub(r'\s+', ' ', logradouro).strip(" ,-/")
    complemento = re.sub(r'\s+', ' ', complemento).strip(" ,-/")

    return {
        "logradouro": logradouro.title(),
        "numero": numero.upper(),
        "complemento": complemento.title(),
        "bairro": bairro.title(),
        "cidade": cidade.title(),
        "uf": normalizar_uf(uf) or uf.upper(),
        "cep": cep
    }

def parse_endereco_loja_encerrada(end_raw, num_raw, comp_raw,
                                  bairro_raw, cidade_raw, uf_raw, cep_raw):
    logradouro = limpar_lixo_texto(end_raw)
    numero = limpar_lixo_texto(num_raw)
    complemento = limpar_lixo_texto(comp_raw)
    bairro = limpar_lixo_texto(bairro_raw)
    cidade = limpar_lixo_texto(cidade_raw)
    uf = limpar_lixo_texto(uf_raw)
    cep = normalizar_cep_loja_encerrada(cep_raw, end_raw, comp_raw)

    if parece_cep(numero, cep):
        numero = ""

    if not cep:
        cep = normalizar_cep_loja_encerrada(extrair_cep_texto(logradouro) or extrair_cep_texto(complemento))

    logradouro = remover_cep_texto(logradouro, cep)
    complemento = remover_cep_texto(complemento, cep)
    logradouro = re.sub(r"(?<=\d)(?=[A-Z]{2,}\b)", " ", logradouro)

    marcador_complemento = r"\b(?:MEGA\s+)?(?:LJ|LJS|LOJA|LOJAS|LUC|LUCS|SUC|SUCS|SL|SALA|SALAS|SALAO|BOX|PISO|PAV|PAVIMENTO|ANC|ANCORA|LC|ESPACO|COMERCIAL)\b"

    def adicionar_sobra(sobra):
        nonlocal complemento
        sobra_original_norm = normalizar_busca(sobra)
        uf_no_fim = any(
            termo and re.search(rf"{re.escape(termo)}$", sobra_original_norm)
            for termo in termos_uf_busca(uf)
        )
        if uf_no_fim and not re.search(r"\d", sobra_original_norm) and not texto_tem_marcador_complemento_loja(sobra):
            return

        sobra = limpar_sobra_endereco_loja(sobra, bairro, cidade, uf, cep)
        sobra = re.sub(r"\bN[AÃ]O\s+TEM\b", "", sobra, flags=re.I)
        sobra = re.sub(r"\s+", " ", sobra).strip(" .,-/")
        if not sobra:
            return

        sobra_norm = re.sub(r"\s+", "", normalizar_busca(sobra))
        complemento_norm = re.sub(r"\s+", "", normalizar_busca(complemento))
        if complemento_norm and (
            sobra_norm == complemento_norm
            or sobra_norm in complemento_norm
            or complemento_norm in sobra_norm
        ):
            return

        if complemento:
            complemento = f"{complemento}, {sobra}"
        else:
            complemento = sobra

    def candidato_eh_parte_do_logradouro(pos_inicio):
        tokens = normalizar_busca(logradouro[:pos_inicio]).split()
        if not tokens:
            return False

        anterior = tokens[-1]
        if anterior in {
            "AV", "AVN", "AVENIDA", "R", "RUA", "ROD", "RODOVIA",
            "BR", "BA", "SC", "RS", "SP", "RJ", "MG", "GO", "PR",
            "RST", "VIA", "Q", "QD", "QS", "QNE", "QNM", "CNM", "C",
            "BL", "BLOCO",
        }:
            return True

        if len(tokens) >= 2 and tokens[-2] in {"ROD", "RODOVIA", "VIA"}:
            return True

        return False

    def sobra_indica_numero_predial(sobra):
        sobra_norm = normalizar_busca(sobra)
        if not sobra_norm:
            return True

        if re.match(r"^[-,]", str(sobra).strip()):
            return True

        if texto_tem_marcador_complemento_loja(sobra):
            return True

        termos = [bairro, cidade, *termos_uf_busca(uf)]
        for termo in termos:
            termo_norm = normalizar_busca(termo)
            if termo_norm and termo_para_regex_normalizado(termo_norm):
                if re.search(termo_para_regex_normalizado(termo_norm), sobra_norm):
                    return True

        if any(sobra_norm.startswith(p) for p in [
            "CENTRO", "JD", "JARDIM", "VL", "VILA", "PQ", "PARQUE",
            "SETOR", "BAIRRO", "B", "AGUA", "SANTA", "SANTO", "SAO",
        ]):
            return True

        return False

    if logradouro:
        logradouro = re.sub(r',?\s*(?:N[°ºo]?\.?|Número)\s+(?=\d|S/N)', ', ', logradouro, flags=re.I)

    if numero and logradouro:
        num_esc = re.escape(numero)
        matches = list(re.finditer(rf"\s*,?\s*{num_esc}\b", logradouro, re.I))
        if matches:
            match = matches[-1]
            novo_log = logradouro[:match.start()].strip(" ,-/")
            sobra = logradouro[match.end():].strip(" ,-/")
            if novo_log:
                logradouro = novo_log
                adicionar_sobra(sobra)

    if not numero and logradouro:
        sn = re.search(r"^(.*?)\s+(S/N)(?:\b|[\s,\-]+)(.*)$", logradouro, re.I)
        if sn:
            logradouro = sn.group(1).strip(" ,-/")
            numero = "S/N"
            adicionar_sobra(sn.group(3).strip())

    if not numero and logradouro:
        numero_pattern = r"(S/N|\d{1,6}(?:-\d{1,6})?(?:[A-Z](?![A-Z0-9]))?)"
        match = re.search(rf"^(.*?),\s*{numero_pattern}[\s,\-]*(.*)$", logradouro, re.I)
        if match:
            candidato = match.group(2).strip()
            if not parece_cep(candidato, cep) and not texto_tem_marcador_complemento_loja(match.group(1)):
                logradouro = match.group(1).strip(" ,-/")
                numero = candidato
                adicionar_sobra(match.group(3).strip())

    if not numero and logradouro:
        candidatos = list(re.finditer(
            r"(?<![A-Z0-9])(\d{1,6}(?:-\d{1,6})?(?:[A-Z](?![A-Z0-9]))?)(?![A-Z0-9])",
            logradouro,
            re.I,
        ))

        for cand in candidatos:
            candidato = cand.group(1).strip()
            if (
                parece_cep(candidato, cep)
                or candidato_eh_parte_do_logradouro(cand.start())
                or texto_tem_marcador_complemento_loja(logradouro[:cand.start()])
            ):
                continue

            novo_log = logradouro[:cand.start()].strip(" ,-/")
            sobra = logradouro[cand.end():].strip(" ,-/")
            if not novo_log or texto_termina_com_marcador_complemento_loja(novo_log):
                continue
            if not sobra_indica_numero_predial(sobra):
                continue

            logradouro = novo_log
            numero = candidato
            adicionar_sobra(sobra)
            break

    if not numero and logradouro:
        marcador = re.search(marcador_complemento, logradouro, re.I)
        if marcador and marcador.start() > 0:
            adicionar_sobra(logradouro[marcador.start():])
            logradouro = logradouro[:marcador.start()].strip(" ,-/")

    if not numero:
        numero = "S/N"

    if " - " in logradouro:
        partes = logradouro.split(" - ", 1)
        logradouro = partes[0].strip()
        adicionar_sobra(partes[1].strip())

    cep_digits = re.sub(r"\D", "", cep)
    preservar_uf_via = bool(re.search(
        r"\b(?:ROD|RODOVIA|VIA)\s+(?:AC|AL|AP|AM|BA|CE|DF|ES|GO|MA|MT|MS|MG|PA|PB|PR|PE|PI|RJ|RN|RS|RO|RR|SC|SP|SE|TO)\s*\d",
        normalizar_busca(logradouro),
    ))
    termos_uf = [] if preservar_uf_via else termos_uf_busca(uf)
    termos_repetidos = [
        bairro,
        cidade,
        *termos_uf,
        cep,
        cep_digits,
        f"{cep_digits[:5]}-{cep_digits[5:]}" if len(cep_digits) == 8 else "",
    ]
    termos_complemento = [
        bairro,
        cidade,
        *termos_uf_busca(uf),
        cep,
        cep_digits,
        f"{cep_digits[:5]}-{cep_digits[5:]}" if len(cep_digits) == 8 else "",
    ]

    logradouro = remover_repeticoes(logradouro, termos_repetidos)
    complemento = remover_repeticoes(complemento, termos_complemento)
    logradouro = re.sub(r"\bSIGLA\b", "", logradouro, flags=re.I)
    logradouro = re.sub(r"\bN[AÃ]O\s+TEM\b", "", logradouro, flags=re.I)
    complemento = re.sub(r"\bN[AÃ]O\s+TEM\b", "", complemento, flags=re.I)

    logradouro = re.sub(r"\s+", " ", logradouro).strip(" ,-/")
    complemento = re.sub(r"\s+", " ", complemento).strip(" ,-/")

    return {
        "logradouro": logradouro.title(),
        "numero": numero.upper(),
        "complemento": complemento.title(),
        "bairro": bairro.title(),
        "cidade": cidade.title(),
        "uf": normalizar_uf(uf) or uf.upper(),
        "cep": normalizar_cep_loja_encerrada(cep),
    }

# ─────────────────────────────────────────────
# GERAÇÃO DO EXCEL FINAL
# ─────────────────────────────────────────────
HEADER_COLOR = "1F3864"
HEADER_FONT_COLOR = "FFFFFF"
ALT_ROW_COLOR = "EBF0FA"
BORDER_COLOR = "B8C4D8"

def formatar_excel(ws, num_rows):
    header_fill = PatternFill("solid", fgColor=HEADER_COLOR)
    header_font = Font(name="Arial", bold=True, color=HEADER_FONT_COLOR, size=10)
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    normal_font = Font(name="Arial", size=9)
    normal_align = Alignment(vertical="center", wrap_text=False)
    alt_fill = PatternFill("solid", fgColor=ALT_ROW_COLOR)
    thin = Side(style="thin", color=BORDER_COLOR)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, col_name in enumerate(COLUNAS_SAIDA, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border
    ws.row_dimensions[1].height = 30

    for row in range(2, num_rows + 2):
        fill = alt_fill if row % 2 == 0 else None
        for col in range(1, len(COLUNAS_SAIDA) + 1):
            cell = ws.cell(row=row, column=col)
            if fill: cell.fill = fill
            cell.font = normal_font
            cell.alignment = normal_align
            cell.border = border
        ws.row_dimensions[row].height = 16

    larguras = {
        "DESTINO": 16, "FILIAL": 10, "NOME": 30, "TIPO": 14, "LOGRADOURO": 40,
        "NÚMERO": 10, "COMPLEMENTO": 20, "CEP": 12, "BAIRRO": 22,
        "CIDADE": 22, "UF": 6, "NOME GERENTE": 28,
        "E-MAIL NOMINAL GERENTE": 32, "NOME CONS ADM LOJA": 28,
        "E-MAIL CONS ADM LOJA NOMINAL": 32,
    }
    for col_idx, col_name in enumerate(COLUNAS_SAIDA, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = larguras.get(col_name, 18)

def gerar_excel_final(df_resultado, caminho_saida):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Relatório Integrado"
    ws.freeze_panes = "A2"
    for row_idx, row in df_resultado.iterrows():
        excel_row = row_idx + 2
        for col_idx, col_name in enumerate(COLUNAS_SAIDA, start=1):
            ws.cell(row=excel_row, column=col_idx, value=row.get(col_name, ""))
    formatar_excel(ws, len(df_resultado))
    wb.save(caminho_saida)

# ─────────────────────────────────────────────
# INTERFACE GRÁFICA (CUSTOMTKINTER)
# ─────────────────────────────────────────────

ctk.set_appearance_mode("Light")  

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Organizador de Roteirização")
        self.geometry("820x650")
        self.resizable(False, False)
        
        # Paleta de Cores Casas Bahia
        self.cb_azul = "#0033C6"
        self.cb_vermelho = "#E71A3B"
        self.cb_fundo = "#F0EFEA"
        
        self.configure(fg_color=self.cb_fundo)

        self.arq_lojas = tk.StringVar()
        self.arq_lojas_encerradas = tk.StringVar()
        self.arq_cds = tk.StringVar()
        self.status_var = tk.StringVar(value="Aguardando arquivos...")

        self._build_ui()

    def _build_ui(self):
        # --- HEADER ---
        header_frame = ctk.CTkFrame(self, fg_color="transparent")
        header_frame.pack(pady=(20, 10), fill="x")

        title = ctk.CTkLabel(header_frame, text="Mestre Organizador de Roteirização",
                             font=("Arial", 24, "bold"), text_color=self.cb_azul)
        title.pack()

        subtitle = ctk.CTkLabel(header_frame, text="Processamento nativo e integração Lojas, Encerradas & CDs",
                                font=("Arial", 12), text_color="#555555")
        subtitle.pack()

        # --- SELEÇÃO DE ARQUIVOS ---
        files_frame = ctk.CTkFrame(self, fg_color="#FFFFFF", corner_radius=10, border_width=1, border_color="#DDDDDD")
        files_frame.pack(padx=30, pady=10, fill="x", ipadx=10, ipady=10)

        self._create_file_row(files_frame, "Lojas:", self.arq_lojas, "Lojas")
        self._create_file_row(files_frame, "Encerradas:", self.arq_lojas_encerradas, "Lojas Encerradas")
        self._create_file_row(files_frame, "CDs:", self.arq_cds, "CDs")

        # --- LOG DE EXECUÇÃO ---
        log_frame = ctk.CTkFrame(self, fg_color="#FFFFFF", corner_radius=10, border_width=1, border_color="#DDDDDD")
        log_frame.pack(padx=30, pady=10, fill="both", expand=True)

        log_label = ctk.CTkLabel(log_frame, text="Log de Execução", font=("Arial", 14, "bold"), text_color=self.cb_azul)
        log_label.pack(anchor="w", padx=15, pady=(10, 0))

        self.log_text = ctk.CTkTextbox(log_frame, font=("Consolas", 12), fg_color="#F8F9FA", 
                                       text_color="#333333", border_width=1, border_color="#EEEEEE")
        self.log_text.pack(padx=15, pady=10, fill="both", expand=True)
        self.log_text.configure(state="disabled")

        # --- STATUS E PROGRESSO ---
        status_frame = ctk.CTkFrame(self, fg_color="transparent")
        status_frame.pack(padx=30, pady=(5, 10), fill="x")

        self.barra = ctk.CTkProgressBar(status_frame, progress_color=self.cb_vermelho, fg_color="#DDDDDD", height=12)
        self.barra.pack(fill="x", pady=(0, 5))
        self.barra.set(0) # Inicia zerada

        status_lbl = ctk.CTkLabel(status_frame, textvariable=self.status_var, font=("Arial", 12), text_color="#555555")
        status_lbl.pack()

        # --- BOTÃO PROCESSAR ---
        self.btn_processar = ctk.CTkButton(self, text="▶ Processar Roteirização",
                                           font=("Arial", 16, "bold"),
                                           fg_color=self.cb_azul, hover_color="#002288",
                                           height=45, command=self._iniciar_processamento)
        self.btn_processar.pack(pady=(0, 20))

    def _create_file_row(self, parent, label_text, string_var, tipo):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", pady=5, padx=10)

        lbl = ctk.CTkLabel(row, text=label_text, width=80, anchor="w", font=("Arial", 12, "bold"), text_color="#333333")
        lbl.pack(side="left")

        entry = ctk.CTkEntry(row, textvariable=string_var, state="readonly", fg_color="#F4F4F4", text_color="#333333", border_color="#CCCCCC")
        entry.pack(side="left", fill="x", expand=True, padx=(5, 10))

        btn = ctk.CTkButton(row, text="📂 Selecionar", width=110,
                            fg_color=self.cb_vermelho, hover_color="#B5122B",
                            font=("Arial", 12, "bold"),
                            command=lambda: self._selecionar_arquivo(string_var, tipo))
        btn.pack(side="right")

    def _selecionar_arquivo(self, var_string, tipo):
        path = filedialog.askopenfilename(
            title=f"Selecione a planilha de {tipo}",
            filetypes=[("Excel files", "*.xlsx *.xls *.xlsm")]
        )
        if path:
            var_string.set(path)
            self._log(f"Planilha de {tipo} vinculada: {Path(path).name}")

    def _log(self, msg):
        self.log_text.configure(state="normal")
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert("end", f"[{ts}] {msg}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _set_status(self, msg, pct=None):
        self.status_var.set(msg)
        if pct is not None:
            self.barra.set(pct / 100.0) 
        self.update_idletasks()

    def _iniciar_processamento(self):
        if not self.arq_lojas.get() and not self.arq_lojas_encerradas.get() and not self.arq_cds.get():
            messagebox.showwarning("Atenção", "Selecione pelo menos uma planilha para processar.")
            return
        self.btn_processar.configure(state="disabled")
        threading.Thread(target=self._processar, daemon=True).start()

    def _processar(self):
        try:
            self._processar_interno()
        except Exception as e:
            self._log(f"❌ Erro fatal: {e}")
            self._set_status("Processamento interrompido com erro.", 0)
            messagebox.showerror("Erro", f"Ocorreu um erro inesperado:\n\n{str(e)}")
        finally:
            self.btn_processar.configure(state="normal")

    def _extrair_linha_universal(self, row, default_destino,
                                 parser_endereco=None, destino_fixo=None):
        val_filial = str(row.get("FILIAL", "")).strip().lower()
        val_nome = str(row.get("NOME", "")).strip().lower()
        if "nenhum filtro" in val_filial or "nenhum filtro" in val_nome:
            return None
        if not val_filial and not val_nome:
            return None

        if destino_fixo:
            destino_final = destino_fixo
        else:
            tipo_str = str(row.get("TIPO", "")).strip().upper()
            if any(p in tipo_str for p in ["CD", "ENTREPOSTO", "TERMINAL", "CENTRO DE DISTRIBUIÇÃO"]):
                destino_final = "CD"
            elif any(p in tipo_str for p in ["RUA", "SHOPPING", "GALERIA", "LOJA"]):
                destino_final = "LOJA"
            else:
                destino_final = default_destino

        nome_ger = row.get("NOME GERENTE", "")
        if pd.isna(nome_ger) or str(nome_ger).strip() == "":
            nome_ger = row.get("RESPONSÁVEL", "")
        if pd.isna(nome_ger) or str(nome_ger).strip() == "":
            nome_ger = row.get("DIRETOR REGIONAL", "")
        email_ger = row.get("E-MAIL NOMINAL GERENTE", "")
        if pd.isna(email_ger) or str(email_ger).strip() == "":
            email_ger = row.get("E-MAIL RESPONSÁVEL", "")
        if pd.isna(email_ger) or str(email_ger).strip() == "":
            email_ger = row.get("E-MAIL DIRETOR REGIONAL", "")
        nome_cons = row.get("NOME CONS ADM LOJA", "")
        email_cons = row.get("E-MAIL CONS ADM LOJA NOMINAL", "")
        
        if destino_final == "CD":
            p = parse_endereco_cd(
                row.get("ENDEREÇO", ""), 
                row.get("NÚMERO", ""), 
                row.get("COMPLEMENTO", ""),
                row.get("BAIRRO", ""), 
                row.get("CIDADE", ""), 
                row.get("UF", ""), 
                row.get("CEP", "")
            )
        else:
            parser = parser_endereco or parse_endereco_loja
            p = parser(
                row.get("ENDEREÇO", ""), 
                row.get("NÚMERO", ""), 
                row.get("COMPLEMENTO", ""),
                row.get("BAIRRO", ""), 
                row.get("CIDADE", ""), 
                row.get("UF", ""), 
                row.get("CEP", "")
        )

        return {
            "DESTINO": destino_final,
            "FILIAL": row.get("FILIAL", ""),
            "NOME": limpar_lixo_texto(row.get("NOME", "")),
            "TIPO": row.get("TIPO", ""),
            "LOGRADOURO": p.get("logradouro", ""),
            "NÚMERO": p.get("numero", ""),
            "COMPLEMENTO": p.get("complemento", ""),
            "CEP": p.get("cep", ""),
            "BAIRRO": p.get("bairro", ""),
            "CIDADE": p.get("cidade", ""),
            "UF": p.get("uf", ""),
            "NOME GERENTE": limpar_lixo_texto(nome_ger),
            "E-MAIL NOMINAL GERENTE": limpar_lixo_texto(email_ger),
            "NOME CONS ADM LOJA": limpar_lixo_texto(nome_cons),
            "E-MAIL CONS ADM LOJA NOMINAL": limpar_lixo_texto(email_cons),
        }

    def _processar_interno(self):
        resultados = []
        pasta_base = ""

        if self.arq_lojas.get():
            caminho_lojas = self.arq_lojas.get()
            pasta_base = os.path.dirname(caminho_lojas)
            self._log("Lendo planilha de Lojas...")
            df_lojas = pd.read_excel(caminho_lojas, dtype=str, header=0)
            df_lojas.columns = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_lojas.columns]
            df_lojas = df_lojas.fillna("")
            n = len(df_lojas)
            self._log("Processando Lojas...")
            for i, (_, row) in enumerate(df_lojas.iterrows()):
                dados_linha = self._extrair_linha_universal(row, default_destino="LOJA")
                if dados_linha:
                    resultados.append(dados_linha)
                if i % 100 == 0:
                    pct = int((i / max(n, 1)) * 30)
                    self._set_status(f"Processando Lojas ({i}/{n})...", pct)

        if self.arq_lojas_encerradas.get():
            caminho_encerradas = self.arq_lojas_encerradas.get()
            if not pasta_base:
                pasta_base = os.path.dirname(caminho_encerradas)
            self._log("Lendo planilha de Lojas Encerradas...")
            df_encerradas = pd.read_excel(caminho_encerradas, dtype=str, header=0)
            df_encerradas.columns = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_encerradas.columns]
            df_encerradas = df_encerradas.fillna("")
            n = len(df_encerradas)
            self._log("Processando Lojas Encerradas...")
            for i, (_, row) in enumerate(df_encerradas.iterrows()):
                dados_linha = self._extrair_linha_universal(
                    row,
                    default_destino="LOJA ENCERRADA",
                    parser_endereco=parse_endereco_loja_encerrada,
                    destino_fixo="LOJA ENCERRADA",
                )
                if dados_linha:
                    resultados.append(dados_linha)
                if i % 100 == 0:
                    pct = 30 + int((i / max(n, 1)) * 25)
                    self._set_status(f"Processando Lojas Encerradas ({i}/{n})...", pct)

        if self.arq_cds.get():
            caminho_cds = self.arq_cds.get()
            if not pasta_base: pasta_base = os.path.dirname(caminho_cds)
            self._log("Lendo planilha de CDs...")
            df_cds = pd.read_excel(caminho_cds, dtype=str, header=0)
            df_cds.columns = [re.sub(r'\s+', ' ', str(c)).strip().upper() for c in df_cds.columns]
            df_cds = df_cds.fillna("")
            n = len(df_cds)
            self._log("Processando CDs...")
            for i, (_, row) in enumerate(df_cds.iterrows()):
                dados_linha = self._extrair_linha_universal(row, default_destino="CD")
                if dados_linha:
                    resultados.append(dados_linha)
                if i % 100 == 0:
                    pct = 55 + int((i / max(n, 1)) * 25)
                    self._set_status(f"Processando CDs ({i}/{n})...", pct)

        self._log("Gerando arquivo Excel consolidado...")
        self._set_status("Montando relatório Excel...", 85)
        df_final = pd.DataFrame(resultados, columns=COLUNAS_SAIDA)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        saida = os.path.join(pasta_base, f"RELATORIO_INTEGRADO_ROTEIRIZACAO_{ts}.xlsx")
        gerar_excel_final(df_final, saida)
        self._log(f"✅ Sucesso! Relatório salvo em: {Path(saida).name}")
        self._set_status("Processamento Concluído!", 100)
        messagebox.showinfo("Sucesso", f"Relatório integrado gerado com sucesso!\n\nArquivo: {Path(saida).name}")

if __name__ == "__main__":
    app = App()
    app.mainloop()