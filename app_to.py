# Importe de pacotes
import gspread
import pandas as pd
import unicodedata
import re # type: ignore
from zoneinfo import ZoneInfo
from google.oauth2.service_account import Credentials
from gspread_dataframe import set_with_dataframe
from datetime import datetime # type: ignore
import json
import time
import base64 # type: ignore

DEPENDENCIAS = ["https://www.googleapis.com/auth/spreadsheets",
                "https://www.googleapis.com/auth/drive"]

CREDENTIAL_IS_BASE64 = False
SERVICE_ACCOUNT_EMBEDDED = r"""{
  "type": "service_account",
  "project_id": "teste-467401",
  "private_key_id": "b422775c21706e882d01dbbaa44f10714ef702bb",
  "private_key": "-----BEGIN PRIVATE KEY-----\nMIIEvQIBADANBgkqhkiG9w0BAQEFAASCBKcwggSjAgEAAoIBAQCpmO8vNU2F3K+b\nPnP8j+e3P42AoSWRsg5t978ua0Cvqs0/WQPoUIL9HGY62+hY7PUiqywlVTUv8F9l\no3jpkteo0xnbyAX1U7jUyaSujNRTTX9kqsSjOtiuKTaQ4ka6uuhgathqmYbw5wI/\n47h7sKWyNdAy49Jiz2RpOgZTl/46HaV8H/Lx3FCJPP0+mj9meXBkI+j0ZB/HLa4s\nlfUGmh8/oPbLW+czHdJrKqzwyZuOMc19ztn4SWtT9/19recK8FQQK8FC+S1w6yIi\nccUYrI+bOLFIvkSr9T/0DB33OUQq7clmTQD//AGhaPkHuAAXChDi3lhntcARx+cL\na679keZhAgMBAAECggEAEcHvmVPNcCyxPmIFpvYyXt+Ko2M8Gcs4846zN9sHBN2v\na+iYHiT/8hydH6CS7WyyJhUiJC6NyR0z/+Jj8KDtb8HavUZuSUeg3LbYRWZ9fNNq\neVHgEO9CbMnn6remjDqxxhap3k+A74xgkev4Dwtp7gTwbcOo7auladcnfm01s0Pn\nX6GJnlr6koEpFx+90SLJId+tSKB7gpMSlrMvmSSWtDzgpkYmk//k0YNZu9KIKvQ5\nRW7epX41Iw7nmVNWUbD2Tr0h6tJOjrlhia6FDDu4weXiwGgCCDB2NwoRxBIzs/1J\nA+mh1eg5puzeTBFLRH59MMfvkF9AAL5iwy6tDj5jOQKBgQDuJK/N/GVg+0fTDJ4W\nFYB1Xh1UObmk/TGQMyRZCBqaixOul1JoveyD/vGgSUcybXN1M80FB2ymBmuS9dcv\nIqNSf7MDj2nuwyFbm8TsJh08BEnjseVPmlrKEXuCq7bPjQuo+K2PYkDiGMKNLoM6\nWVwU89jQxovDoQHKF2CKQK5tNwKBgQC2UHcJbireou8i31tCR3lhhLCVKl8dVURf\n3etxTYHWTU1ODgdffMkdbHC9S8yTwGcJzuOcOIjOggAeHhN3oGZf9kQKCHYyoKiQ\nBLIeKTkcUJ9jxqWIMylBmW7GyiFkMc497jueszerin76xguvXVy9zr8U3KzrWqx2\n4Qm3iyRVJwKBgF0lmGY3jOfMIaHZU5RLwL0nnM0u7wAr0NEYT+VLGCzOrVoi8ibp\n8rMGazhIsUJ2MSzsoAqRhtvBsx3+braPE9bXAAwqckLjrA6K9RFxLwokm0omcQ0b\n0Nssz2SjCZRRFPh4nFpzEfHdwWs7gDS4cx326x1uK4jPV0XWsvogppktAoGAGEQf\ng/bQ5+9B6x9Vkz3WLx+tLT2FiW72+dec5ejOFksVtgTyAEiosCzl2JxFL4lVbZ3G\n990igHIXN+sC5lJILg+mQLudl+GAbiLh3lfYTSeB/5LKJ5W/sQaOExGGXkKu09lo\nwBfUmhWGDzTbC01e8biaAFna/jyEZhJP68kuXdMCgYEA6pcJOAML4jMthLK3ERpf\nPNxNCEtGGQcLZOpSwkNEhEqD/wYSFcma/USAkAMx/zLyKwkrpvZIrqHHBvaTQ7ng\noQftSwuvp6uMYge4lSefgvo0VQ8C7B+bq3APxgCHJbfBCqgA4GJgEHnLG7qOt2p+\ns8in55nCP4UJAEbNnlWgoJI=\n-----END PRIVATE KEY-----\n",
  "client_email": "automatizacao-fisia@teste-467401.iam.gserviceaccount.com",
  "client_id": "110735188320652355560",
  "auth_uri": "https://accounts.google.com/o/oauth2/auth",
  "token_uri": "https://oauth2.googleapis.com/token",
  "auth_provider_x509_cert_url": "https://www.googleapis.com/oauth2/v1/certs",
  "client_x509_cert_url": "https://www.googleapis.com/robot/v1/metadata/x509/automatizacao-fisia%40teste-467401.iam.gserviceaccount.com",
  "universe_domain": "googleapis.com"
}"""

def _creds_embutidas():
    
    data = SERVICE_ACCOUNT_EMBEDDED.strip()
    if CREDENTIAL_IS_BASE64:
        data = base64.b64decode(data).decode("utf-8")
    info = json.loads(data)  # dicionário com as chaves do service account
    # Usa as MESMAS DEPENDENCIAS (escopos) já definidas no seu script
    return Credentials.from_service_account_info(info, scopes=DEPENDENCIAS)

def _obter_creds():
        return _creds_embutidas()

# ===================== CONFIG: TO FY =====================

PLANILHA_TO_URL = "https://docs.google.com/spreadsheets/d/1Cs0sjTyEIdQmFfJ5xOb4ZQIxy-FpjXEM5nO-m-enfXc/edit"
ABA_TO_FY = "TO"

PLANILHA_PLA_URL = "https://docs.google.com/spreadsheets/d/18ENn689amzCSqzWn4WOHz16dkYcq-yz0GJvpdp-3e3Q/edit"
ABA_PLA = "Base"

PLANILHA_MAE_URL = "https://docs.google.com/spreadsheets/d/11IDLxPwJizwIWlyx7SiJORo9DT0X51LQ_1zIWrA_W-I/edit"
ABA_TO = "TO"

# ====================== PLANEJAMENTO TO =======================

PLAN_TO_cabecalho_ini = ["DATA","I.H.C","TO","TO(%)","EFETIVOS","TEMPORÁRIOS","ESPONTÂNEO","FORÇADO",
                         "MASCULINO","FEMININO","MOI","MOD","MOD+","1º","2º","3º","ADM"]
PLAN_TO_cabecalho_fim = ["ADECCO","DPXD","FISIA","FÊNIX","SERTEC"]
PLAN_TO_cab_canais    = ["INBOUND","DIGITAL","NIKESTORE","REVERSA","WHOLESALE","ROTA SP","OUTROS CANAIS"]
PLAN_TO_cab_cidades   = ["ATIBAIA","BRAGANÇA PAULISTA","VARGEM","EXTREMA","ITAPEVA","JOANÓPOLIS",
                         "CAMANDUCAIA","PIRACAIA","PINHALZINHO","OUTRAS CIDADES"]

# ====================== DADOS REQUISITADOS =======================

ALIASES_CIDADE = {"ATIBAIA-SP": "ATIBAIA",
                  "ATIBAIA -SP": "ATIBAIA",
                  "ATIBAIA - SP": "ATIBAIA",
                  "BRAGANCA PAULISTA -SP": "BRAGANCA PAULISTA",
                  "BRAGANCA PAULISTA - SP": "BRAGANCA PAULISTA",
                  "BRAGANÇA PAULISTA": "BRAGANCA PAULISTA",
                  "BRAGANCA": "BRAGANCA PAULISTA",
                  "BRAGANCA-SP": "BRAGANCA PAULISTA",
                  "BRAGANCA -SP": "BRAGANCA PAULISTA",
                  "BRAGANCA - SP": "BRAGANCA PAULISTA",
                  "CAMADUCAIA": "CAMANDUCAIA",
                  "CAMANDUCAIA-MG": "CAMANDUCAIA",
                  "CAMANDUCAIA -MG": "CAMANDUCAIA",
                  "CAMANDUCAIA - MG": "CAMANDUCAIA",
                  "EXTREMA-MG": "EXTREMA",
                  "EXTREMA -MG": "EXTREMA",
                  "EXTREMA - MG": "EXTREMA",
                  "GUARAIUVA": "VARGEM",
                  "GUARULHOS-SP": "GUARULHOS",
                  "GUARULHOS -SP": "GUARULHOS",
                  "GUARULHOS - SP": "GUARULHOS",
                  "ITAPEVA-MG": "ITAPEVA",
                  "ITAPEVA -MG": "ITAPEVA",
                  "ITAPEVA - MG": "ITAPEVA",
                  "JOANOPOLIS-SP": "JOANOPOLIS",
                  "JOANOPOLIS -SP": "JOANOPOLIS",
                  "JOANOPOLIS - SP": "JOANOPOLIS",
                  "PINHALZINHO-SP": "PINHALZINHO",
                  "PINHALZINHO -SP": "PINHALZINHO",
                  "PINHALZINHO - SP": "PINHALZINHO",
                  "VARGEM-SP": "VARGEM",
                  "VARGEM -SP": "VARGEM",
                  "VARGEM - SP": "VARGEM",
                  "PIRACAIA-SP": "PIRACAIA",
                  "PIRACAIA -SP": "PIRACAIA",
                  "PIRACAIA - SP": "PIRACAIA",}
AGENCIA_KEYS = ["ADECCO","DPXD","FISIA","FÊNIX","SERTEC"]
MOI = {"ANALISTA", "ANALISTA SENIOR", "ASSISTENTE LOGISTICO", "SUPERVISOR"}
MOD = {"ASSIST. DEPOSITO", "ASSISTENTE DEPOSITO", "ASSISTENTE DE DEPÓSITO"}
MOD_M = {"CONFERENTE", "TECNICO DE PERSONALIZACAO", "OPERADOR DE EMPILHADEIRA",
         "ASSIST. OPERACAO", "ASSIST. DEVOLUCAO","ASSISTENTE DE OPERAÇÃO",
         "ASSISTENTE DEVOLUÇÃO"}
UF_LIST = ["AC","AL","AP","AM","BA","CE","DF","ES","GO","MA","MT",
           "MS","MG","PA","PB","PR","PE","PI","RJ","RN","RS","RO",
           "RR","SC","SP","SE","TO"]

# =========================== FUNÇÕES AUXILIARES =====================================

def remove_acento(s: str) -> str:
    if not isinstance(s, str):
        s = '' if s is None else str(s)
    return ''.join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != 'Mn')

def normaliza(s: str) -> str:
    return remove_acento((s or "").strip().upper())

_CIDADES_CANON = {normaliza(c): c for c in PLAN_TO_cab_cidades if c != "OUTRAS"}

def col_esperada(df: pd.DataFrame, alvo: str) -> str:
    alvo_n = normaliza(alvo)
    for c in df.columns:
        if normaliza(c) == alvo_n:
            return c
    return alvo

def normaliza_series(s: pd.Series) -> pd.Series:
    return s.astype(str).map(lambda x: normaliza(x or ""))

def normaliza_cidade(c: str) -> str:
    s = normaliza(c).replace("-", " ").replace("/", " ").replace(",", " ")
    s = re.sub(rf"\b({'|'.join(UF_LIST)})\b", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    if s in {"", "-", "NA", "N/A"}:
        return "OUTRAS"
    # aliases diretos
    if s in ALIASES_CIDADE:
        return ALIASES_CIDADE[s]
    # alias específicos
    if s == "BRAGANCA":
        return "BRAGANÇA PAULISTA"
    return s

def cidade_canonica(c: str) -> str:
    n = normaliza_cidade(c)
    
    if n in PLAN_TO_cab_cidades:
        return n
    # tenta bater com canônico
    hit = _CIDADES_CANON.get(normaliza(n))
    return hit if hit else "OUTRAS"

def normaliza_cidade(c: str) -> str:
    s = normaliza(c).replace("-", " ").replace("/", " ").replace(",", " ")
    # remove UF solta no fim (ex.: "ATIBAIA SP")
    s = re.sub(rf"\b({'|'.join(UF_LIST)})\b", "", s)
    # collapse espaços
    s = re.sub(r"\s+", " ", s).strip()
    if s in {"", "-", "NA", "N/A"}:
        return "OUTRAS"
    # alias específicos
    if s == "BRAGANCA":
        return "BRAGANÇA PAULISTA"
    return s

def buscar_ihc_base_mae(gc, data_str: str) -> int | None:
    try:
        ws = gc.open_by_url(PLANILHA_MAE_URL).worksheet(ABA_TO)
        linhas = ws.get_all_values()
        if not linhas:
            return None

        cab, dados = linhas[0], linhas[1:]
        df = pd.DataFrame(dados, columns=cab)

        c_ano    = col_esperada(df, "Ano")
        c_data   = col_esperada(df, "Data")
        c_quadro = col_esperada(df, "Quadro")

        # data_str: dd/mm/aaaa passa a ser "dd/mm"
        dd, mm, yyyy = data_str.split("/")
        mask = df[c_data].astype(str).str.startswith(f"{dd}/{mm}")

        # Se houver coluna Ano (parece vir como '25' p/ 2025)
        if c_ano in df.columns:
            ano2 = yyyy[-2:]
            mask = mask & (df[c_ano].astype(str).str.zfill(2).str.endswith(ano2))

        match = df.loc[mask]
        if match.empty:
            return None

        val = str(match.iloc[0][c_quadro]).strip()
        val = val.replace(".", "").replace(",", "")  # caso venha com separadores
        return int(val)
    
    except Exception as e:
        # print(f"[BaseMãe] Falha ao buscar IHC: {e}")
        return None

def classificar_grupo(cargo: str) -> str:
    c = normaliza(cargo).replace('.', '').replace('-', ' ')
    for k in MOI:
        if normaliza(k) in c:
            return "MOI"
    for k in MOD:
        if normaliza(k) in c:
            return "MOD"
    for k in MOD_M:
        if normaliza(k) in c:
            return "MOD+"
    if ("ASSIST" in c) and ("DEPOS" in c):
        return "MOD"
    return "MOD+"

def turno_normalizado(t: str) -> str:
    t = normaliza(t).replace("°","º")
    if "1" in t: return "1º"
    if "2" in t: return "2º"
    if "3" in t: return "3º"
    return t or ""

def canal_normalizado(c: str) -> str:
    c = normaliza(c)
    if "NIKE" in c: return "NIKESTORE"
    if "DIGITAL" in c: return "DIGITAL"
    if "INBOUND" in c: return "INBOUND"
    if "REVERSA" in c: return "REVERSA"
    if "WHOLE" in c: return "WHOLESALE"
    if "ROTA" in c and "SP" in c: return "ROTA SP"
    if c == "VER": return "VERIFICAR"
    return c

def canal_de_processo(p: str) -> str:

    s = normaliza(p)
    # casos diretos
    if "INBOUND" in s:
        return "INBOUND"
    # digital (pega tanto "OUTBOUND - DIGITAL" quanto "ARMAZENAGEM - DIGITAL")
    if "DIGITAL" in s:
        return "DIGITAL"
    # nike (pega "OUTBOUND - NIKE STORE" e "ARMAZENAGEM - NIKE STORE")
    if "NIKE" in s:
        return "NIKESTORE"
    # reversa
    if "REVERS" in s:
        return "REVERSA"
    # wholesale
    if "WHOLE" in s:
        return "WHOLESALE"
    # rota sp
    if "ROTA" in s and "SP" in s:
        return "ROTA SP"
    # auditoria/inventário ⇒ VERIFICAR
    if "AUDITOR" in s or "INVENT" in s:
        return "VERIFICAR"
    # fallback: se vier "VER" puro
    if s == "VER":
        return "VERIFICAR"
    # não reconhecidos: jogamos em VERIFICAR para não perder contagem
    return "VERIFICAR"

def ver_cabecalho(planilha, title, cabecalho=None, cols=120):
    try:
        ws = planilha.worksheet(title)
    except Exception:
        ws = planilha.add_worksheet(title=title, rows=5000, cols=cols)
        if cabecalho:
            ws.update([cabecalho])
        return ws
    if cabecalho:
        first = ws.get_values("1:1")
        if not first and cabecalho:
            ws.update([cabecalho])
    return ws

# Identifica a coluna de acordo com o Google Sheets [Ex.: A, J, AA, AZ]
def nome_coluna(n: int) -> str:
    letra = ""
    while n:
        n, r = divmod(n-1, 26)
        letra = chr(65 + r) + letra
    return letra

def agencia_normalizada(a: str) -> str:
    a_n = normaliza(a)
    if "ADECCO" in a_n:  return "ADECCO"
    if "DPXD" in a_n:    return "DPXD"
    if "FISIA" in a_n:   return "FISIA"
    if "FENIX" in a_n:   return "FÊNIX"
    if "SERTEC" in a_n:  return "SERTEC"
    return a

def genero_normalizado(g: str) -> str:
    g = normaliza(g)
    if g.startswith("MASC"): return "MASCULINO"
    if g.startswith("FEM"):  return "FEMININO"
    return ""

def tofy_para_planejamento(gc, ws_tofy, data: str, ihc_override: int | None = None):
    print(f"[TO] Coletando dados da data {data}...")
    linhas = ws_tofy.get_all_values()
    if not linhas or len(linhas) < 2:
        print("Planilha TO FY está vazia!")
        return

    cab, dados = linhas[0], linhas[1:]
    df_all = pd.DataFrame(dados, columns=cab)

    # garante colunas-chave
    for col in ["DATA","AGÊNCIA","CLASSIFICAÇÃO","INICIATIVA","CARGO","ÁREA",
                "GÊNERO","TURNO","MO","CIDADE","PROCESSO"]:
        if col not in df_all.columns:
            df_all[col] = ""
        df_all[col] = df_all[col].astype(str)

    # filtro do dia (usa SEMPRE df_day daqui pra baixo)
    df_day = df_all[df_all["DATA"].str.strip() == data].copy()
    if df_day.empty:
        print(f"[TO] A data {data} não consta no TO FY.")
        return

    # IHC
    IHC_local = int(df_day.shape[0])
    IHC = int(ihc_override) if ihc_override is not None else IHC_local

    # vínculos
    efetivos    = int((df_day["CLASSIFICAÇÃO"].str.upper().str.contains("EFETIV")).sum())
    temporarios = int((df_day["CLASSIFICAÇÃO"].str.upper().str.contains("TEMPOR")).sum())

    # iniciativa
    espontaneo  = int((normaliza_series(df_day["INICIATIVA"]).str.contains("ESPONTANEO")).sum())
    forcado     = int((normaliza_series(df_day["INICIATIVA"]).str.contains("FORCADO")).sum())

    # gênero
    masc = int((df_day["GÊNERO"].apply(genero_normalizado) == "MASCULINO").sum())
    fem  = int((df_day["GÊNERO"].apply(genero_normalizado) == "FEMININO").sum())

    # grupo MOI/MOD/MOD+
    def grupo_from_row(row):
        mo_raw = normaliza((row.get("MO") or "").strip())
        if mo_raw in {"MOI","MOD","MOD+"}:
            return mo_raw
        return classificar_grupo(row.get("CARGO") or "")
    grupos = df_day.apply(grupo_from_row, axis=1)
    moi  = int((grupos == "MOI").sum())
    mod  = int((grupos == "MOD").sum())
    modp = int((grupos == "MOD+").sum())

    # turno
    turnos = df_day["TURNO"].apply(turno_normalizado)
    t1 = int((turnos == "1º").sum())
    t2 = int((turnos == "2º").sum())
    t3 = int((turnos == "3º").sum())
    t4 = int((turnos == "ADM").sum())

    # canais (ÁREA) — do dia
    # canais (PROCESSO/PROCESSOS) — do dia
    canal_cont = {k: 0 for k in PLAN_TO_cab_canais}

    # escolhe qual coluna usar (algumas abas vêm como PROCESSOS)
    proc_col = "PROCESSO"
    if proc_col not in df_day.columns or df_day[proc_col].eq("").all():
        if "PROCESSOS" in df_day.columns:
            proc_col = "PROCESSOS"

    for k, v in df_day[proc_col].value_counts().items():
        canal = canal_de_processo(k)
        if canal in canal_cont:
            canal_cont[canal] += int(v)


    # cidades — do dia (com mapeamento GUARAIUVA → VARGEM)
    cid_cont = {k: 0 for k in PLAN_TO_cab_cidades}
    # forma robusta: aplica canônica e conta
    cidades_day = df_day["CIDADE"].apply(cidade_canonica)
    for k, v in cidades_day.value_counts().items():
        if k not in cid_cont:
            k = "OUTRAS"
        cid_cont[k] += int(v)

    # agências — do dia
    ag_cont = {k: 0 for k in AGENCIA_KEYS}
    for k, v in df_day["AGÊNCIA"].value_counts().items():
        tag = agencia_normalizada(k)
        if tag in ag_cont:
            ag_cont[tag] += int(v)

    # TO total e TO(%)
    TO_total = int(df_day.shape[0])
    TO_percent = ""
    try:
        if float(IHC) > 0:
            TO_percent = round(TO_total / float(IHC) * 100, 2)
            TO_percent_srt= f"{TO_percent}%"
    except Exception:
        pass

    cab_plan_sis = (
        PLAN_TO_cabecalho_ini
        + PLAN_TO_cab_canais
        + PLAN_TO_cab_cidades 
        + PLAN_TO_cabecalho_fim
    )

    planilha_plan_on = gc.open_by_url(PLANILHA_PLA_URL)
    area_plan_on = ver_cabecalho(
        planilha_plan_on,
        ABA_PLA,
        cab_plan_sis,
        cols=max(120, len(cab_plan_sis))
    )

    last_col_label = nome_coluna(len(cab_plan_sis)) if cab_plan_sis else "A"
    if len(cab_plan_sis) >= 2:
        area_plan_on.format(f"B2:{last_col_label}", {"numberFormat": {"type": "NUMBER", "pattern": "0"}})
    
    to_idx = cab_plan_sis.index("TO(%)") + 1
    to_col = nome_coluna(to_idx)
    area_plan_on.format(f"{to_col}2:{to_col}", {"numberFormat": {"type": "NUMBER", "pattern": "0.00"}})

    linha = [
        data, IHC,TO_total, TO_percent_srt, efetivos, temporarios, espontaneo, forcado,
        masc, fem, moi, mod, modp, t1, t2, t3, t4
    ]
    
    for c in PLAN_TO_cab_canais:
        linha.append(int(canal_cont.get(c, 0)))

    for c in PLAN_TO_cab_cidades:
        linha.append(int(cid_cont.get(c, 0)))

    for a in AGENCIA_KEYS:
        linha.append(int(ag_cont.get(a, 0)))

    # upsert por DATA na coluna A
    colA = area_plan_on.get_values("A2:A")
    row_to_update = None
    for idx, cel in enumerate(colA, start=2):
        val = (cel[0].strip() if cel else "")
        if val == data:
            row_to_update = idx
            break

    if row_to_update:
        start = f"A{row_to_update}"
        end   = f"{nome_coluna(len(cab_plan_sis))}{row_to_update}"
        area_plan_on.update([linha], range_name=f"{start}:{end}")
        print(f"[TO] Linha A{row_to_update} atualizada com sucesso.")
    else:
        area_plan_on.append_row(linha, value_input_option="USER_ENTERED")
        print("[TO] Linha adicionada com sucesso.")

def pegar_data_gui():
    try:
        import tkinter as tk
        from tkinter import ttk, messagebox
    except Exception:
        # Se Tkinter não estiver disponível (ou ambiente headless), cai para a data de hoje
        tz = ZoneInfo("America/Sao_Paulo")
        return datetime.now(tz).strftime("%d/%m/%Y")

    tz = ZoneInfo("America/Sao_Paulo")
    hoje = datetime.now(tz)
    default_str = hoje.strftime("%d/%m/%Y")
    resultado = {"data": None}

    def confirmar():
        valor = entrada.get().strip()
        try:
            # valida formato dd/mm/aaaa
            datetime.strptime(valor, "%d/%m/%Y")
            resultado["data"] = valor
            janela.destroy()
        except ValueError:
            messagebox.showerror("Data inválida", "Use o formato dd/mm/aaaa (ex.: 16/09/2025).")

    def usar_hoje():
        resultado["data"] = default_str
        janela.destroy()

    def cancelar():
        # Se cancelar, usa hoje por padrão
        resultado["data"] = default_str
        janela.destroy()

    janela = tk.Tk()
    janela.title("Selecionar data")
    janela.resizable(False, False)

    frm = ttk.Frame(janela, padding=12)
    frm.grid()

    ttk.Label(frm, text="Data (dd/mm/aaaa):").grid(row=0, column=0, sticky="w")
    entrada = ttk.Entry(frm, width=14)
    entrada.grid(row=1, column=0, sticky="w")
    entrada.insert(0, default_str)
    entrada.focus_set()

    botoes = ttk.Frame(frm)
    botoes.grid(row=2, column=0, pady=(8,0), sticky="w")
    ttk.Button(botoes, text="Usar hoje", command=usar_hoje).grid(row=0, column=0, padx=(0,6))
    ttk.Button(botoes, text="Confirmar", command=confirmar).grid(row=0, column=1, padx=(0,6))
    ttk.Button(botoes, text="Cancelar", command=cancelar).grid(row=0, column=2)

    # Enter confirma; Esc cancela
    janela.bind("<Return>", lambda e: confirmar())
    janela.bind("<Escape>", lambda e: cancelar())

    # Centralizar simples
    janela.update_idletasks()
    w, h = janela.winfo_width(), janela.winfo_height()
    x = (janela.winfo_screenwidth() // 2) - w // 2
    y = (janela.winfo_screenheight() // 2) - h // 2
    janela.geometry(f"+{x}+{y}")

    janela.mainloop()
    return resultado["data"] or default_str
datas = ["13/08/2025", "14/08/2025",
    "15/08/2025", "16/08/2025", "18/08/2025", "19/08/2025", "20/08/2025",
    "21/08/2025", "22/08/2025", "25/08/2025", "26/08/2025", "27/08/2025",
    "28/08/2025", "29/08/2025", "01/09/2025", "02/09/2025", "03/09/2025",
    "04/09/2025", "05/09/2025", "08/09/2025", "09/09/2025", "10/09/2025",
    "11/09/2025", "12/09/2025", "15/09/2025", "16/09/2025", "08/09/2025"
]

'''
"01/01/2025", "02/01/2025", "03/01/2025", "06/01/2025", "07/01/2025",
    "08/01/2025", "09/01/2025", "10/01/2025", "13/01/2025", "14/01/2025",
    "15/01/2025", "16/01/2025", "17/01/2025", "18/01/2025", "19/01/2025",
    "20/01/2025", "21/01/2025", "22/01/2025", "23/01/2025", "24/01/2025",
    "26/01/2025", "27/01/2025", "28/01/2025", "29/01/2025", "31/01/2025",
    "01/02/2025", "02/02/2025", "03/02/2025", "04/02/2025", "05/02/2025",
    "06/02/2025", "07/02/2025", "10/02/2025", "11/02/2025", "12/02/2025",
    "13/02/2025", "14/02/2025", "17/02/2025", "18/02/2025", "19/02/2025",
    "20/02/2025", "21/02/2025", "22/02/2025", "24/02/2025", "25/02/2025",
    "26/02/2025", "27/02/2025", "01/03/2025", "03/03/2025", "05/03/2025",
    "06/03/2025", "07/03/2025", "08/03/2025", "10/03/2025", "11/03/2025",
    "12/03/2025", "13/03/2025", "14/03/2025", "17/03/2025", "18/03/2025",
    "20/03/2025", "21/03/2025", "24/03/2025", "25/03/2025", "26/03/2025",
    "27/03/2025", "28/03/2025", "31/03/2025", "01/04/2025", "02/04/2025",
    "04/04/2025", "05/04/2025", "07/04/2025", "08/04/2025", "09/04/2025",
    "10/04/2025", "11/04/2025", "14/04/2025", "15/04/2025", "16/04/2025",
    "17/04/2025", "22/04/2025", "23/04/2025", "24/04/2025", "25/04/2025",
    "28/04/2025", "29/04/2025", "02/05/2025", "05/05/2025", "06/05/2025",
    "07/05/2025", "08/05/2025", "09/05/2025", "12/05/2025", "13/05/2025",
    "14/05/2025", "15/05/2025", "16/05/2025", "19/05/2025", "20/05/2025",
    "21/05/2025", "23/05/2025", "26/05/2025", "27/05/2025", "28/05/2025",
    "29/05/2025", "02/06/2025", "03/06/2025", "04/06/2025", "05/06/2025",
    "06/06/2025", "09/06/2025", "10/06/2025", "11/06/2025", "13/06/2025",
    "16/06/2025", "17/06/2025", "20/06/2025", "23/06/2025", "24/06/2025",
    "25/06/2025", "26/06/2025", "30/06/2025", "01/07/2025", "02/07/2025",
    "03/07/2025", "04/07/2025", "06/07/2025", "07/07/2025", "08/07/2025",
    "09/07/2025", "10/07/2025", "11/07/2025", "14/07/2025", "15/07/2025",
    "16/07/2025", "17/07/2025", "18/07/2025", "21/07/2025", "22/07/2025",
    "23/07/2025", "24/07/2025", "25/07/2025", "28/07/2025", "29/07/2025",
    "30/07/2025", "01/08/2025", "04/08/2025", "06/08/2025", "07/08/2025",
    "08/08/2025", "11/08/2025", "12/08/2025", "13/08/2025", "14/08/2025",
    "15/08/2025", "16/08/2025", "18/08/2025", "19/08/2025", "20/08/2025",
    "21/08/2025", "22/08/2025", "25/08/2025", "26/08/2025", "27/08/2025",
    "28/08/2025", "29/08/2025", "01/09/2025", "02/09/2025", "03/09/2025",
    "04/09/2025", "05/09/2025", "08/09/2025", "09/09/2025", "10/09/2025",
    "11/09/2025", "12/09/2025", "15/09/2025", "16/09/2025", "08/09/2025"
'''
'''# ============================ MAIN (TO PRIMEIRO) ============================
if __name__ == "__main__":
    creds = _obter_creds()
    gc = gspread.authorize(creds)

    # GUI de data
    DATA_ALVO = pegar_data_gui()
    tz = ZoneInfo("America/Sao_Paulo")
    hoje = datetime.now(tz) if not DATA_ALVO else datetime.strptime(DATA_ALVO, "%d/%m/%Y").replace(tzinfo=tz)
    dd = f"{hoje.day:02d}"; mm = f"{hoje.month:02d}"; yyyy = str(hoje.year)
    data_str = f"{dd}/{mm}/{yyyy}"

    print(f"[TO] Envio de dados (TO FY → Planejamento TO) para {data_str} iniciado.")

    # Abre TO FY
    to_sh = gc.open_by_url(PLANILHA_TO_URL)
    to_ws = ver_cabecalho(to_sh, ABA_TO_FY)  # não escreve header no TO FY, só garante existência da aba

    # Busca IHC na Base Mãe (ABA_TO = "TO", coluna 'Quadro'), exatamente como no seu fluxo
    ihc_ext = buscar_ihc_base_mae(gc, data_str)
    if ihc_ext is not None:
        print(f"[TO] IHC (Base Mãe) encontrado: {ihc_ext}")
    else:
        print(f"[TO] IHC não encontrado na Base Mãe para {data_str}; usarei IHC local.")

    # Executa TO → Planejamento TO
    tofy_para_planejamento(gc, to_ws, data_str, ihc_override=ihc_ext)

    print(f"[TO] Finalizado para {data_str}.")'''

def _unique_preservando_ordem(seq):
    seen = set()
    saida = []
    for x in seq:
        if x not in seen:
            seen.add(x)
            saida.append(x)
    return saida

def processar_dia(gc, data_str: str):
    """
    Execute aqui o MESMO bloco que você usa hoje para um único dia.
    Mantive o padrão de você usar data_str em 'dd/mm/yyyy'.

    Dica: se seu main usava DATA_ALVO para escolher a data, 
    aqui a gente simula isso localmente antes de calcular 'hoje'.
    """
    tz = ZoneInfo("America/Sao_Paulo")
    # se seu fluxo usa 'hoje' baseado em DATA_ALVO:
    hoje = datetime.strptime(data_str, "%d/%m/%Y").replace(tzinfo=tz)

    print(f"[+] Iniciando processamento TO para {data_str}...")
    # Abre TO FY
    to_sh = gc.open_by_url(PLANILHA_TO_URL)
    to_ws = ver_cabecalho(to_sh, ABA_TO_FY)  # não escreve header no TO FY, só garante existência da aba

    # Busca IHC na Base Mãe (ABA_TO = "TO", coluna 'Quadro'), exatamente como no seu fluxo
    ihc_ext = buscar_ihc_base_mae(gc, data_str)
    if ihc_ext is not None:
        print(f"[TO] IHC (Base Mãe) encontrado: {ihc_ext}")
    else:
        print(f"[TO] IHC não encontrado na Base Mãe para {data_str}; usarei IHC local.")

    # Executa TO → Planejamento TO
    tofy_para_planejamento(gc, to_ws, data_str, ihc_override=ihc_ext)

    print(f"[✓] {data_str} concluído.")

if __name__ == "__main__":
    # 2) Credenciais e autorização (igual você já faz)
    creds = _obter_creds()
    gc = gspread.authorize(creds)

    # 3) Itera sobre as datas (sem repetir) e executa o fluxo
    for data_str in _unique_preservando_ordem(datas):
        try:
            processar_dia(gc, data_str)
            # pequeno intervalo ajuda a evitar limites de cota do Google
            time.sleep(7)
        except Exception as e:
            print(f"[ERRO] Falha ao processar {data_str}: {e}")
            # segue para a próxima data
            continue

    print("[FIM] Lote de datas finalizado.")