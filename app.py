import os
import base64
import hmac
import hashlib
import re
import io
import zipfile
from pathlib import Path
import unicodedata
from dataclasses import dataclass
from datetime import datetime, date
from typing import Optional, Tuple
import textwrap

import streamlit as st
import numpy as np
import openpyxl
import pandas as pd
import matplotlib.pyplot as plt


# ================================================================
# CONFIGURAÇÃO DE CAMINHOS E PERSISTÊNCIA (LOCAL / RAILWAY)
# ================================================================
DATA_DIR = os.getenv("DATA_DIR") or ""
if not DATA_DIR:
  try:
    DATA_DIR = str(st.secrets.get("DATA_DIR", "") or "")
  except Exception:
    DATA_DIR = ""
DATA_DIR = DATA_DIR.strip() or "."

# Planilhas de ENTRADA (abastecimentos_MMYYYY.xlsx, viagens MM_YYYY.xlsx, extratos de velocidade,
# uah_abastecimentos_3.xlsx) ficam na pasta do aplicativo (repositório). Já os dados GRAVADOS pelo app
# (CSV, JSON) ficam em DATA_DIR. Se quiser, defina ENTRADAS_DIR para apontar outra pasta de planilhas.
ENTRADAS_DIR = (os.getenv("ENTRADAS_DIR") or "").strip()
if not ENTRADAS_DIR:
  try:
    ENTRADAS_DIR = str(st.secrets.get("ENTRADAS_DIR", "") or "").strip()
  except Exception:
    ENTRADAS_DIR = ""
ENTRADAS_DIR = ENTRADAS_DIR or "."

def _pastas_entrada():
  pastas = [ENTRADAS_DIR]
  if DATA_DIR not in pastas:
    pastas.append(DATA_DIR)  # compatibilidade: planilhas colocadas junto dos dados também são encontradas
  return pastas

def _listar_nomes_entrada():
  vistos, saida = set(), []
  for pasta in _pastas_entrada():
    try:
      nomes = os.listdir(pasta)
    except OSError:
      continue
    for nome in nomes:
      if nome not in vistos:
        vistos.add(nome)
        saida.append((pasta, nome))
  return saida

def _caminho_entrada(nome):
  for pasta in _pastas_entrada():
    caminho = os.path.join(pasta, nome)
    if os.path.isfile(caminho):
      return caminho
  return os.path.join(ENTRADAS_DIR, nome)

# Arquivos mensais de viagens: exemplo "viagens 08_2026.xlsx".
# O aplicativo procura automaticamente todos os arquivos nesse padrão no mesmo diretório
# dos demais arquivos hospedeiros.
def _listar_arquivos_viagens():
  encontrados = []
  for diretorio, nome in _listar_nomes_entrada():
    if re.fullmatch(r"viagens\s+\d{2}_\d{4}\.(xlsx|xlsm|xls)", nome, flags=re.IGNORECASE):
      encontrados.append(os.path.join(diretorio, nome))
  return sorted(encontrados, key=lambda x: os.path.basename(x).lower())

def _token_arquivos_viagens():
  token = []
  for caminho in _listar_arquivos_viagens():
    try:
      token.append((caminho, os.path.getmtime(caminho), os.path.getsize(caminho)))
    except OSError:
      token.append((caminho, 0.0, 0))
  return tuple(token)


def _listar_arquivos_velocidade():
  encontrados = []
  padrao = r"Extrato\s+de\s+Velocidade\s+excedida\s+\d{2}-\d{2}\s+a\s+\d{2}-\d{2}(?:\s+\d{4})?\.(xlsx|xlsm|xls)$"
  for diretorio, nome in _listar_nomes_entrada():
    if re.fullmatch(padrao, nome, flags=re.IGNORECASE):
      encontrados.append(os.path.join(diretorio, nome))
  return sorted(encontrados, key=lambda x: os.path.basename(x).lower())

def _token_arquivos_velocidade():
  token = []
  for caminho in _listar_arquivos_velocidade():
    try:
      token.append((caminho, os.path.getmtime(caminho), os.path.getsize(caminho)))
    except OSError:
      token.append((caminho, 0.0, 0))
  return tuple(token)

def _extrair_periodo_nome_velocidade(nome_arquivo):
  nome = os.path.basename(nome_arquivo)
  m = re.search(r"(\d{2})-(\d{2})\s+a\s+(\d{2})-(\d{2})", nome)
  if not m:
    return None
  return int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))

def _sem_acento(txt):
  import unicodedata
  return "".join(c for c in unicodedata.normalize("NFKD", str(txt)) if not unicodedata.combining(c))


def _listar_arquivos_interacoes():
  encontrados = []
  padrao = r"interacoes\s+manuais\s+\d{2}-\d{2}\s+a\s+\d{2}-\d{2}(?:\s+\d{4})?\.(xlsx|xlsm|xls)$"
  for diretorio, nome in _listar_nomes_entrada():
    if re.fullmatch(padrao, _sem_acento(nome), flags=re.IGNORECASE):
      encontrados.append(os.path.join(diretorio, nome))
  return sorted(encontrados, key=lambda x: os.path.basename(x).lower())


def _token_arquivos_interacoes():
  token = []
  for caminho in _listar_arquivos_interacoes():
    try:
      token.append((caminho, os.path.getmtime(caminho), os.path.getsize(caminho)))
    except OSError:
      token.append((caminho, 0.0, 0))
  return tuple(token)


def _carregar_interacoes_manuais_raw(dt_ini, dt_fim):
  """Lê o arquivo 'Interações manuais DD-MM a DD-MM' da competência (mesma estrutura do extrato de velocidade).
  Alimenta o Controle de Jornada: eventos por motorista, desconto por evento conforme a categoria, sem limite."""
  diag = {"arquivo": "", "aviso": ""}
  try:
    _PERSIST.diag_interacoes = diag
  except Exception:
    pass
  try:
    di = pd.Timestamp(dt_ini).date(); df = pd.Timestamp(dt_fim).date()
  except Exception:
    return pd.DataFrame()
  alvo = (di.day, di.month, df.day, df.month)
  todos = _listar_arquivos_interacoes()
  arquivos = [c for c in todos if _extrair_periodo_nome_velocidade(c) == alvo]
  if not arquivos:
    if todos:
      diag["aviso"] = ("Há arquivo(s) de interações manuais (" + ", ".join(os.path.basename(c) for c in todos)
                       + f"), mas nenhum é da competência {di.strftime('%d/%m')} a {df.strftime('%d/%m')}. "
                       "O nome precisa ter os dias e meses da competência, por exemplo: Interações manuais 26-10 a 25-11.xlsm")
    return pd.DataFrame()
  caminho = arquivos[-1]
  diag["arquivo"] = os.path.basename(caminho)
  try:
    xl = pd.ExcelFile(caminho, engine="openpyxl")
  except Exception as exc:
    diag["aviso"] = f"Não foi possível abrir {os.path.basename(caminho)}: {exc}"
    return pd.DataFrame()
  abas = sorted(xl.sheet_names, key=lambda n: 0 if _sem_acento(n).strip().upper() == "GERAL" else 1)
  cabecalhos_lidos = []
  for aba in abas:
    try:
      bruto = xl.parse(aba, header=None, dtype=object)
    except Exception:
      continue
    for i in range(min(len(bruto), 25)):
      vals = [_sem_acento(DataUtils.normalizar_texto(v)).strip() for v in bruto.iloc[i].tolist()]
      if not any(v in ("MOTORISTA", "MOTORISTAS") for v in vals):
        continue
      cabecalhos_lidos = [v for v in vals if v]
      idx_mot = next(k for k, v in enumerate(vals) if v in ("MOTORISTA", "MOTORISTAS"))
      idx_fil = vals.index("FILIAL") if "FILIAL" in vals else None
      idx_evt = None
      for chave in ("INTERA", "MANUA", "PICOS", "EVENTO", "QUANTIDADE", "QTD", "TOTAL"):
        idx_evt = next((k for k, v in enumerate(vals) if chave in v and k != idx_mot), None)
        if idx_evt is not None:
          break
      dados = bruto.iloc[i + 1:].copy()
      if idx_evt is None:
        for k in range(len(vals)):
          if k in (idx_mot, idx_fil):
            continue
          if pd.to_numeric(dados.iloc[:, k], errors="coerce").fillna(0).sum() > 0:
            idx_evt = k
            break
      if idx_evt is None:
        continue
      out = pd.DataFrame({
          "MOTORISTA": dados.iloc[:, idx_mot].apply(DataUtils.normalizar_texto),
          "EVENTOS": pd.to_numeric(dados.iloc[:, idx_evt], errors="coerce").fillna(0),
      })
      out["EVENTOS"] = out["EVENTOS"].astype(int)
      out = out[(out["MOTORISTA"] != "") & (~out["MOTORISTA"].str.startswith("TOTAL")) & (out["EVENTOS"] > 0)].copy()
      if out.empty:
        diag["aviso"] = f"{os.path.basename(caminho)}: nenhum motorista com eventos foi encontrado."
        return pd.DataFrame()
      out["CATEGORIA"] = ""
      out["DATA_EVENTO"] = pd.Timestamp(df).strftime("%d/%m/%Y")
      out["OBSERVACAO"] = "Importado automaticamente do arquivo de interações manuais"
      out["FONTE_EVENTO"] = "EXTRATO_INTERACOES_MANUAIS"
      out["ARQUIVO_FONTE"] = os.path.basename(caminho)
      return out[["MOTORISTA", "CATEGORIA", "DATA_EVENTO", "EVENTOS", "OBSERVACAO", "FONTE_EVENTO", "ARQUIVO_FONTE"]].reset_index(drop=True)
  diag["aviso"] = (f"Arquivo {os.path.basename(caminho)} encontrado, mas não identifiquei as colunas. "
                   f"Cabeçalhos lidos: {', '.join(cabecalhos_lidos[:12]) or '(nenhum)'}. Precisa ter uma coluna Motoristas e uma de eventos.")
  return pd.DataFrame()


def _carregar_excesso_velocidade_automatico_raw(dt_ini, dt_fim):
  """Lê o extrato mensal correspondente à competência selecionada.

  A planilha possui a aba 'Geral' com Motorista, Filial e Picos de Velocidade.
  A competência é identificada pelos dias/meses no nome do arquivo, então o ano
  pode variar sem exigir alteração do código.
  """
  try:
    di = pd.Timestamp(dt_ini).date()
    df = pd.Timestamp(dt_fim).date()
  except Exception:
    return pd.DataFrame()

  alvo = (di.day, di.month, df.day, df.month)
  arquivos = []
  for caminho in _listar_arquivos_velocidade():
    periodo = _extrair_periodo_nome_velocidade(caminho)
    if periodo == alvo:
      arquivos.append(caminho)

  if not arquivos:
    return pd.DataFrame()

  caminho = arquivos[-1]
  try:
    bruto = pd.read_excel(caminho, sheet_name="Geral", engine="openpyxl", header=None, dtype=object)
  except Exception as exc:
    print(f"Erro ao ler extrato de velocidade {os.path.basename(caminho)}: {exc}")
    return pd.DataFrame()

  if bruto.empty:
    return pd.DataFrame()

  # Localiza a linha de cabeçalho que contém Motoristas/Filial/Picos de Velocidade.
  cab_idx = None
  cab = None
  for i in range(min(len(bruto), 20)):
    vals = [DataUtils.normalizar_texto(v) for v in bruto.iloc[i].tolist()]
    if "MOTORISTAS" in vals and "FILIAL" in vals and "PICOS DE VELOCIDADE" in vals:
      cab_idx = i
      cab = vals
      break
  if cab_idx is None:
    return pd.DataFrame()

  idx_mot = cab.index("MOTORISTAS")
  idx_fil = cab.index("FILIAL")
  idx_evt = cab.index("PICOS DE VELOCIDADE")

  dados = bruto.iloc[cab_idx + 1 :].copy()
  out = pd.DataFrame({
      "MOTORISTA": dados.iloc[:, idx_mot].apply(DataUtils.normalizar_texto),
      "FILIAL": dados.iloc[:, idx_fil].apply(DataUtils.normalizar_texto),
      "EVENTOS": pd.to_numeric(dados.iloc[:, idx_evt], errors="coerce").fillna(0),
  })
  out["EVENTOS"] = out["EVENTOS"].astype(int)
  out = out[(out["MOTORISTA"] != "") & (out["EVENTOS"] > 0)].copy()
  if out.empty:
    return pd.DataFrame()

  out["CATEGORIA"] = ""
  out["DATA_EVENTO"] = pd.Timestamp(df).strftime("%d/%m/%Y")
  out["OBSERVACAO"] = "Importado automaticamente do extrato mensal"
  out["FONTE_EVENTO"] = "EXTRATO_VELOCIDADE"
  out["ARQUIVO_FONTE"] = os.path.basename(caminho)
  return out[["MOTORISTA","CATEGORIA","DATA_EVENTO","EVENTOS","OBSERVACAO","FONTE_EVENTO","ARQUIVO_FONTE"]].reset_index(drop=True)

ARQUIVO_AUSENCIAS = os.path.join(DATA_DIR, "ausencias.csv")
ARQUIVO_DESCLASSIFICACOES = os.path.join(DATA_DIR, "desclassificacoes.csv")
ARQUIVO_CATEGORIAS_CUSTOM = os.path.join(DATA_DIR, "categorias_customizadas.csv")
ARQUIVO_CATEGORIAS_VIGENCIA = os.path.join(DATA_DIR, "categorias_customizadas_vigencia.csv")
ARQUIVO_FROTA_CUSTOM = os.path.join(DATA_DIR, "frota_customizada.csv")
ARQUIVO_MOTORISTAS_CUSTOM = os.path.join(DATA_DIR, "motoristas_customizados.csv")
ARQUIVO_INATIVOS = os.path.join(DATA_DIR, "inativos.csv")
ARQUIVO_DATAS_MOTORISTAS = os.path.join(DATA_DIR, "datas_motoristas.csv")
ARQUIVO_CODIGOS_FUNCIONAIS = os.path.join(DATA_DIR, "codigos_funcionais.csv")
ARQUIVO_EXCESSO_VELOCIDADE = os.path.join(DATA_DIR, "excesso_velocidade.csv")
ARQUIVO_CONTROLE_JORNADA = os.path.join(DATA_DIR, "controle_jornada.csv")

# Abastecimentos mensais: arquivos do tipo abastecimentos_MMYYYY.xlsx
# O sistema arquiva internamente cada competência em um CSV separado, evitando
# manter uma única planilha gigante. O arquivo legado uah_abastecimentos_3.xlsx
# é usado somente para uma migração inicial, quando ainda não existirem os arquivos
# históricos internos.
PADRAO_ABASTECIMENTOS_MENSAL = r"abastecimentos[_\s-]?(\d{2})[_-]?(\d{4})\.(xlsx|xlsm|xls)$"
ARQUIVO_ABASTECIMENTOS_LEGADO = _caminho_entrada("uah_abastecimentos_3.xlsx")

def _listar_arquivos_abastecimentos_mensais():
  encontrados = []
  for diretorio, nome in _listar_nomes_entrada():
    m = re.fullmatch(PADRAO_ABASTECIMENTOS_MENSAL, nome, flags=re.IGNORECASE)
    if m:
      encontrados.append((int(m.group(1)), int(m.group(2)), os.path.join(diretorio, nome)))
  return sorted(encontrados, key=lambda x: (x[1], x[0], os.path.basename(x[2]).lower()))

def _token_arquivos_abastecimentos_mensais():
  token=[]
  for mm, yyyy, caminho in _listar_arquivos_abastecimentos_mensais():
    try: token.append((caminho, os.path.getmtime(caminho), os.path.getsize(caminho)))
    except OSError: token.append((caminho,0.0,0))
  try:
    token.append((ARQUIVO_ABASTECIMENTOS_LEGADO, os.path.getmtime(ARQUIVO_ABASTECIMENTOS_LEGADO), os.path.getsize(ARQUIVO_ABASTECIMENTOS_LEGADO)))
  except OSError:
    token.append((ARQUIVO_ABASTECIMENTOS_LEGADO,0.0,0))
  return tuple(token)

def _arquivo_historico_abastecimentos(mm, yyyy):
  return os.path.join(DATA_DIR, f"historico_abastecimentos_{mm:02d}{yyyy:04d}.csv")

def _competencia_do_mes_abastecimento(mm, yyyy):
  # arquivo 082026 = competência 26/07/2026 a 25/08/2026
  fim = pd.Timestamp(year=yyyy, month=mm, day=25)
  inicio = (fim - pd.DateOffset(months=1)).replace(day=26)
  return inicio.normalize(), fim.normalize()

def _ler_planilha_abastecimentos_generica(caminho):
  try:
    return pd.read_excel(caminho, sheet_name=0, dtype=str, keep_default_na=False)
  except Exception as exc:
    print(f"Erro ao ler abastecimentos {os.path.basename(caminho)}: {exc}")
    return pd.DataFrame()

def _normalizar_base_abastecimentos_raw(df, mapa_frota):
  # Reutiliza exatamente a mesma normalização do DataLoader, mas recebe o DataFrame
  # já lido para permitir arquivamento mensal sem alterar as colunas originais.
  if df is None or df.empty:
    return pd.DataFrame()
  col_placa = DataUtils.encontrar_coluna(df, ["PLACA", "CAVALO"])
  col_km = DataUtils.encontrar_coluna(df, ["KM ATUAL", "KM", "KM_1", "QUILOMETRAGEM"])
  col_litros = DataUtils.encontrar_coluna(df, ["QTDE", "LITROS", "QUANTIDADE", "QTD"])
  col_valor = DataUtils.encontrar_coluna(df, ["VALOR TOTAL","VALOR","TOTAL","VALOR_TOTAL","VR TOTAL","VLR TOTAL","VALOR COMBUSTIVEL","VALOR (R$)"])
  col_motorista = DataUtils.encontrar_coluna(df, ["CONDUTOR", "MOTORISTA", "MOTORISTAS"])
  col_data = DataUtils.encontrar_coluna(df, ["DATA","Data","DATA ABASTECIMENTO","DATA_ABASTECIMENTO","DATA DO ABASTECIMENTO","DATA/HORA","DATA HORA","DATA EMISSAO","DT_ABASTECIMENTO","DT ABAST"])
  col_hora = DataUtils.encontrar_coluna(df, ["HORA","Hora","HORARIO","HORA ABASTECIMENTO"])
  if any(c is None for c in [col_placa,col_km,col_litros,col_motorista,col_data]):
    return pd.DataFrame()
  out=df.copy()
  # Identificador estável do registro, necessário para ordenar os abastecimentos
  # quando os dados vêm dos históricos mensais.
  out["_ORDEM_ORIGINAL"] = np.arange(len(out))
  out["PLACA_PADRONIZADA"]=out[col_placa].apply(DataUtils.padronizar_placa)
  out["KM_ATUAL_NUM"]=out[col_km].apply(DataUtils.converter_numero)
  out["QTDE_NUM"]=out[col_litros].apply(DataUtils.converter_numero)
  out["VALOR_NUM"]=out[col_valor].apply(DataUtils.converter_numero).fillna(0.0) if col_valor else 0.0
  out["CONDUTOR_NORMALIZADO"]=out[col_motorista].fillna("SEM MOTORISTA").apply(DataUtils.normalizar_texto)
  out["DATA_ORIGINAL"]=out[col_data]
  out["DATA_FILTRO"]=out[col_data].apply(criar_data_filtro)
  out["DATA_NUM"]=out["DATA_FILTRO"]
  out["DATA"]=out["DATA_FILTRO"]
  out["DATA_HORA_ABASTECIMENTO"]=out[col_data].apply(_parse_datetime_flex)
  if col_hora:
    hs=out[col_hora].apply(_parse_datetime_flex)
    mask=hs.notna() & out["DATA_HORA_ABASTECIMENTO"].notna()
    out.loc[mask,"DATA_HORA_ABASTECIMENTO"]=out.loc[mask,"DATA_HORA_ABASTECIMENTO"].dt.normalize()+pd.to_timedelta(hs.loc[mask].dt.hour*3600+hs.loc[mask].dt.minute*60+hs.loc[mask].dt.second,unit="s")
  out["TIPO"]=out["PLACA_PADRONIZADA"].map(mapa_frota)
  sem=out["TIPO"].isna()
  for idx in out.index[sem]:
    eq=DataUtils.placa_equivalente_mercosul(out.at[idx,"PLACA_PADRONIZADA"])
    if eq and eq in mapa_frota: out.at[idx,"TIPO"]=mapa_frota[eq]
  out["REGISTRO_VALIDO"]=(out["PLACA_PADRONIZADA"]!="") & out["KM_ATUAL_NUM"].notna() & (out["KM_ATUAL_NUM"]>0) & out["QTDE_NUM"].notna() & (out["QTDE_NUM"]>0)
  return out

def _colunas_historico_abastecimentos():
  return ["ID_ABASTECIMENTO","_ORDEM_ORIGINAL","PLACA_PADRONIZADA","KM_ATUAL_NUM","QTDE_NUM","VALOR_NUM","CONDUTOR_NORMALIZADO","DATA_FILTRO","DATA_NUM","DATA","DATA_HORA_ABASTECIMENTO","TIPO","REGISTRO_VALIDO","MOTORISTA_ABASTECIMENTO_ORIGINAL"]

ARQUIVO_ASSINATURAS_IMPORT = os.path.join(DATA_DIR, "assinaturas_importacao.json")

def _assinatura_arquivo(caminho, extra=""):
  h = hashlib.md5()
  with open(caminho, "rb") as f:
    for bloco in iter(lambda: f.read(1 << 20), b""):
      h.update(bloco)
  h.update(str(extra).encode("utf-8"))
  return h.hexdigest()

def _carregar_assinaturas():
  try:
    with open(ARQUIVO_ASSINATURAS_IMPORT, "r", encoding="utf-8") as f:
      d = _json.load(f)
    return d if isinstance(d, dict) else {}
  except Exception:
    return {}

def _salvar_assinaturas(d):
  try:
    garantir_diretorio()
    tmp = ARQUIVO_ASSINATURAS_IMPORT + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
      _json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(tmp, ARQUIVO_ASSINATURAS_IMPORT)
    remoto_enviar_arquivo(ARQUIVO_ASSINATURAS_IMPORT)
  except Exception as exc:
    print(f"Aviso: não foi possível salvar assinaturas de importação: {exc}")

def _arquivar_abastecimentos_mensais(mapa_frota):
  """Importa cada arquivo mensal para um histórico por competência.

  Regras:
  - O arquivo mensal da competência é a fonte oficial daquela competência.
  - Ao existir o Excel mensal, o histórico daquela competência é RECONSTRUÍDO
    (não concatenado), evitando duplicações e resíduos de versões anteriores.
  - O histórico de competências anteriores permanece salvo mesmo que o Excel
    correspondente seja removido da hospedagem.
  - Cada linha recebe ID_ABASTECIMENTO único por competência/arquivo.
  """
  garantir_diretorio()
  cols = _colunas_historico_abastecimentos()
  # Só reprocessa uma planilha quando ela (ou o cadastro de frota) mudou: evita reler Excel e regravar CSV a cada clique.
  assin = _carregar_assinaturas(); novas = dict(assin); mudou = False
  try:
    frota_sig = hashlib.md5(repr(sorted((str(k), str(v)) for k, v in mapa_frota.items())).encode("utf-8")).hexdigest()
  except Exception:
    frota_sig = ""

  # Primeiro, processa os arquivos mensais presentes.
  mensal_processados = set()
  for mm, yyyy, caminho in _listar_arquivos_abastecimentos_mensais():
    _chave_ass = os.path.basename(caminho)
    _sig = _assinatura_arquivo(caminho, frota_sig)
    if assin.get(_chave_ass) == _sig and os.path.exists(_arquivo_historico_abastecimentos(mm, yyyy)):
      mensal_processados.add((mm, yyyy))
      continue
    raw = _ler_planilha_abastecimentos_generica(caminho)
    norm = _normalizar_base_abastecimentos_raw(raw, mapa_frota)
    if norm.empty or "DATA_FILTRO" not in norm.columns:
      continue

    datas = pd.to_datetime(norm["DATA_FILTRO"], errors="coerce").dt.normalize()
    fim_comp = pd.Timestamp(year=yyyy, month=mm, day=25).normalize()
    ini_comp = (fim_comp - pd.DateOffset(months=1)).replace(day=26).normalize()
    norm = norm.loc[datas.notna() & (datas >= ini_comp) & (datas <= fim_comp)].copy()
    if norm.empty:
      # Se o arquivo mensal estiver vazio/incompatível, não destrói um histórico já válido.
      continue

    norm["ID_ABASTECIMENTO"] = [
        f"{yyyy:04d}{mm:02d}-{int(i):06d}"
        for i in norm["_ORDEM_ORIGINAL"].fillna(0).astype(int)
    ]
    norm["MOTORISTA_ABASTECIMENTO_ORIGINAL"] = norm["CONDUTOR_NORMALIZADO"]

    for c in cols:
      if c not in norm.columns:
        norm[c] = ""
    part = norm[cols].copy()

    arq = _arquivo_historico_abastecimentos(mm, yyyy)
    # Fonte mensal substitui completamente o snapshot anterior da mesma competência.
    _salvar_csv_com_backup(part, arq)
    mensal_processados.add((mm, yyyy))
    novas[_chave_ass] = _sig; mudou = True

  # Migração do legado somente para competências ainda sem histórico mensal.
  _sig_leg = _assinatura_arquivo(ARQUIVO_ABASTECIMENTOS_LEGADO, frota_sig) if os.path.exists(ARQUIVO_ABASTECIMENTOS_LEGADO) else ""
  if _sig_leg and assin.get("__legado__") != _sig_leg:
    novas["__legado__"] = _sig_leg; mudou = True
    raw = _ler_planilha_abastecimentos_generica(ARQUIVO_ABASTECIMENTOS_LEGADO)
    norm = _normalizar_base_abastecimentos_raw(raw, mapa_frota)
    if not norm.empty and "DATA_FILTRO" in norm.columns:
      datas = pd.to_datetime(norm["DATA_FILTRO"], errors="coerce").dt.normalize()
      norm = norm.loc[datas.notna()].copy()
      if not norm.empty:
        fim_comp = datas.apply(
            lambda d: ((d + pd.DateOffset(months=1)).replace(day=25)
                       if pd.notna(d) and d.day >= 26
                       else (d.replace(day=25) if pd.notna(d) else pd.NaT))
        )
        comp_keys = fim_comp.dt.strftime("%m%Y")
        for key in comp_keys.dropna().unique():
          mm, yyyy = int(key[:2]), int(key[2:])
          if (mm, yyyy) in mensal_processados:
            continue
          arq = _arquivo_historico_abastecimentos(mm, yyyy)
          # Não reprocessa o legado sobre um histórico já consolidado.
          if os.path.exists(arq):
            continue
          mask = comp_keys == key
          part = norm.loc[mask].copy()
          if part.empty:
            continue
          part["ID_ABASTECIMENTO"] = [
              f"LEGACY-{yyyy:04d}{mm:02d}-{int(i):06d}"
              for i in part["_ORDEM_ORIGINAL"].fillna(0).astype(int)
          ]
          part["MOTORISTA_ABASTECIMENTO_ORIGINAL"] = part["CONDUTOR_NORMALIZADO"]
          for c in cols:
            if c not in part.columns:
              part[c] = ""
          _salvar_csv_com_backup(part[cols], arq)
  if mudou:
    _salvar_assinaturas(novas)

def _carregar_historico_abastecimentos_total():
  registros=[]
  diretorio = DATA_DIR if DATA_DIR and DATA_DIR!="." else "."
  for nome in os.listdir(diretorio):
    m=re.fullmatch(r"historico_abastecimentos_(\d{2})(\d{4})\.csv",nome,re.IGNORECASE)
    if not m:
      continue
    mm, yyyy = int(m.group(1)), int(m.group(2))
    caminho=os.path.join(diretorio,nome)
    try:
      df=pd.read_csv(caminho,dtype=str,encoding="utf-8-sig")
      for c in _colunas_historico_abastecimentos():
        if c not in df.columns: df[c]=""
      df["_ORDEM_ORIGINAL"] = pd.to_numeric(df["_ORDEM_ORIGINAL"], errors="coerce").fillna(
          pd.Series(range(len(df)), index=df.index)
      ).astype(int)
      # Histórico antigo sem ID: gera identificador único usando competência + posição.
      idv = df["ID_ABASTECIMENTO"].fillna("").astype(str).str.strip()
      falt = idv.eq("")
      if falt.any():
        df.loc[falt, "ID_ABASTECIMENTO"] = [
            f"{yyyy:04d}{mm:02d}-{i:06d}" for i in df.index[falt]
        ]
      for c in ["KM_ATUAL_NUM","QTDE_NUM","VALOR_NUM"]:
        df[c]=df[c].apply(DataUtils.converter_numero)
      df["REGISTRO_VALIDO"]=df["REGISTRO_VALIDO"].astype(str).str.lower().isin(["true","1","sim"])
      df["DATA_FILTRO"]=df["DATA_FILTRO"].apply(parse_data_filtro)
      df["DATA_NUM"]=df["DATA_FILTRO"]
      df["DATA"]=df["DATA_FILTRO"]
      df["DATA_HORA_ABASTECIMENTO"]=df["DATA_HORA_ABASTECIMENTO"].apply(_parse_datetime_flex)
      registros.append(df[_colunas_historico_abastecimentos()])
    except Exception as exc:
      print(f"Erro ao carregar {nome}: {exc}")
  if not registros:
    return pd.DataFrame()
  return pd.concat(registros,ignore_index=True)

ARQUIVO_USUARIOS_ACESSO = os.path.join(DATA_DIR, "usuarios_acesso.csv")

VALOR_PONTO_POR_CATEGORIA = {
    "TRUCK": 1.40,
    "BITRUCK": 1.63,
    "CARRETA": 1.87,
    "BITREM": 2.10,
    "RODOTREM": 2.45,
    "RODOENTREGA": 2.45,
}



def garantir_diretorio():
  """Garante a existência do diretório de dados antes de operações de escrita."""
  if DATA_DIR and DATA_DIR != "." and not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR, exist_ok=True)


# ================================================================
# BACKUP / PROTEÇÃO DOS DADOS INSERIDOS NO APLICATIVO
# ================================================================
BACKUP_DIR = os.path.join(DATA_DIR, "backups")
BACKUP_RETENTION = 20
import sys as _sys, types as _types, threading as _threading
_PERSIST = _sys.modules.get("__premio_persist__")
if _PERSIST is None:
    _PERSIST = _types.ModuleType("__premio_persist__")
    _PERSIST.estado = {"ultimo_ok": None, "erro": None, "ultimo_snapshot": 0.0, "config_erro": None}
    _PERSIST.clientes = {}; _PERSIST.restaurado = set(); _PERSIST.auto_ts = 0.0
    _PERSIST.pendentes = {}; _PERSIST.snap_pendente = False
    _PERSIST.lock = _threading.Lock(); _PERSIST.thread = None
    _sys.modules["__premio_persist__"] = _PERSIST
_BACKUP_AUTO_LAST_TS = 0.0
_BACKUP_AUTO_MIN_INTERVAL = 180.0  # um snapshot antes de uma sequência de gravações


def _arquivos_de_dados_para_backup():
    """Retorna somente os arquivos de dados persistentes do aplicativo.

    Entradas mensais Excel e código-fonte não entram no backup de dados do aplicativo.
    Históricos CSV, cadastros e demais arquivos de estado entram.
    """
    if not DATA_DIR or not os.path.isdir(DATA_DIR):
        return []
    extensoes = {".csv", ".parquet", ".json", ".db", ".sqlite", ".sqlite3", ".txt"}
    ignorar_dirs = {"backups", "__pycache__", "node_modules", "venv", "env", "site-packages", "dist", "build"}
    ignorar_arq = {"requirements.txt", "runtime.txt", "packages.txt", "readme.txt", "license.txt"}
    arquivos = []
    for root, dirs, files in os.walk(DATA_DIR):
        # O diretório de backups não pode entrar dentro de outro backup.
        dirs[:] = [d for d in dirs
                   if os.path.abspath(os.path.join(root, d)) != os.path.abspath(BACKUP_DIR)
                   and d not in ignorar_dirs and not d.startswith(".")]
        for nome in files:
            caminho = os.path.join(root, nome)
            if Path(nome).suffix.lower() in extensoes and nome.lower() not in ignorar_arq:
                arquivos.append(caminho)
    return sorted(arquivos)


def _nome_backup(prefixo="backup"):
    return f"{prefixo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"


def criar_backup_automatico(motivo="auto"):
    """Cria um snapshot local antes de uma gravação, sem interromper o salvamento."""
    agora = datetime.now().timestamp()
    if agora - _PERSIST.auto_ts < _BACKUP_AUTO_MIN_INTERVAL:
        return None
    try:
        garantir_diretorio()
        os.makedirs(BACKUP_DIR, exist_ok=True)
        caminho_zip = os.path.join(BACKUP_DIR, _nome_backup(f"auto_{motivo}"))
        arquivos = _arquivos_de_dados_para_backup()
        with zipfile.ZipFile(caminho_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            manifest = [
                f"Data/hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
                f"Motivo: {motivo}",
                f"DATA_DIR: {os.path.abspath(DATA_DIR or '.')}",
                "Arquivos:",
            ]
            base = os.path.abspath(DATA_DIR or ".")
            for caminho in arquivos:
                rel = os.path.relpath(caminho, base)
                zf.write(caminho, arcname=rel)
                manifest.append(rel)
            zf.writestr("MANIFESTO.txt", "\n".join(manifest))
        _PERSIST.auto_ts = agora
        _limpar_backups_antigos()
        return caminho_zip
    except Exception as exc:
        print(f"Aviso: não foi possível criar backup automático: {exc}")
        return None


def _limpar_backups_antigos():
    try:
        if not os.path.isdir(BACKUP_DIR):
            return
        arquivos = [
            os.path.join(BACKUP_DIR, n) for n in os.listdir(BACKUP_DIR)
            if n.lower().endswith(".zip")
        ]
        arquivos.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        for caminho in arquivos[BACKUP_RETENTION:]:
            try:
                os.remove(caminho)
            except OSError:
                pass
    except Exception:
        pass


def criar_backup_manual_bytes():
    """Monta um backup completo dos dados atuais em memória para download."""
    memoria = io.BytesIO()
    arquivos = _arquivos_de_dados_para_backup()
    base = os.path.abspath(DATA_DIR or ".")
    with zipfile.ZipFile(memoria, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        manifest = [
            f"Data/hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
            f"DATA_DIR: {base}",
            "Arquivos:",
        ]
        for caminho in arquivos:
            rel = os.path.relpath(caminho, base)
            zf.write(caminho, arcname=rel)
            manifest.append(rel)
        zf.writestr("MANIFESTO.txt", "\n".join(manifest))
    memoria.seek(0)
    return memoria.getvalue()


def _listar_backups_salvos():
    try:
        if not os.path.isdir(BACKUP_DIR):
            return []
        dados = []
        for nome in os.listdir(BACKUP_DIR):
            if not nome.lower().endswith(".zip"):
                continue
            caminho = os.path.join(BACKUP_DIR, nome)
            try:
                dados.append({
                    "ARQUIVO": nome,
                    "DATA": datetime.fromtimestamp(os.path.getmtime(caminho)).strftime('%d/%m/%Y %H:%M:%S'),
                    "TAMANHO": f"{os.path.getsize(caminho)/1024:.1f} KB",
                    "CAMINHO": caminho,
                })
            except OSError:
                pass
        return sorted(dados, key=lambda x: x["DATA"], reverse=True)
    except Exception:
        return []


def _salvar_csv_com_backup(df: pd.DataFrame, caminho: str):
    """Grava um arquivo de dados criando snapshot antes da primeira gravação da sequência."""
    criar_backup_automatico("antes_salvar")
    garantir_diretorio()
    df.to_csv(caminho, index=False, encoding="utf-8-sig")
    remoto_enviar_arquivo(caminho)   # espelho externo (no-op se não configurado)
    remoto_snapshot()                # snapshot .zip externo (limitado por intervalo)


# ================================================================
# BACKUP EXTERNO / PERSISTÊNCIA FORA DO SERVIDOR (independe de Railway)
# ----------------------------------------------------------------
# Espelha cada arquivo de dados gravado pelo app em um armazenamento
# externo e restaura automaticamente o que estiver faltando quando o
# servidor reinicia com disco vazio.
#
# Configuração (variáveis de ambiente ou st.secrets):
#   BACKUP_REMOTE=s3 | dir          (se S3_BUCKET existir, assume s3)
#   S3_BUCKET, S3_ACCESS_KEY_ID, S3_SECRET_ACCESS_KEY
#   S3_ENDPOINT_URL                 (Cloudflare R2, Backblaze B2, MinIO...)
#   S3_REGION                       (padrão "auto")
#   BACKUP_REMOTE_DIR               (modo "dir": pasta externa/sincronizada)
#   BACKUP_REMOTE_PREFIX            (padrão "premio-motoristas")
#   BACKUP_REMOTE_SNAPSHOT_SEGUNDOS (padrão 600) | BACKUP_REMOTE_RETENCAO (padrão 30)
# ================================================================
import time as _time
import json as _json

_VERSAO_BACKUP = "v30"

_EXT_DADOS = {".csv", ".parquet", ".json", ".db", ".sqlite", ".sqlite3", ".txt"}
_NOMES_IGNORADOS = {"requirements.txt", "runtime.txt", "packages.txt", "readme.txt", "license.txt"}
_DIRS_IGNORADOS = {"backups", "__pycache__", "node_modules", "venv", "env", "site-packages", "dist", "build"}


def _limpa_cfg(valor):
    return str(valor).strip().strip("\"'").strip().replace("\r", "").replace("\n", "")


def _cfg(nome, padrao=""):
    try:
        valor = st.secrets.get(nome)
        if valor:
            return _limpa_cfg(valor)
    except Exception:
        pass
    valor = os.getenv(nome)
    if valor:
        return _limpa_cfg(valor)
    return padrao


def _rel_dados(caminho):
    """Caminho relativo (com '/') se o arquivo deve ser espelhado; senão None."""
    base = os.path.abspath(DATA_DIR or ".")
    rel = os.path.relpath(os.path.abspath(caminho), base).replace(os.sep, "/")
    partes = rel.split("/")
    if rel.startswith("..") or any(p in _DIRS_IGNORADOS or p.startswith(".") for p in partes[:-1]):
        return None
    if partes[-1].lower() in _NOMES_IGNORADOS or Path(partes[-1]).suffix.lower() not in _EXT_DADOS:
        return None
    return rel


class _RemotoS3:
    modo = "S3 compatível"

    def __init__(self, bucket, endpoint, chave, segredo, regiao):
        import boto3
        from botocore.config import Config
        self.bucket = bucket
        self.c = boto3.client(
            "s3", endpoint_url=endpoint or None, aws_access_key_id=chave,
            aws_secret_access_key=segredo, region_name=regiao or "auto",
            config=Config(connect_timeout=5, read_timeout=20, retries={"max_attempts": 2}, signature_version="s3v4"),
        )

    def put(self, key, data):
        self.c.put_object(Bucket=self.bucket, Key=key, Body=data)

    def get(self, key):
        return self.c.get_object(Bucket=self.bucket, Key=key)["Body"].read()

    def list(self, prefix):
        saida, token = [], None
        while True:
            kw = {"Bucket": self.bucket, "Prefix": prefix}
            if token:
                kw["ContinuationToken"] = token
            r = self.c.list_objects_v2(**kw)
            for o in r.get("Contents", []):
                saida.append((o["Key"], o["Size"], o["LastModified"]))
            if r.get("IsTruncated"):
                token = r.get("NextContinuationToken")
            else:
                break
        return saida

    def delete(self, key):
        self.c.delete_object(Bucket=self.bucket, Key=key)


class _RemotoDir:
    modo = "Pasta externa"

    def __init__(self, pasta):
        self.base = os.path.abspath(pasta)
        os.makedirs(self.base, exist_ok=True)

    def _p(self, key):
        destino = os.path.abspath(os.path.join(self.base, key))
        if not destino.startswith(self.base + os.sep):
            raise ValueError("chave inválida")
        return destino

    def put(self, key, data):
        p = self._p(key)
        os.makedirs(os.path.dirname(p), exist_ok=True)
        tmp = p + ".tmp"
        with open(tmp, "wb") as f:
            f.write(data)
        os.replace(tmp, p)

    def get(self, key):
        with open(self._p(key), "rb") as f:
            return f.read()

    def list(self, prefix):
        saida = []
        for root, _d, files in os.walk(self.base):
            for n in files:
                if n.endswith(".tmp"):
                    continue
                p = os.path.join(root, n)
                key = os.path.relpath(p, self.base).replace(os.sep, "/")
                if key.startswith(prefix):
                    saida.append((key, os.path.getsize(p), datetime.fromtimestamp(os.path.getmtime(p))))
        return saida

    def delete(self, key):
        try:
            os.remove(self._p(key))
        except OSError:
            pass


class _RemotoGitHub:
    """Backup em um repositório PRIVADO do GitHub (gratuito, sem cartão). O histórico de versões é o histórico de commits."""
    modo = "GitHub (repositório privado)"
    snapshots = False  # o próprio git já guarda as versões

    def __init__(self, token, repo, branch="main"):
        if not token or "/" not in (repo or ""):
            raise ValueError("defina GITHUB_TOKEN e GITHUB_REPO (formato usuario/repositorio)")
        self.token, self.repo, self.branch = token, repo.strip("/"), branch or "main"

    def _req(self, metodo, caminho, corpo=None, raw=False):
        import urllib.request, urllib.error
        dados = _json.dumps(corpo).encode("utf-8") if corpo is not None else None
        base_repo = f"https://api.github.com/repos/{self.repo}"
        url = caminho if caminho.startswith("https://") else (f"{base_repo}/{caminho}" if caminho else base_repo)
        req = urllib.request.Request(url, data=dados, method=metodo)
        req.add_header("Authorization", f"Bearer {self.token}")
        req.add_header("Accept", "application/vnd.github.raw" if raw else "application/vnd.github+json")
        req.add_header("X-GitHub-Api-Version", "2022-11-28")
        req.add_header("User-Agent", "premio-motoristas-backup")
        if dados is not None:
            req.add_header("Content-Type", "application/json")
        try:
            with urllib.request.urlopen(req, timeout=20) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            return e.code, e.read()

    def _url(self, key):
        from urllib.parse import quote
        return f"contents/{quote(key)}?ref={quote(self.branch)}"

    def _sha(self, key):
        status, corpo = self._req("GET", self._url(key))
        return _json.loads(corpo).get("sha") if status == 200 else None

    def put(self, key, data):
        from urllib.parse import quote
        blob = hashlib.sha1(b"blob %d\0" % len(data) + data).hexdigest()
        for _ in range(2):
            sha = self._sha(key)
            if sha == blob:
                return  # conteúdo idêntico: não gera commit
            corpo = {"message": f"backup: {key}", "content": base64.b64encode(data).decode("ascii"), "branch": self.branch}
            if sha:
                corpo["sha"] = sha
            status, resp = self._req("PUT", f"contents/{quote(key)}", corpo)
            if status in (200, 201):
                return
            if status not in (409, 422):
                raise RuntimeError(f"GitHub {status}: {resp[:200]!r}")
        raise RuntimeError("GitHub: conflito ao gravar o arquivo")

    def get(self, key):
        status, resp = self._req("GET", self._url(key), raw=True)
        if status != 200:
            raise RuntimeError(f"GitHub {status} ao ler {key}")
        return resp

    def list(self, prefix):
        from urllib.parse import quote
        status, resp = self._req("GET", f"git/trees/{quote(self.branch)}?recursive=1")
        if status in (404, 409):
            return []
        if status != 200:
            raise RuntimeError(f"GitHub {status}: {resp[:200]!r}")
        return [(i["path"], i.get("size", 0), None) for i in _json.loads(resp).get("tree", [])
                if i.get("type") == "blob" and i["path"].startswith(prefix)]

    def delete(self, key):
        from urllib.parse import quote
        sha = self._sha(key)
        if sha:
            self._req("DELETE", f"contents/{quote(key)}", {"message": f"remove: {key}", "sha": sha, "branch": self.branch})

    def testar(self):
        from urllib.parse import quote
        status, resp = self._req("GET", "")
        if status == 401:
            return False, "401 – o GitHub recusou o token (inválido, incompleto, expirado ou revogado). Gere outro e cole inteiro."
        if status == 403:
            return False, "403 – o token não tem permissão neste repositório (ou foi bloqueado pela organização)."
        if status == 404:
            dono = "?"
            acessiveis = []
            try:
                su, ru = self._req("GET", "https://api.github.com/user")
                if su == 200:
                    dono = _json.loads(ru).get("login", "?")
                sr, rr = self._req("GET", "https://api.github.com/user/repos?per_page=50")
                if sr == 200:
                    acessiveis = [x.get("full_name", "") for x in _json.loads(rr)]
            except Exception:
                pass
            lista = ", ".join(acessiveis) if acessiveis else "nenhum"
            return False, (
                f"404 – o token NÃO enxerga o repositório “{self.repo}”. "
                f"Token pertence à conta: {dono}. Repositórios que o token enxerga: {lista}. "
                "Se o repositório não está nessa lista, edite o token (Repository access → Only select repositories) "
                "e selecione-o; se o nome da lista for diferente, copie exatamente esse nome para GITHUB_REPO."
            )
        if status != 200:
            return False, f"Resposta inesperada do GitHub: {status}"
        info = _json.loads(resp)
        st_b, _ = self._req("GET", f"branches/{quote(self.branch)}")
        if st_b == 404:
            return False, f"Repositório OK, mas o branch '{self.branch}' não existe. Ajuste GITHUB_BRANCH."
        if not info.get("private", True):
            return False, "ATENÇÃO: o repositório é PÚBLICO. Torne-o privado antes de salvar dados."
        perm = info.get("permissions")
        if isinstance(perm, dict) and not perm.get("push", True):
            return False, "Conectou, mas o token só tem leitura. Ative Contents: Read and write."
        return True, "Conexão OK: repositório privado encontrado e token com acesso."


def _estado_remoto():
    return _PERSIST.estado


_NOMES_CFG_REMOTO = ["BACKUP_REMOTE", "S3_BUCKET", "S3_ENDPOINT_URL", "S3_ACCESS_KEY_ID", "S3_SECRET_ACCESS_KEY",
                     "S3_REGION", "BACKUP_REMOTE_DIR", "GITHUB_TOKEN", "GITHUB_REPO", "GITHUB_BRANCH"]


def _assinatura_cfg_remoto():
    return hash(tuple(_cfg(n) for n in _NOMES_CFG_REMOTO))


def _remoto_cliente_criar(_assinatura):
    est = _estado_remoto()
    est["erro"] = None
    est["config_erro"] = None
    modo = _cfg("BACKUP_REMOTE").lower()
    if not modo and _cfg("S3_BUCKET"):
        modo = "s3"
    if not modo and _cfg("GITHUB_TOKEN") and _cfg("GITHUB_REPO"):
        modo = "github"
    try:
        if modo == "github":
            return _RemotoGitHub(_cfg("GITHUB_TOKEN"), _cfg("GITHUB_REPO"), _cfg("GITHUB_BRANCH", "main"))
        if modo == "s3":
            return _RemotoS3(_cfg("S3_BUCKET"), _cfg("S3_ENDPOINT_URL"), _cfg("S3_ACCESS_KEY_ID"),
                             _cfg("S3_SECRET_ACCESS_KEY"), _cfg("S3_REGION", "auto"))
        if modo == "dir" and _cfg("BACKUP_REMOTE_DIR"):
            return _RemotoDir(_cfg("BACKUP_REMOTE_DIR"))
    except Exception as exc:
        est["config_erro"] = f"{type(exc).__name__}: {exc}"
        print(f"Backup externo indisponível: {est['config_erro']}")
    return None


def _remoto_cliente_build(_assinatura):
    if _assinatura not in _PERSIST.clientes:
        _PERSIST.clientes[_assinatura] = _remoto_cliente_criar(_assinatura)
    return _PERSIST.clientes[_assinatura]


def _remoto_cliente():
    return _remoto_cliente_build(_assinatura_cfg_remoto())


def _prefixo_remoto():
    return (_cfg("BACKUP_REMOTE_PREFIX", "premio-motoristas") or "premio-motoristas").strip("/")


def _marcar_ok():
    est = _estado_remoto()
    est["ultimo_ok"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    est["erro"] = None


def _marcar_erro(exc):
    _estado_remoto()["erro"] = f"{type(exc).__name__}: {exc}"
    print(f"Aviso: falha no backup externo: {exc}")


def remoto_status():
    est = _estado_remoto()
    r = _remoto_cliente()
    return {"ativo": r is not None, "modo": getattr(r, "modo", ""), "erro": est.get("erro") or est.get("config_erro"),
            "ultimo_ok": est.get("ultimo_ok")}


def remoto_testar_conexao():
    r = _remoto_cliente()
    if r is None:
        return False, "Backup externo não configurado."
    try:
        if hasattr(r, "testar"):
            ok, msg = r.testar()
        else:
            r.list(f"{_prefixo_remoto()}/dados/")
            ok, msg = True, "Conexão OK."
        if ok:
            _marcar_ok()
        else:
            _estado_remoto()["erro"] = msg
        return ok, msg
    except Exception as exc:
        _marcar_erro(exc)
        return False, f"{type(exc).__name__}: {exc}"


def _enviar_agora(r, pref, caminho, rel):
    try:
        with open(caminho, "rb") as f:
            r.put(f"{pref}/dados/{rel}", f.read())
        _marcar_ok()
        return True
    except Exception as exc:
        _marcar_erro(exc)
        return False


def _worker_envio():
    while True:
        _time.sleep(1.5)  # agrupa várias gravações seguidas
        with _PERSIST.lock:
            itens = dict(_PERSIST.pendentes); _PERSIST.pendentes.clear()
            snap = _PERSIST.snap_pendente; _PERSIST.snap_pendente = False
            if not itens and not snap:
                _PERSIST.thread = None
                return
        for caminho, (r, pref, rel) in itens.items():
            if os.path.isfile(caminho):
                _enviar_agora(r, pref, caminho, rel)
        if snap:
            try:
                _remoto_snapshot_sync(False)
            except Exception as exc:
                _marcar_erro(exc)


def _iniciar_worker():
    with _PERSIST.lock:
        if _PERSIST.thread is None or not _PERSIST.thread.is_alive():
            t = _threading.Thread(target=_worker_envio, daemon=True)
            _PERSIST.thread = t
            t.start()


def remoto_enviar_arquivo(caminho, sincrono=False):
    """Envia ao backup externo. Por padrão em segundo plano (não trava a tela)."""
    r = _remoto_cliente()
    if r is None:
        return False
    try:
        rel = _rel_dados(caminho)
        if rel is None or not os.path.isfile(caminho):
            return False
        pref = _prefixo_remoto()
        if sincrono:
            return _enviar_agora(r, pref, caminho, rel)
        with _PERSIST.lock:
            _PERSIST.pendentes[caminho] = (r, pref, rel)
        _iniciar_worker()
        return True
    except Exception as exc:
        _marcar_erro(exc)
        return False


def remoto_enviar_tudo():
    n = 0
    for caminho in _arquivos_de_dados_para_backup():
        if remoto_enviar_arquivo(caminho, sincrono=True):
            n += 1
    return n


def _remoto_snapshot_sync(forcar=False):
    """Envia um .zip completo (histórico de versões). Limitado por intervalo, salvo se forçado."""
    r = _remoto_cliente()
    if r is None:
        return False
    if not getattr(r, "snapshots", True):
        return False
    est = _estado_remoto()
    intervalo = int(_cfg("BACKUP_REMOTE_SNAPSHOT_SEGUNDOS", "600") or 600)
    if not forcar and _time.time() - est["ultimo_snapshot"] < intervalo:
        return False
    try:
        pref = f"{_prefixo_remoto()}/snapshots/"
        r.put(pref + _nome_backup("snapshot"), criar_backup_manual_bytes())
        est["ultimo_snapshot"] = _time.time()
        retencao = int(_cfg("BACKUP_REMOTE_RETENCAO", "30") or 30)
        antigos = sorted(r.list(pref), key=lambda x: x[0], reverse=True)[retencao:]
        for key, _s, _m in antigos:
            r.delete(key)
        _marcar_ok()
        return True
    except Exception as exc:
        _marcar_erro(exc)
        return False


def remoto_snapshot(forcar=False):
    if forcar:
        return _remoto_snapshot_sync(True)
    r = _remoto_cliente()
    if r is None or not getattr(r, "snapshots", True):
        return False
    with _PERSIST.lock:
        _PERSIST.snap_pendente = True
    _iniciar_worker()
    return True


def remoto_listar_snapshots():
    r = _remoto_cliente()
    if r is None or not getattr(r, "snapshots", True):
        return []
    try:
        pref = f"{_prefixo_remoto()}/snapshots/"
        itens = sorted(r.list(pref), key=lambda x: x[0], reverse=True)
        return [{"ARQUIVO": k[len(pref):], "TAMANHO": f"{s/1024:.1f} KB",
                 "DATA": m.strftime("%d/%m/%Y %H:%M:%S") if hasattr(m, "strftime") else str(m), "KEY": k}
                for k, s, m in itens]
    except Exception as exc:
        _marcar_erro(exc)
        return []


def remoto_baixar_snapshot(key):
    r = _remoto_cliente()
    return r.get(key) if r is not None else b""


def remoto_restaurar(sobrescrever=False):
    """Baixa os arquivos de dados do espelho externo. Por padrão só traz o que falta localmente."""
    r = _remoto_cliente()
    if r is None:
        return 0
    base = os.path.abspath(DATA_DIR or ".")
    pref = f"{_prefixo_remoto()}/dados/"
    n = 0
    for key, _s, _m in r.list(pref):
        rel = key[len(pref):]
        if not rel or _rel_dados(os.path.join(base, rel)) is None:
            continue
        destino = os.path.abspath(os.path.join(base, rel))
        if not destino.startswith(base + os.sep):
            continue
        if os.path.exists(destino) and not sobrescrever:
            continue
        os.makedirs(os.path.dirname(destino), exist_ok=True)
        with open(destino, "wb") as f:
            f.write(r.get(key))
        n += 1
    _marcar_ok()
    return n


def restaurar_zip_bytes(dados, sobrescrever=True):
    """Restaura um .zip de backup (gerado pelo próprio app) para o DATA_DIR."""
    base = os.path.abspath(DATA_DIR or ".")
    n = 0
    with zipfile.ZipFile(io.BytesIO(dados)) as zf:
        for info in zf.infolist():
            nome = info.filename
            if info.is_dir() or nome == "MANIFESTO.txt":
                continue
            destino = os.path.abspath(os.path.join(base, nome))
            if not destino.startswith(base + os.sep) or _rel_dados(destino) is None:
                continue
            if os.path.exists(destino) and not sobrescrever:
                continue
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            with open(destino, "wb") as f:
                f.write(zf.read(info))
            remoto_enviar_arquivo(destino)
            n += 1
    return n


def _pos_restauracao():
    """Limpa caches/estado de sessão para o app reler os arquivos restaurados."""
    for k in ["ausencias", "desclassificacoes", "categorias_vigencia", "mapa_cat_custom",
              "excesso_velocidade", "controle_jornada"]:
        st.session_state.pop(k, None)
    try:
        carregar_base.clear()
    except Exception:
        pass


def _restaurar_na_inicializacao(_assinatura=None):
    if _assinatura in _PERSIST.restaurado:
        return 0
    _PERSIST.restaurado.add(_assinatura)
    """Roda uma vez por processo: traz do espelho o que faltar e, se o espelho estiver vazio, semeia com os dados locais."""
    r = _remoto_cliente()
    if r is None:
        return 0
    try:
        garantir_diretorio()
        n = remoto_restaurar(False)
        if not r.list(f"{_prefixo_remoto()}/dados/"):
            remoto_enviar_tudo()
        return n
    except Exception as exc:
        _marcar_erro(exc)
        return 0


_restaurar_na_inicializacao(_assinatura_cfg_remoto())



def carregar_ausencias() -> pd.DataFrame:
  """Carrega as ausências salvas em disco ou retorna DataFrame vazio."""
  if os.path.exists(ARQUIVO_AUSENCIAS):
    try:
      df = pd.read_csv(ARQUIVO_AUSENCIAS, dtype=str, encoding="utf-8-sig")
      if "DATA_FIM" not in df.columns:
        df["DATA_FIM"] = ""
      if "DIAS" in df.columns:
        df["DIAS"] = pd.to_numeric(df["DIAS"], errors="coerce").fillna(1)
      else:
        df["DIAS"] = 1
      colunas = ["MOTORISTA", "TIPO_AUSENCIA", "DATA_INICIO", "DATA_FIM", "DIAS", "OBSERVACAO"]
      for coluna in colunas:
        if coluna not in df.columns:
          df[coluna] = ""
      return df[colunas]
    except Exception as e:
      print(f"Erro ao carregar ausências: {e}")
  return pd.DataFrame(
      columns=["MOTORISTA", "TIPO_AUSENCIA", "DATA_INICIO", "DIAS", "OBSERVACAO"]
  )


def salvar_ausencias(df: pd.DataFrame):
  """Salva as ausências no arquivo CSV com codificação UTF-8."""
  try:
    garantir_diretorio()
    _salvar_csv_com_backup(df, ARQUIVO_AUSENCIAS)
  except Exception as e:
    print(f"Erro ao salvar ausências: {e}")


def carregar_desclassificacoes() -> pd.DataFrame:
  """Carrega as desclassificações com DATA_EVENTO para respeitar a competência 26-25."""
  colunas = ["MOTORISTA", "CRITERIO", "PONTOS", "TIPO_IMPACTO", "DATA_EVENTO", "OBSERVACAO"]
  if os.path.exists(ARQUIVO_DESCLASSIFICACOES):
    try:
      df = pd.read_csv(
          ARQUIVO_DESCLASSIFICACOES, dtype=str, encoding="utf-8-sig"
      )
      if "PONTOS" in df.columns:
        df["PONTOS"] = pd.to_numeric(df["PONTOS"], errors="coerce").fillna(1)
      else:
        df["PONTOS"] = 1
      if "DATA_EVENTO" not in df.columns:
        # Compatibilidade com lançamentos antigos: não atribuir uma data falsa.
        # Eles ficam marcados como legado e não entram em uma competência nova
        # até receberem uma data pelo administrador.
        df["DATA_EVENTO"] = ""
      if "OBSERVACAO" not in df.columns:
        df["OBSERVACAO"] = ""
      if "MOTORISTA" not in df.columns:
        df["MOTORISTA"] = ""
      if "CRITERIO" not in df.columns:
        df["CRITERIO"] = ""
      if "TIPO_IMPACTO" not in df.columns:
        df["TIPO_IMPACTO"] = "PONTOS"
      for c in colunas:
        if c not in df.columns:
          df[c] = ""
      # Critério 5 vale PONTOS (só do 6 ao 15 é desclassificatório): corrige lançamentos antigos
      num_crit = pd.to_numeric(df["CRITERIO"].astype(str).str.extract(r"^\s*(\d+)\s*-")[0], errors="coerce")
      m5 = num_crit.eq(5)
      if m5.any():
        df.loc[m5 & df["TIPO_IMPACTO"].astype(str).str.upper().eq("DESCLASSIFICADO"), "TIPO_IMPACTO"] = "PONTOS"
        df.loc[m5, "CRITERIO"] = df.loc[m5, "CRITERIO"].astype(str).str.replace(r"\s*\[DESCLASSIFICADO\]", " (1 Ponto/evento até 129)", regex=True)
      return df[colunas]
    except Exception as e:
      print(f"Erro ao carregar desclassificações: {e}")
  return pd.DataFrame(columns=colunas)


def salvar_desclassificacoes(df: pd.DataFrame):
  """Salva as desclassificações no arquivo CSV com codificação UTF-8."""
  try:
    garantir_diretorio()
    _salvar_csv_com_backup(df, ARQUIVO_DESCLASSIFICACOES)
  except Exception as e:
    print(f"Erro ao salvar desclassificações: {e}")


def normalizar_chave_categoria_customizada(motorista: str, placa: str = "") -> str:
  """Gera chave persistente para categoria manual por motorista + placa."""
  mot = DataUtils.normalizar_texto(motorista)
  plc = DataUtils.padronizar_placa(placa)
  return f"{mot}|||{plc}" if plc else mot


def carregar_categorias_customizadas() -> dict:
  """Carrega os mapeamentos manuais de categoria.

  Compatibilidade:
  - MOTORISTA_CHAVE = MOTORISTA|||PLACA: regra por motorista e placa.
  - MOTORISTA_CHAVE = MOTORISTA: regra antiga por motorista.
  """
  if os.path.exists(ARQUIVO_CATEGORIAS_CUSTOM):
    try:
      df = pd.read_csv(
          ARQUIVO_CATEGORIAS_CUSTOM, dtype=str, encoding="utf-8-sig"
      )
      if "MOTORISTA_CHAVE" in df.columns and "CATEGORIA_ESCOLHIDA" in df.columns:
        df = df.fillna("")
        return {
            str(k).strip().upper(): DataUtils.normalizar_texto(v)
            for k, v in zip(df["MOTORISTA_CHAVE"], df["CATEGORIA_ESCOLHIDA"])
            if str(k).strip() and str(v).strip()
        }
    except Exception as e:
      print(f"Erro ao carregar categorias customizadas: {e}")
  return {}


def salvar_categorias_customizadas(mapa: dict):
  """Salva as seleções manuais de categorias por motorista e placa."""
  try:
    garantir_diretorio()
    df = pd.DataFrame(
        [
            [str(k).strip().upper(), DataUtils.normalizar_texto(v)]
            for k, v in (mapa or {}).items()
            if str(k).strip() and str(v).strip()
        ],
        columns=["MOTORISTA_CHAVE", "CATEGORIA_ESCOLHIDA"],
    )
    _salvar_csv_com_backup(df, ARQUIVO_CATEGORIAS_CUSTOM)
  except Exception as e:
    print(f"Erro ao salvar categorias customizadas: {e}")



def carregar_categorias_vigencia() -> pd.DataFrame:
  cols = ["MOTORISTA_CHAVE", "CATEGORIA_ESCOLHIDA", "DATA_INICIO", "DATA_FIM"]
  if os.path.exists(ARQUIVO_CATEGORIAS_VIGENCIA):
    try:
      df = pd.read_csv(ARQUIVO_CATEGORIAS_VIGENCIA, dtype=str, encoding="utf-8-sig").fillna("")
      for c in cols:
        if c not in df.columns: df[c] = ""
      return df[cols]
    except Exception as e: print(f"Erro ao carregar vigências de categorias: {e}")
  legado = carregar_categorias_customizadas()
  if not legado: return pd.DataFrame(columns=cols)
  try: dt_ref = pd.Timestamp(datetime.fromtimestamp(os.path.getmtime(ARQUIVO_CATEGORIAS_CUSTOM))).normalize()
  except Exception: dt_ref = pd.Timestamp.now().normalize()
  if dt_ref.day >= 26:
    ini = dt_ref.replace(day=26); fim = (ini + pd.DateOffset(months=1)).replace(day=25)
  else:
    fim = dt_ref.replace(day=25); ini = (fim - pd.DateOffset(months=1)).replace(day=26)
  df = pd.DataFrame([{"MOTORISTA_CHAVE":str(k).strip().upper(),"CATEGORIA_ESCOLHIDA":DataUtils.normalizar_texto(v),"DATA_INICIO":ini.strftime("%d/%m/%Y"),"DATA_FIM":fim.strftime("%d/%m/%Y")} for k,v in legado.items() if str(k).strip() and str(v).strip()])
  try: _salvar_csv_com_backup(df, ARQUIVO_CATEGORIAS_VIGENCIA)
  except Exception as e: print(f"Erro ao criar arquivo de vigência de categorias: {e}")
  return df[cols] if not df.empty else pd.DataFrame(columns=cols)

def salvar_categorias_vigencia(df: pd.DataFrame):
  try:
    garantir_diretorio(); cols=["MOTORISTA_CHAVE","CATEGORIA_ESCOLHIDA","DATA_INICIO","DATA_FIM"]; out=df.copy()
    for c in cols:
      if c not in out.columns: out[c] = ""
    _salvar_csv_com_backup(out[cols].fillna(""), ARQUIVO_CATEGORIAS_VIGENCIA)
  except Exception as e: print(f"Erro ao salvar vigências de categorias: {e}")

def categorias_ativas_na_competencia(df_vig: pd.DataFrame, data_ini, data_fim) -> dict:
  if df_vig is None or df_vig.empty: return {}
  ini_c=pd.Timestamp(data_ini).normalize(); fim_c=pd.Timestamp(data_fim).normalize(); ativos={}
  for _,row in df_vig.iterrows():
    chave=str(row.get("MOTORISTA_CHAVE","")).strip().upper(); cat=DataUtils.normalizar_texto(row.get("CATEGORIA_ESCOLHIDA",""))
    if not chave or not cat: continue
    di=parse_data_filtro(row.get("DATA_INICIO","")); df=parse_data_filtro(row.get("DATA_FIM",""))
    if di is None: di=ini_c
    if df is None: df=fim_c
    di=pd.Timestamp(di).normalize(); df=pd.Timestamp(df).normalize()
    if di <= fim_c and df >= ini_c: ativos[chave]=cat
  return ativos

def carregar_frota_customizada() -> pd.DataFrame:
  if os.path.exists(ARQUIVO_FROTA_CUSTOM):
    try:
      df = pd.read_csv(ARQUIVO_FROTA_CUSTOM, dtype=str, encoding="utf-8-sig")
      if "CAVALO" in df.columns and "TIPO" in df.columns:
        return df
    except Exception as e:
      print(f"Erro ao carregar frota customizada: {e}")
  return pd.DataFrame(columns=["CAVALO", "TIPO"])


def salvar_frota_customizada(df: pd.DataFrame):
  try:
    garantir_diretorio()
    _salvar_csv_com_backup(df, ARQUIVO_FROTA_CUSTOM)
  except Exception as e:
    print(f"Erro ao salvar frota customizada: {e}")


def carregar_motoristas_customizados() -> pd.DataFrame:
  if os.path.exists(ARQUIVO_MOTORISTAS_CUSTOM):
    try:
      df = pd.read_csv(
          ARQUIVO_MOTORISTAS_CUSTOM, dtype=str, encoding="utf-8-sig"
      )
      if (
          "MOTORISTAS" in df.columns
          and "TIPO" in df.columns
          and "BASE" in df.columns
      ):
        return df
    except Exception as e:
      print(f"Erro ao carregar motoristas customizados: {e}")
  return pd.DataFrame(columns=["MOTORISTAS", "TIPO", "BASE"])


def salvar_motoristas_customizados(df: pd.DataFrame):
  try:
    garantir_diretorio()
    _salvar_csv_com_backup(df, ARQUIVO_MOTORISTAS_CUSTOM)
  except Exception as e:
    print(f"Erro ao salvar motoristas customizados: {e}")




# ================================================================
# MIGRAÇÃO ÚNICA DO CADASTRO LEGADO -> GESTÃO DE CADASTROS
# ================================================================
# A partir desta versão, a Pasta4 não é fonte de dados em runtime.
# O snapshot abaixo é somente uma fotografia do cadastro legado usada UMA VEZ
# para povoar o cadastro persistente da Gestão de Cadastros.
# Depois da primeira gravação, o aplicativo passa a trabalhar exclusivamente
# com motoristas_customizados.csv.
LEGACY_CADASTRO_SNAPSHOT = [{'MOTORISTAS': 'ADEILSON DE OLIVEIRA ANGELINO', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'AIRTON ANTONIO GONÇALVES', 'TIPO': 'BITRUCK', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'CLAUDINEI FRANCISCO FERREIRA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'CLAUDIO JOSE KREGENSKI', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'DANILO CASSIANO FERREIRA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'DIEISON APARECIDO DA CRUZ', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'DOUGLAS ENRIQUE DA SILVA LUIZ', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'EDILSON LEITE DE CAMARGO', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'EDINEI MARCOS CORDEIRO', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'EDISON VIEIRA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'EDSON RECOFKA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'EMERSON APARECIDO PEREIRA DA SILVA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'FABIANO CASTILHO CALEGARI', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'GEDIVALDO SOUZA LUZ ALVES', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'GILMAR LOPACINSKI', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'INACIO DOUTOR', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'JOAO PAULO LISNIOWSKI', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'JONAS GOGOLA DE ANDRADE', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'JOSIVAN DA SILVA OLIVEIRA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'JOSUE LOPES DE SENE', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'JULIANA COQUES PAZ', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'LEOMAR MOREIRA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'LIDIOMAR DA SILVA DE SOUZA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'MARCELO DA SILVA E SILVA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'MARCIO LEMOS MACHADO', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'NELSON SOBOTHE', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'NILSON APARECIDO SAMPAIO', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'NILSON RODRIGUES DE SOUZA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'NILTON DE JESUS RODRIGUES DE SOUZA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'ODAIR GONÇALVES MIRANDA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'PAULO DE MELO SILVA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'PEDRO VANDERLEI BRASILINO', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'RICARDO SERGIO DA SILVA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'RODRIGO DE SOUZA MACHADO', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'VALDECI CARVALHO DA SILVA JUNIOR', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'VALDECI FERREIRA DA SILVA JUNIOR', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'WANDERLEY LOPES SILVA', 'TIPO': 'CARRETA', 'BASE': 'ARAUCARIA'}, {'MOTORISTAS': 'FELIPE TELES DA CRUZ', 'TIPO': 'BITRUCK', 'BASE': 'CAMPO GRANDE'}, {'MOTORISTAS': 'RENATO RIEFF MARIN', 'TIPO': 'CARRETA', 'BASE': 'CAMPO GRANDE'}, {'MOTORISTAS': 'ELICAR JUSTINO', 'TIPO': 'TRUCK', 'BASE': 'CHAPECO'}, {'MOTORISTAS': 'ANTONIO CARLOS BRAMBILA', 'TIPO': 'BITRUCK', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'JHONATAN ALVES DOS SANTOS', 'TIPO': 'BITRUCK', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'LINCOLN FRANCEL PIMENTA', 'TIPO': 'BITRUCK', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'RODRIGO LORENTINO', 'TIPO': 'BITRUCK', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'APARECIDO DIAMARAES', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'APARECIDO JOEL SANT ANA', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'APARECIDO RODRIGUES DA SILVA', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'CARLOS ELIER PIEROLI', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'ELISANGELA APARECIDA GOMES COELHO', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'FELIPE COMAR DIAS', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'MAURILIO FERREIRA DAS NEVES', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'RODOLFO MOZELLI SPAGOLLA', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'VALBER JUNIOR COSTA', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'WESLEI RIBEIRO JACOMINI', 'TIPO': 'CARRETA', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'GILBERTO BEZERRA PINTO', 'TIPO': 'RODOTREM', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'JOSE CARLOS RODRIGUES', 'TIPO': 'RODOTREM', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'JOSE DOS SANTOS', 'TIPO': 'RODOTREM', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'NIVALMIR ANTUNES', 'TIPO': 'RODOTREM', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'REGINALDO MENDES OLIVEIRA', 'TIPO': 'RODOTREM', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'SERGIO APARECIDO GIRALDELLO', 'TIPO': 'RODOTREM', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'VILSON TOMACHAK', 'TIPO': 'RODOTREM', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'DENNER DOS SANTOS', 'TIPO': 'TRUCK', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'DIEGO FRANCISCO DE SOUZA', 'TIPO': 'TRUCK', 'BASE': 'CIANORTE'}, {'MOTORISTAS': 'ALEX DOUGLAS LOPES ALONSO', 'TIPO': 'RODOTREM', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'ANDERSON DE SOUZA SOARES GOMES', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'ANDERSON NUBIATO RODRIGUES DA SILVA', 'TIPO': 'RODOTREM', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'ANGELA MARIA GONÇALVES', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'ANTONIO ROBERTO BELTRAMINI', 'TIPO': 'CARRETA', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'CELSO RICARDO RODRIGUES', 'TIPO': 'RODOTREM', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'CRISTIAN FABIANO LUIZ DA SILVA', 'TIPO': 'TOCO', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'EDE WILSON RODRIGUES', 'TIPO': 'CARRETA', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'EDVALDO GONCALVES', 'TIPO': 'RODOTREM', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'FABIO CARLOS ARAUJO DO CARMO', 'TIPO': 'CARRETA', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'FERNANDO EMIDIO DE SOUZA LIMA', 'TIPO': 'TRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'GEDIELCIO CARVALHO COSTA', 'TIPO': 'TRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'GILMAR DA SILVA', 'TIPO': 'TRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'GILMAR FERREIRA NEVES', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'GUSTAVO ROBERTO PEREIRA', 'TIPO': 'CARRETA', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'JHONE GIMENES SANTOS', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'JOAO VITOR DOS SANTOS', 'TIPO': 'RODOTREM', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'JOSE NILSON MARTINS DE ARAUJO', 'TIPO': 'TRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'LEANDRO DE OLIVEIRA FERREIRA', 'TIPO': 'TRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'LUIS HENRIQUE SANTIAGO FIALHO', 'TIPO': 'FOLGUISTA', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'MICHEL ANTONIOLI', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'PAULO CESAR VICENTINI', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'TATIANE CAXIMIRO PEREIRA', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'VALDINEY FERREIRA PRIMO', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'WESLEY ZANETTI DE OLIVEIRA', 'TIPO': 'TRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'WILLIAM ANDRADE DE MOURA', 'TIPO': 'BITRUCK', 'BASE': 'GUARARAPES'}, {'MOTORISTAS': 'FRANCISCO DAS CHAGAS CORREA CRISPIM', 'TIPO': 'TRUCK', 'BASE': 'ITAJAI'}, {'MOTORISTAS': 'ROGERIO FRANÇA DOS SANTOS', 'TIPO': 'TRUCK', 'BASE': 'ITAJAI'}, {'MOTORISTAS': 'SILVANO DA SILVA FREITAS', 'TIPO': 'TRUCK', 'BASE': 'ITAJAI'}, {'MOTORISTAS': 'ANTONIO APARECIDO PEREIRA', 'TIPO': 'TRUCK', 'BASE': 'PAULINIA'}, {'MOTORISTAS': 'JOSE AUGUSTO DOS SANTOS', 'TIPO': 'TRUCK', 'BASE': 'PAULINIA'}, {'MOTORISTAS': 'RENATO PEREIRA FRANÇA', 'TIPO': 'RODOTREM', 'BASE': 'PAULINIA'}, {'MOTORISTAS': 'AGUINALDO DOS SANTOS TEIXEIRA', 'TIPO': 'RODO ENTREGA', 'BASE': 'SAO JOSE DOS CAMPOS'}, {'MOTORISTAS': 'KERLEI MIRANDA MARTINS', 'TIPO': 'TRUCK', 'BASE': 'SAO JOSE DOS CAMPOS'}, {'MOTORISTAS': 'TADEU JOSE CAETANO DE SOUZA', 'TIPO': 'TRUCK', 'BASE': 'SAO JOSE DOS CAMPOS'}, {'MOTORISTAS': 'RONAN ROMULO ANTUNES', 'TIPO': 'RODO ENTREGA', 'BASE': 'SAO JOSE DOS CAMPOS'}, {'MOTORISTAS': 'SIDNEI DE OLIVEIRA MARIANO', 'TIPO': 'CARRETA', 'BASE': 'SARANDI'}, {'MOTORISTAS': 'NIVALDO REIS MACHADO', 'TIPO': 'BITRUCK', 'BASE': 'UBERABA'}, {'MOTORISTAS': 'SIDNEY RODRIGUES FERREIRA', 'TIPO': 'BITRUCK', 'BASE': 'UBERABA'}, {'MOTORISTAS': 'WELLINGTON DE MELO BATISTA', 'TIPO': 'BITRUCK', 'BASE': 'UBERABA'}, {'MOTORISTAS': 'HIGOR GABRIEL OLIVEIRA BITU', 'TIPO': 'BITRUCK', 'BASE': 'UBERLANDIA'}, {'MOTORISTAS': 'JOSE DONIZETE FERREIRA GOMES', 'TIPO': 'BITRUCK', 'BASE': 'UBERLANDIA'}, {'MOTORISTAS': 'ANTONIO JOSE DE SOUZA MARTINS', 'TIPO': 'BITREM', 'BASE': 'VARZEA GRANDE'}, {'MOTORISTAS': 'JORGE SANTOS DA SILVA', 'TIPO': 'RODOTREM', 'BASE': 'VARZEA GRANDE'}, {'MOTORISTAS': 'MARCOS ROBERTO DOS SANTOS', 'TIPO': 'RODOTREM', 'BASE': 'VARZEA GRANDE'}, {'MOTORISTAS': 'OTAVIO ROSA FRANCO', 'TIPO': 'RODOTREM', 'BASE': 'VARZEA GRANDE'}]

# Alguns cadastros atuais foram apenas correções de nome de pessoas já existentes
# no cadastro legado. A chave canônica evita duplicar essas pessoas durante a migração.
ALIASES_MOTORISTAS_MIGRACAO = {
    "WANDERLEY LOPES DA SILVA": "WANDERLEY LOPES SILVA",
    "MARCOS ROBERTO DOS SANTOS ROSA": "MARCOS ROBERTO DOS SANTOS",
}

def _chave_migracao_motorista(nome: str) -> str:
    nome_n = DataUtils.normalizar_texto(nome)
    return ALIASES_MOTORISTAS_MIGRACAO.get(nome_n, nome_n)


def migrar_cadastro_legado_uma_vez() -> int:
    """Povoa o cadastro persistente com o snapshot legado e os cadastros atuais.

    Não lê Pasta4.xlsx. O snapshot está incorporado no código exclusivamente para
    permitir a transição única. Os dados já existentes na Gestão de Cadastros têm
    prioridade sobre nome/categoria/filial do legado.
    """
    try:
        atual = carregar_motoristas_customizados().copy()
        for c in ["MOTORISTAS", "TIPO", "BASE"]:
            if c not in atual.columns:
                atual[c] = ""
        atual = atual[["MOTORISTAS", "TIPO", "BASE"]].copy()
        atual["MOTORISTAS"] = atual["MOTORISTAS"].apply(DataUtils.normalizar_texto)
        atual["TIPO"] = atual["TIPO"].apply(DataUtils.normalizar_texto).replace({"TOCO":"TRUCK"})
        atual["BASE"] = atual["BASE"].apply(DataUtils.normalizar_texto)
        atual = atual[atual["MOTORISTAS"] != ""].copy()

        # Snapshot legado; não depende do arquivo Pasta4.
        legado = pd.DataFrame(LEGACY_CADASTRO_SNAPSHOT, columns=["MOTORISTAS", "TIPO", "BASE"])
        legado["MOTORISTAS"] = legado["MOTORISTAS"].apply(DataUtils.normalizar_texto)
        legado["TIPO"] = legado["TIPO"].apply(DataUtils.normalizar_texto).replace({"TOCO":"TRUCK"})
        legado["BASE"] = legado["BASE"].apply(DataUtils.normalizar_texto)

        # Cadastro legado primeiro.
        mesclado = {}
        for _, r in legado.iterrows():
            chave = _chave_migracao_motorista(r["MOTORISTAS"])
            if chave:
                mesclado[chave] = {
                    "MOTORISTAS": r["MOTORISTAS"],
                    "TIPO": r["TIPO"],
                    "BASE": r["BASE"],
                }

        # Cadastro atual tem prioridade e também pode corrigir o nome do legado.
        for _, r in atual.iterrows():
            chave = _chave_migracao_motorista(r["MOTORISTAS"])
            if chave:
                mesclado[chave] = {
                    "MOTORISTAS": r["MOTORISTAS"],
                    "TIPO": r["TIPO"],
                    "BASE": r["BASE"],
                }

        final = pd.DataFrame(list(mesclado.values()), columns=["MOTORISTAS","TIPO","BASE"])
        final = final.sort_values("MOTORISTAS", kind="stable").reset_index(drop=True)

        antes = len(atual)
        # Faz a migração quando ainda não há o conjunto completo do cadastro persistente.
        # Depois que chegar ao conjunto consolidado, reexecutar é idempotente.
        if len(final) > antes or antes < len(LEGACY_CADASTRO_SNAPSHOT):
            salvar_motoristas_customizados(final)
            return len(final)
        return antes
    except Exception as e:
        print(f"Erro na migração inicial do cadastro: {e}")
        return len(carregar_motoristas_customizados())


def _carregar_eventos_pilar(caminho: str) -> pd.DataFrame:
    colunas = ["MOTORISTA", "CATEGORIA", "DATA_EVENTO", "EVENTOS", "OBSERVACAO"]
    if os.path.exists(caminho):
        try:
            df = pd.read_csv(caminho, dtype=str, encoding="utf-8-sig")
            for c in colunas:
                if c not in df.columns:
                    df[c] = ""
            df = df[colunas].copy()
            df["EVENTOS"] = pd.to_numeric(df["EVENTOS"], errors="coerce").fillna(0).astype(int)
            return df
        except Exception as e:
            print(f"Erro ao carregar eventos {caminho}: {e}")
    return pd.DataFrame(columns=colunas)

def _salvar_eventos_pilar(df: pd.DataFrame, caminho: str):
    try:
        garantir_diretorio()
        _salvar_csv_com_backup(df, caminho)
    except Exception as e:
        print(f"Erro ao salvar eventos {caminho}: {e}")

def carregar_excesso_velocidade() -> pd.DataFrame:
    return _carregar_eventos_pilar(ARQUIVO_EXCESSO_VELOCIDADE)

def salvar_excesso_velocidade(df: pd.DataFrame):
    _salvar_eventos_pilar(df, ARQUIVO_EXCESSO_VELOCIDADE)

def carregar_controle_jornada() -> pd.DataFrame:
    return _carregar_eventos_pilar(ARQUIVO_CONTROLE_JORNADA)

def salvar_controle_jornada(df: pd.DataFrame):
    _salvar_eventos_pilar(df, ARQUIVO_CONTROLE_JORNADA)

def normalizar_categoria_evento(categoria: str) -> str:
    c = DataUtils.normalizar_texto(categoria)
    if "BITRUCK" in c: return "BITRUCK"
    if "CARRETA" in c: return "CARRETA"
    if "BITREM" in c: return "BITREM"
    if "RODOTREM" in c: return "RODOTREM"
    if "RODOENTREGA" in c or "RODO ENTREGA" in c: return "RODOENTREGA"
    if "TRUCK" in c: return "TRUCK"
    return c

def valor_ponto_categoria(categoria: str) -> float:
    return float(VALOR_PONTO_POR_CATEGORIA.get(normalizar_categoria_evento(categoria), 0.0))

def aplicar_descontos_eventos(df_resumo: pd.DataFrame, df_excesso: pd.DataFrame, df_jornada: pd.DataFrame) -> pd.DataFrame:
    res = df_resumo.copy()
    if res.empty:
        return res
    for c in ["EVENTOS_EXCESSO_VELOCIDADE","DESCONTO_EXCESSO_VELOCIDADE","EVENTOS_CONTROLE_JORNADA","DESCONTO_CONTROLE_JORNADA"]:
        res[c] = 0.0 if c.startswith("DESCONTO") else 0

    # Fonte oficial da categoria para os eventos: resultado do cálculo do motorista.
    # Isso evita VALOR/EVENTO = R$ 0,00 quando o extrato automático não traz categoria.
    mapa_categoria = {}
    if "MOTORISTA" in res.columns and "CATEGORIA" in res.columns:
        for _, rr in res[["MOTORISTA", "CATEGORIA"]].dropna(subset=["MOTORISTA"]).iterrows():
            chave = DataUtils.normalizar_texto(rr["MOTORISTA"])
            categoria = DataUtils.normalizar_texto(rr["CATEGORIA"])
            if chave and categoria:
                mapa_categoria[chave] = categoria

    for df, prefix in [(df_excesso, "EXCESSO"), (df_jornada, "JORNADA")]:
        if df is None or df.empty:
            continue
        tmp = df.copy()
        tmp["MOTORISTA_N"] = tmp["MOTORISTA"].apply(DataUtils.normalizar_texto)
        tmp["EVENTOS"] = pd.to_numeric(tmp["EVENTOS"], errors="coerce").fillna(0)
        if "CATEGORIA" not in tmp.columns:
            tmp["CATEGORIA"] = ""
        tmp["CATEGORIA"] = tmp.apply(
            lambda r: r["CATEGORIA"] if DataUtils.normalizar_texto(r.get("CATEGORIA", ""))
            else mapa_categoria.get(r["MOTORISTA_N"], ""),
            axis=1,
        )
        tmp["VALOR_PONTO"] = tmp["CATEGORIA"].apply(valor_ponto_categoria)
        tmp["DESCONTO"] = tmp["EVENTOS"] * tmp["VALOR_PONTO"]
        agg = tmp.groupby("MOTORISTA_N").agg(EVENTOS=("EVENTOS","sum"), DESCONTO=("DESCONTO","sum"))
        for idx in res.index:
            m = DataUtils.normalizar_texto(res.at[idx,"MOTORISTA"])
            if m in agg.index:
                if prefix=="EXCESSO":
                    res.at[idx,"EVENTOS_EXCESSO_VELOCIDADE"] = int(agg.at[m,"EVENTOS"])
                    res.at[idx,"DESCONTO_EXCESSO_VELOCIDADE"] = float(agg.at[m,"DESCONTO"])
                else:
                    res.at[idx,"EVENTOS_CONTROLE_JORNADA"] = int(agg.at[m,"EVENTOS"])
                    res.at[idx,"DESCONTO_CONTROLE_JORNADA"] = float(agg.at[m,"DESCONTO"])
    for idx in res.index:
        ex_n = int(res.at[idx,"EVENTOS_EXCESSO_VELOCIDADE"])
        ex_d = float(res.at[idx,"DESCONTO_EXCESSO_VELOCIDADE"])
        jo_d = float(res.at[idx,"DESCONTO_CONTROLE_JORNADA"])
        premio = float(res.at[idx,"PREMIO"])
        if ex_n > 30:
            res.at[idx,"PREMIO"] = 0.0
            res.at[idx,"STATUS_PREMIO"] = "DESCLASSIFICADO"
            res.at[idx,"MOTIVO_DESCLASSIFICACAO"] = f"Excesso de velocidade: {ex_n} eventos (>30) - prêmio perdido integralmente"
        else:
            novo = max(0.0, premio - ex_d - jo_d)
            res.at[idx,"PREMIO"] = novo
            partes=[]
            if ex_n: partes.append(f"Excesso de velocidade: -R$ {ex_d:.2f} ({ex_n} eventos)")
            jo_n=int(res.at[idx,"EVENTOS_CONTROLE_JORNADA"])
            if jo_n: partes.append(f"Controle de jornada: -R$ {jo_d:.2f} ({jo_n} eventos)")
            if partes:
                base=str(res.at[idx,"MOTIVO_DESCLASSIFICACAO"])
                if base=="Elegível / Em conformidade": base=""
                res.at[idx,"MOTIVO_DESCLASSIFICACAO"]=" | ".join([x for x in [base,*partes] if x])
    return res

def recalcular_saida_dashboard(current_tuple, df_excesso, df_jornada):
    vals=list(current_tuple)
    res_f=aplicar_descontos_eventos(vals[-1], df_excesso, df_jornada)
    premio=float(res_f["PREMIO"].sum()) if not res_f.empty else 0.0
    vals[0]=f"R$ {premio:,.2f}".replace(",","X").replace(".",",").replace("X",".")
    rv=res_f.copy()
    if not rv.empty and "PREMIO" in rv.columns:
        rv["PREMIO"]=rv["PREMIO"].map(lambda x:f"R$ {float(x):,.2f}".replace(",","X").replace(".",",").replace("X","."))
    vals[6]=rv
    vals[7]=gerar_tabela_rh(res_f)
    vals[-1]=res_f
    return tuple(vals)

def carregar_inativos() -> dict:
  """Carrega as placas e motoristas marcados como INATIVOS do arquivo CSV."""
  if os.path.exists(ARQUIVO_INATIVOS):
    try:
      df = pd.read_csv(ARQUIVO_INATIVOS, dtype=str, encoding="utf-8-sig")
      if "DATA_INATIVACAO" not in df.columns:
        df["DATA_INATIVACAO"] = ""

      df_mot = df[df["TIPO"] == "MOTORISTA"].dropna(subset=["VALOR"])
      df_placa = df[df["TIPO"] == "PLACA"].dropna(subset=["VALOR"])

      mots = dict(zip(df_mot["VALOR"], df_mot["DATA_INATIVACAO"].fillna("")))
      placas = dict(
          zip(df_placa["VALOR"], df_placa["DATA_INATIVACAO"].fillna(""))
      )
      return {"MOTORISTA": mots, "PLACA": placas}
    except Exception as e:
      print(f"Erro ao carregar inativos: {e}")
  return {"MOTORISTA": {}, "PLACA": {}}


def carregar_datas_motoristas() -> dict:
  """Carrega datas de contratação dos motoristas."""
  if os.path.exists(ARQUIVO_DATAS_MOTORISTAS):
    try:
      df = pd.read_csv(ARQUIVO_DATAS_MOTORISTAS, dtype=str, encoding="utf-8-sig")
      if "MOTORISTA" in df.columns and "DATA_CONTRATACAO" in df.columns:
        return {
            DataUtils.normalizar_texto(m): str(d or "").strip()
            for m, d in zip(df["MOTORISTA"], df["DATA_CONTRATACAO"])
            if str(m).strip()
        }
    except Exception as e:
      print(f"Erro ao carregar datas de motoristas: {e}")
  return {}


def salvar_data_contratacao_motorista(motorista: str, data_contratacao: str):
  """Salva/atualiza a data de contratação de um motorista."""
  garantir_diretorio()
  motorista = DataUtils.normalizar_texto(motorista)
  data_contratacao = str(data_contratacao or "").strip()
  df = pd.DataFrame(columns=["MOTORISTA", "DATA_CONTRATACAO"])
  if os.path.exists(ARQUIVO_DATAS_MOTORISTAS):
    try:
      df = pd.read_csv(ARQUIVO_DATAS_MOTORISTAS, dtype=str, encoding="utf-8-sig")
      for c in ["MOTORISTA", "DATA_CONTRATACAO"]:
        if c not in df.columns:
          df[c] = ""
      df = df[["MOTORISTA", "DATA_CONTRATACAO"]].copy()
    except Exception:
      df = pd.DataFrame(columns=["MOTORISTA", "DATA_CONTRATACAO"])

  df["MOTORISTA"] = df["MOTORISTA"].apply(DataUtils.normalizar_texto)
  mask = df["MOTORISTA"] == motorista
  if mask.any():
    df.loc[mask, "DATA_CONTRATACAO"] = data_contratacao
  else:
    df = pd.concat([df, pd.DataFrame([{
        "MOTORISTA": motorista,
        "DATA_CONTRATACAO": data_contratacao,
    }])], ignore_index=True)
  _salvar_csv_com_backup(df, ARQUIVO_DATAS_MOTORISTAS)


def carregar_codigos_funcionais() -> dict:
  """Carrega os códigos funcionais persistidos por motorista."""
  if os.path.exists(ARQUIVO_CODIGOS_FUNCIONAIS):
    try:
      df = pd.read_csv(ARQUIVO_CODIGOS_FUNCIONAIS, dtype=str, encoding="utf-8-sig")
      if "MOTORISTA" in df.columns and "CODIGO_FUNCIONAL" in df.columns:
        return {
            DataUtils.normalizar_texto(m): str(c or "").strip()
            for m, c in zip(df["MOTORISTA"], df["CODIGO_FUNCIONAL"])
            if str(m).strip()
        }
    except Exception as e:
      print(f"Erro ao carregar códigos funcionais: {e}")
  return {}


def salvar_codigo_funcional_motorista(motorista: str, codigo: str):
  """Salva/atualiza o código funcional de um motorista."""
  garantir_diretorio()
  motorista = DataUtils.normalizar_texto(motorista)
  codigo = str(codigo or "").strip()
  df = pd.DataFrame(columns=["MOTORISTA", "CODIGO_FUNCIONAL"])
  if os.path.exists(ARQUIVO_CODIGOS_FUNCIONAIS):
    try:
      df = pd.read_csv(ARQUIVO_CODIGOS_FUNCIONAIS, dtype=str, encoding="utf-8-sig")
      for c in ["MOTORISTA", "CODIGO_FUNCIONAL"]:
        if c not in df.columns:
          df[c] = ""
      df = df[["MOTORISTA", "CODIGO_FUNCIONAL"]].copy()
    except Exception:
      df = pd.DataFrame(columns=["MOTORISTA", "CODIGO_FUNCIONAL"])

  df["MOTORISTA"] = df["MOTORISTA"].apply(DataUtils.normalizar_texto)
  mask = df["MOTORISTA"] == motorista
  if mask.any():
    df.loc[mask, "CODIGO_FUNCIONAL"] = codigo
  else:
    df = pd.concat([df, pd.DataFrame([{
        "MOTORISTA": motorista,
        "CODIGO_FUNCIONAL": codigo,
    }])], ignore_index=True)
  _salvar_csv_com_backup(df, ARQUIVO_CODIGOS_FUNCIONAIS)


def atualizar_data_inativacao_motorista(motorista: str, data_inativacao: str):
  """Atualiza a data de inativação sem alterar o status."""
  motorista = DataUtils.normalizar_texto(motorista)
  garantir_diretorio()
  df = pd.DataFrame(columns=["TIPO", "VALOR", "DATA_INATIVACAO"])
  if os.path.exists(ARQUIVO_INATIVOS):
    try:
      df = pd.read_csv(ARQUIVO_INATIVOS, dtype=str, encoding="utf-8-sig")
    except Exception:
      pass
  for c in ["TIPO", "VALOR", "DATA_INATIVACAO"]:
    if c not in df.columns:
      df[c] = ""
  mask = (df["TIPO"] == "MOTORISTA") & (df["VALOR"] == motorista)
  if mask.any():
    df.loc[mask, "DATA_INATIVACAO"] = str(data_inativacao or "").strip()
    _salvar_csv_com_backup(df, ARQUIVO_INATIVOS)


def alternar_inativo(tipo: str, valor: str, inativar: bool = True, data_inativacao: str = ""):
  """Grava ou remove o motorista/placa do arquivo de inativos."""
  garantir_diretorio()
  if tipo == "MOTORISTA":
    valor = DataUtils.normalizar_texto(valor)
  else:
    valor = DataUtils.padronizar_placa(valor)

  df = pd.DataFrame(columns=["TIPO", "VALOR", "DATA_INATIVACAO"])
  if os.path.exists(ARQUIVO_INATIVOS):
    try:
      df = pd.read_csv(ARQUIVO_INATIVOS, dtype=str, encoding="utf-8-sig")
      if "DATA_INATIVACAO" not in df.columns:
        df["DATA_INATIVACAO"] = ""
    except Exception:
      pass

  mask = (df["TIPO"] == tipo) & (df["VALOR"] == valor)
  if inativar:
    if not mask.any():
      data_atual = str(data_inativacao or "").strip() or datetime.now().strftime("%d/%m/%Y")
      novo_reg = pd.DataFrame(
          [{"TIPO": tipo, "VALOR": valor, "DATA_INATIVACAO": data_atual}]
      )
      df = pd.concat([df, novo_reg], ignore_index=True)
  else:
    df = df[~mask]

  try:
    _salvar_csv_com_backup(df, ARQUIVO_INATIVOS)
  except Exception as e:
    print(f"Erro ao salvar inativos: {e}")


@dataclass
class AppConfig:
  CAMINHO_PRECOS: str = "Pasta2.xlsx"
  CAMINHO_FROTA: str = "frota.xlsx"
  CAMINHO_ABASTECIMENTOS: str = "uah_abastecimentos_3.xlsx"

  def _resolver_caminho_real(self, nome_arquivo: str) -> str:
    if os.path.isfile(nome_arquivo):
      return nome_arquivo

    if os.path.exists("."):
      for arquivo_real in os.listdir("."):
        if arquivo_real.lower() == nome_arquivo.lower():
          return arquivo_real
    return nome_arquivo

  def criar_arquivos_teste_se_ausentes(self):
    if not os.path.isfile(self.CAMINHO_PRECOS):
      df_p = pd.DataFrame({
          "TIPO": ["TRUCK", "BITRUCK", "BITRUCK UBERABA", "CARRETA"],
          "MEDIA": [2.5, 2.2, 2.1, 1.8],
          "PREMIO": [500.0, 600.0, 650.0, 700.0],
      })
      df_p.to_excel(self.CAMINHO_PRECOS, index=False)

    if not os.path.isfile(self.CAMINHO_FROTA):
      df_f = pd.DataFrame({
          "CAVALO": [
              "ABC1234",
              "DEF5678",
              "GHI9012",
              "WES0001",
              "WES0002",
              "WES0003",
              "WES0004",
          ],
          "TIPO": [
              "TRUCK",
              "BITRUCK",
              "CARRETA",
              "TRUCK",
              "BITRUCK",
              "CARRETA",
              "BITRUCK UBERABA",
          ],
      })
      df_f.to_excel(self.CAMINHO_FROTA, index=False)

    # A base fictícia de abastecimentos só é criada quando não existe
    # absolutamente nenhuma fonte real (legado, mensal ou histórico).
    if (not os.path.isfile(self.CAMINHO_ABASTECIMENTOS)
        and not _listar_arquivos_abastecimentos_mensais()
        and not any(name.startswith("historico_abastecimentos_") and name.endswith(".csv")
                    for name in os.listdir(DATA_DIR if DATA_DIR and DATA_DIR != "." else "."))):
          if not os.path.isfile(self.CAMINHO_ABASTECIMENTOS):
            df_a = pd.DataFrame({
                "DATA": [
                    "01/08/2026",
                    "05/08/2026",
                    "10/08/2026",
                    "15/08/2026",
                    "01/08/2026",
                    "05/08/2026",
                    "10/08/2026",
                    "15/08/2026",
                ],
                "PLACA": [
                    "ABC1234",
                    "ABC1234",
                    "DEF5678",
                    "DEF5678",
                    "WES0001",
                    "WES0002",
                    "WES0003",
                    "WES0004",
                ],
                "MOTORISTA": [
                    "JOAO SILVA",
                    "JOAO SILVA",
                    "MARIA SOUZA",
                    "MARIA SOUZA",
                    "WESLEI",
                    "WESLEI",
                    "WESLEI",
                    "WESLEI",
                ],
                "KM": [1000, 1500, 2000, 2600, 100, 500, 1000, 1600],
                "QTDE": [200, 180, 280, 270, 50, 100, 150, 200],
                "VALOR": [
                    1200.0,
                    1080.0,
                    1680.0,
                    1620.0,
                    300.0,
                    600.0,
                    900.0,
                    1200.0,
                ],
            })
            df_a.to_excel(self.CAMINHO_ABASTECIMENTOS, index=False)

  def verificar_arquivos(self):
    self.criar_arquivos_teste_se_ausentes()
    self.CAMINHO_PRECOS = self._resolver_caminho_real(self.CAMINHO_PRECOS)
    self.CAMINHO_FROTA = self._resolver_caminho_real(self.CAMINHO_FROTA)
    # O abastecimento pode vir do legado ou, preferencialmente, dos arquivos
    # mensais abastecimentos_MMYYYY.xlsx. Não exigimos o legado quando já existe
    # qualquer arquivo mensal ou histórico interno.
    if os.path.isfile(self.CAMINHO_ABASTECIMENTOS):
      self.CAMINHO_ABASTECIMENTOS = self._resolver_caminho_real(self.CAMINHO_ABASTECIMENTOS)


# ================================================================
# UTILITÁRIOS E TRATAMENTO DE TEXTO / PLACAS / DATAS
# ================================================================
class DataUtils:

  NUMERO_PARA_LETRA = {
      "0": "A",
      "1": "B",
      "2": "C",
      "3": "D",
      "4": "E",
      "5": "F",
      "6": "G",
      "7": "H",
      "8": "I",
      "9": "J",
  }
  LETRA_PARA_NUMERO = {v: k for k, v in NUMERO_PARA_LETRA.items()}

  @staticmethod
  def normalizar_texto(valor) -> str:
    if pd.isna(valor):
      return ""
    texto = str(valor).strip().upper()
    texto = (
        unicodedata.normalize("NFKD", texto)
        .encode("ASCII", "ignore")
        .decode("ASCII")
    )
    return re.sub(r"\s+", " ", texto)

  @staticmethod
  def padronizar_placa(valor) -> str:
    if pd.isna(valor):
      return ""
    return re.sub(r"[^A-Z0-9]", "", str(valor).upper().strip())

  @classmethod
  def coluna_canonica(cls, nome: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", cls.normalizar_texto(nome))

  @classmethod
  def encontrar_coluna(cls, df: pd.DataFrame, alternativas: list) -> Optional[str]:
    mapa = {cls.coluna_canonica(col): col for col in df.columns}
    for alt in alternativas:
      chave = cls.coluna_canonica(alt)
      if chave in mapa:
        return mapa[chave]
    return None

  @staticmethod
  def converter_data(valor):
    if pd.isna(valor):
      return pd.NaT

    if isinstance(valor, (pd.Timestamp, datetime, np.datetime64)):
      try:
        return pd.Timestamp(valor).normalize()
      except Exception:
        return pd.NaT

    if isinstance(valor, (int, float, np.integer, np.floating)):
      try:
        if float(valor) > 20000:
          return pd.to_datetime(
              float(valor), unit="D", origin="1899-12-30", errors="coerce"
          ).normalize()
      except Exception:
        pass

    texto = str(valor).strip()
    if not texto:
      return pd.NaT

    try:
      if re.fullmatch(r"\d{2}/\d{2}/\d{4}(?:\s+.*)?", texto):
        return pd.to_datetime(
            texto[:10], format="%d/%m/%Y", errors="coerce"
        ).normalize()
      if re.fullmatch(r"\d{4}-\d{2}-\d{2}(?:.*)?", texto):
        return pd.to_datetime(
            texto[:10], format="%Y-%m-%d", errors="coerce"
        ).normalize()
      if re.fullmatch(r"\d{8}", texto[:8]):
        return pd.Timestamp(
            year=int(texto[:4]), month=int(texto[4:6]), day=int(texto[6:8])
        )
      return pd.NaT
    except Exception:
      return pd.NaT

  @staticmethod
  def converter_numero(valor) -> float:
    if pd.isna(valor):
      return np.nan
    if isinstance(valor, (int, float, np.integer, np.floating)):
      return float(valor)
    texto = str(valor).strip().replace("R$", "").replace(" ", "")
    if not texto:
      return np.nan
    if "." in texto and "," in texto:
      texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
      texto = texto.replace(",", ".")
    try:
      return float(texto)
    except ValueError:
      return np.nan

  @classmethod
  def placa_equivalente_mercosul(cls, placa: str) -> Optional[str]:
    placa = cls.padronizar_placa(placa)
    if len(placa) != 7:
      return None
    char = placa[4]
    if char in cls.NUMERO_PARA_LETRA:
      novo = cls.NUMERO_PARA_LETRA[char]
    elif char in cls.LETRA_PARA_NUMERO:
      novo = cls.LETRA_PARA_NUMERO[char]
    else:
      return None
    return placa[:4] + novo + placa[5:]


def parse_data_filtro(val) -> Optional[pd.Timestamp]:
  if val is None:
    return None
  try:
    if pd.isna(val):
      return None
  except Exception:
    pass

  if isinstance(val, (pd.Timestamp, datetime, np.datetime64)):
    try:
      return pd.Timestamp(val).normalize()
    except Exception:
      return None

  if isinstance(val, (int, float, np.integer, np.floating)):
    try:
      n = float(val)
      if n > 20000:
        return pd.to_datetime(
            n, unit="D", origin="1899-12-30", errors="coerce"
        ).normalize()
    except Exception:
      return None

  texto = str(val).strip()
  if not texto:
    return None

  try:
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})", texto)
    if m:
      return pd.Timestamp(
          year=int(m.group(3)), month=int(m.group(2)), day=int(m.group(1))
      )

    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", texto)
    if m:
      return pd.Timestamp(
          year=int(m.group(1)), month=int(m.group(2)), day=int(m.group(3))
      )

    if re.fullmatch(r"\d{8}", texto[:8]):
      return pd.Timestamp(
          year=int(texto[:4]), month=int(texto[4:6]), day=int(texto[6:8])
      )
    return pd.NaT
  except Exception:
    return None


def _parse_datetime_flex(valor) -> pd.Timestamp:
  """Converte datas/horas, inclusive serial do Excel, preservando o horário."""
  if valor is None:
    return pd.NaT
  try:
    if pd.isna(valor):
      return pd.NaT
  except Exception:
    pass

  if isinstance(valor, (pd.Timestamp, datetime, np.datetime64)):
    try:
      return pd.Timestamp(valor)
    except Exception:
      return pd.NaT

  if isinstance(valor, (int, float, np.integer, np.floating)):
    try:
      n = float(valor)
      if n > 20000:
        return pd.to_datetime(n, unit="D", origin="1899-12-30", errors="coerce")
      if 0 <= n < 1:
        return pd.Timestamp("1899-12-30") + pd.to_timedelta(n, unit="D")
    except Exception:
      return pd.NaT

  texto = str(valor).strip()
  if not texto:
    return pd.NaT
  try:
    dt = pd.to_datetime(texto, dayfirst=True, errors="coerce")
    if pd.notna(dt):
      return pd.Timestamp(dt)
  except Exception:
    pass
  return pd.NaT


def criar_data_filtro(valor) -> pd.Timestamp:
  parsed = parse_data_filtro(valor)
  return parsed if parsed is not None else pd.NaT


def calcular_dias_ausencia(data_inicio, data_fim):
  """Calcula dias corridos inclusivos entre a data inicial e final."""
  dt_ini = parse_data_filtro(data_inicio)
  dt_fim = parse_data_filtro(data_fim)
  if dt_ini is None or dt_fim is None:
    return 0
  if pd.isna(dt_ini) or pd.isna(dt_fim) or pd.Timestamp(dt_fim) < pd.Timestamp(dt_ini):
    return 0
  return int((pd.Timestamp(dt_fim) - pd.Timestamp(dt_ini)).days + 1)


# ================================================================
# LEITURA DE PLANILHAS
# ================================================================
class DataLoader:

  def __init__(self, config: AppConfig):
    self.config = config

  def carregar_precos(self) -> pd.DataFrame:
    df = pd.read_excel(self.config.CAMINHO_PRECOS, sheet_name=0)

    col_tipo = DataUtils.encontrar_coluna(
        df, ["TIPO", "TIPO VEICULO", "TIPO DE VEICULO", "CATEGORIA"]
    )
    col_media = DataUtils.encontrar_coluna(
        df, ["MEDIA", "MÉDIA", "MEDIA KM/L", "MÉDIA KM/L"]
    )
    col_premio = DataUtils.encontrar_coluna(
        df,
        [
            "TOTAL",
            "PREMIO",
            "PRÊMIO",
            "VALOR",
            "PREMIAÇÃO",
            "PREMIACAO",
            "VALOR PREMIO",
            "BONUS",
            "R$",
        ],
    )

    if None in (col_tipo, col_media, col_premio):
      for i in range(min(len(df), 10)):
        vals = [str(x).strip().upper() for x in df.iloc[i].tolist()]
        if any("TIPO" in v or "CATEGORIA" in v for v in vals) and any(
            "MEDIA" in v for v in vals
        ):
          df.columns = [DataUtils.normalizar_texto(c) for c in df.iloc[i]]
          df = df.iloc[i + 1 :].reset_index(drop=True)
          col_tipo = DataUtils.encontrar_coluna(
              df, ["TIPO", "TIPO VEICULO", "TIPO DE VEICULO", "CATEGORIA"]
          )
          col_media = DataUtils.encontrar_coluna(df, ["MEDIA", "MÉDIA"])
          col_premio = DataUtils.encontrar_coluna(
              df,
              [
                  "TOTAL",
                  "PREMIO",
                  "PRÊMIO",
                  "VALOR",
                  "PREMIAÇÃO",
                  "BONUS",
                  "R$",
              ],
          )
          break

    if None in (col_tipo, col_media, col_premio) and df.shape[1] >= 3:
      df.columns = [
          "TIPO",
          "MEDIA",
          "PREMIO",
      ] + list(df.columns[3:])
      col_tipo, col_media, col_premio = "TIPO", "MEDIA", "PREMIO"

    resultado = pd.DataFrame({
        "TIPO": df[col_tipo].apply(DataUtils.normalizar_texto),
        "MEDIA": df[col_media].apply(DataUtils.converter_numero),
        "PREMIO": df[col_premio].apply(DataUtils.converter_numero),
    }).dropna(subset=["MEDIA", "PREMIO"])

    resultado["TIPO"] = resultado["TIPO"].replace({"TOCO": "TRUCK"})
    return resultado[resultado["TIPO"] != ""].reset_index(drop=True)

  def carregar_frota(self) -> Tuple[pd.DataFrame, dict]:
    df_excel = pd.read_excel(self.config.CAMINHO_FROTA, sheet_name=0)
    col_placa = DataUtils.encontrar_coluna(
        df_excel, ["CAVALO", "PLACA", "PLACA CAVALO", "PLACA DO CAVALO"]
    )
    col_tipo = DataUtils.encontrar_coluna(
        df_excel, ["TIPO", "TIPO VEICULO", "TIPO DE VEICULO", "CATEGORIA"]
    )

    df_base = pd.DataFrame({
        "CAVALO": df_excel[col_placa].apply(DataUtils.padronizar_placa),
        "TIPO": df_excel[col_tipo].apply(DataUtils.normalizar_texto),
    })

    df_custom = carregar_frota_customizada()
    if not df_custom.empty:
      df_custom["CAVALO"] = df_custom["CAVALO"].apply(
          DataUtils.padronizar_placa
      )
      df_custom["TIPO"] = df_custom["TIPO"].apply(DataUtils.normalizar_texto)
      df_base = pd.concat([df_base, df_custom], ignore_index=True)

    resultado = pd.DataFrame({
        "PLACA_PADRONIZADA": df_base["CAVALO"],
        "TIPO": df_base["TIPO"],
    })
    resultado = resultado[resultado["PLACA_PADRONIZADA"] != ""].copy()
    resultado["TIPO"] = resultado["TIPO"].replace({"TOCO": "TRUCK"})
    resultado = resultado.drop_duplicates("PLACA_PADRONIZADA", keep="last")

    inativos_dict = carregar_inativos().get("PLACA", {})
    resultado["STATUS"] = resultado["PLACA_PADRONIZADA"].apply(
        lambda x: "INATIVO" if x in inativos_dict else "ATIVO"
    )
    resultado["DATA_INATIVACAO"] = resultado["PLACA_PADRONIZADA"].apply(
        lambda x: inativos_dict.get(x, "")
    )

    mapa = dict(zip(resultado["PLACA_PADRONIZADA"], resultado["TIPO"]))
    return resultado, mapa

  def carregar_cadastro_motoristas(self) -> pd.DataFrame:
    """
    Cadastro oficial dos motoristas: a fonte única é a Gestão de Cadastros.

    A partir desta versão, o antigo arquivo-base de motoristas não participa mais
    do carregamento, cálculo, filtros ou relatório RH. O cadastro persistente é o arquivo
    interno ARQUIVO_MOTORISTAS_CUSTOM, alimentado pela tela Gestão de Cadastros.
    """
    df_custom = carregar_motoristas_customizados().copy()

    if df_custom.empty:
      return pd.DataFrame(
          columns=[
              "MOTORISTA_CADASTRO",
              "TIPO_CADASTRO",
              "BASE_CADASTRO",
              "EH_FOLGUISTA",
              "CODIGO_FUNCIONAL",
              "DATA_CONTRATACAO",
              "STATUS",
              "DATA_INATIVACAO",
          ]
      )

    # Garante estrutura mínima do cadastro persistente.
    for c in ["MOTORISTAS", "TIPO", "BASE"]:
      if c not in df_custom.columns:
        df_custom[c] = ""

    cadastro = pd.DataFrame({
        "MOTORISTA_CADASTRO": df_custom["MOTORISTAS"].apply(DataUtils.normalizar_texto),
        "TIPO_CADASTRO": df_custom["TIPO"].apply(DataUtils.normalizar_texto).replace({"TOCO": "TRUCK"}),
        "BASE_CADASTRO": df_custom["BASE"].apply(DataUtils.normalizar_texto),
    })

    # Elimina linhas vazias e mantém um único cadastro por motorista.
    cadastro = cadastro[
        (cadastro["MOTORISTA_CADASTRO"] != "")
        & (cadastro["TIPO_CADASTRO"] != "")
    ].copy()

    cadastro["EH_FOLGUISTA"] = cadastro["TIPO_CADASTRO"].eq("FOLGUISTA")
    cadastro = cadastro.drop_duplicates("MOTORISTA_CADASTRO", keep="last").reset_index(drop=True)

    # Dados complementares administrados pela própria Gestão de Cadastros.
    inativos_dict = carregar_inativos().get("MOTORISTA", {})
    datas_contratacao = carregar_datas_motoristas()
    codigos_funcionais = carregar_codigos_funcionais()

    cadastro["CODIGO_FUNCIONAL"] = cadastro["MOTORISTA_CADASTRO"].apply(
        lambda x: str(codigos_funcionais.get(x, "") or "").strip()
    )
    cadastro["DATA_CONTRATACAO"] = cadastro["MOTORISTA_CADASTRO"].apply(
        lambda x: str(datas_contratacao.get(x, "") or "").strip()
    )
    cadastro["STATUS"] = cadastro["MOTORISTA_CADASTRO"].apply(
        lambda x: "INATIVO" if x in inativos_dict else "ATIVO"
    )
    cadastro["DATA_INATIVACAO"] = cadastro["MOTORISTA_CADASTRO"].apply(
        lambda x: str(inativos_dict.get(x, "") or "").strip()
    )

    return cadastro

  def carregar_viagens(self) -> pd.DataFrame:
    """Carrega automaticamente os arquivos mensais "viagens MM_YYYY.xlsx".

    O cruzamento usa placa + faixa de odômetro e prioriza a janela de data/hora da viagem.
    Arquivos de todos os meses disponíveis são aceitos para cobrir viagens iniciadas em
    um mês e abastecimentos ocorridos no mês seguinte.
    """
    arquivos = _listar_arquivos_viagens()
    if not arquivos:
      return pd.DataFrame()

    registros = []
    for caminho in arquivos:
      try:
        bruto = pd.read_excel(caminho, sheet_name=0, dtype=object, keep_default_na=False)
        if bruto.empty:
          continue

        col_dt_ini = DataUtils.encontrar_coluna(bruto, ["Dt Macro Inicial", "DATA INICIAL", "INICIO VIAGEM"])
        col_dt_fim = DataUtils.encontrar_coluna(bruto, ["Dt Macro Final", "DATA FINAL", "FIM VIAGEM"])
        col_odm_ini = DataUtils.encontrar_coluna(bruto, ["Odm Inicial", "ODM INICIAL", "KM INICIAL"])
        col_odm_fim = DataUtils.encontrar_coluna(bruto, ["Odm Final", "ODM FINAL", "KM FINAL"])
        col_km_total = DataUtils.encontrar_coluna(bruto, ["Km Total", "KM TOTAL"])
        col_motorista = DataUtils.encontrar_coluna(bruto, ["Motorista", "CONDUTOR", "MOTORISTA"])
        col_placa = DataUtils.encontrar_coluna(bruto, ["Dim Veiculo Enterprise - Sk Veiculo → Placa", "PLACA", "CAVALO"])
        col_origem = DataUtils.encontrar_coluna(bruto, ["Cidade Inicial", "ORIGEM", "CIDADE ORIGEM"])
        col_destino = DataUtils.encontrar_coluna(bruto, ["Cidade Final", "DESTINO", "CIDADE DESTINO"])

        obrigatorias = [col_dt_ini, col_dt_fim, col_odm_ini, col_odm_fim, col_motorista, col_placa]
        if any(c is None for c in obrigatorias):
          print(f"Arquivo de viagens ignorado por colunas ausentes: {os.path.basename(caminho)}")
          continue

        out = pd.DataFrame(index=bruto.index)
        out["VIAGEM_DATA_INICIO"] = bruto[col_dt_ini].apply(_parse_datetime_flex)
        out["VIAGEM_DATA_FIM"] = bruto[col_dt_fim].apply(_parse_datetime_flex)
        out["VIAGEM_ODM_INICIAL"] = bruto[col_odm_ini].apply(DataUtils.converter_numero)
        out["VIAGEM_ODM_FINAL"] = bruto[col_odm_fim].apply(DataUtils.converter_numero)
        out["VIAGEM_KM_TOTAL"] = bruto[col_km_total].apply(DataUtils.converter_numero) if col_km_total else np.nan
        out["MOTORISTA_VIAGEM"] = bruto[col_motorista].apply(DataUtils.normalizar_texto)
        out["PLACA_VIAGEM"] = bruto[col_placa].apply(DataUtils.padronizar_placa)
        out["VIAGEM_ORIGEM"] = bruto[col_origem].astype(str).str.strip() if col_origem else ""
        out["VIAGEM_DESTINO"] = bruto[col_destino].astype(str).str.strip() if col_destino else ""
        out["VIAGEM_ARQUIVO"] = os.path.basename(caminho)

        out = out[
            (out["PLACA_VIAGEM"] != "")
            & out["VIAGEM_ODM_INICIAL"].notna()
            & out["VIAGEM_ODM_FINAL"].notna()
            & (out["MOTORISTA_VIAGEM"] != "")
        ].copy()
        if not out.empty:
          # Normaliza viagens que eventualmente estejam registradas com ODM invertido.
          out["_ODM_MIN"] = out[["VIAGEM_ODM_INICIAL", "VIAGEM_ODM_FINAL"]].min(axis=1)
          out["_ODM_MAX"] = out[["VIAGEM_ODM_INICIAL", "VIAGEM_ODM_FINAL"]].max(axis=1)
          registros.append(out)
      except Exception as exc:
        print(f"Erro ao carregar viagens {os.path.basename(caminho)}: {exc}")

    if not registros:
      return pd.DataFrame()
    return pd.concat(registros, ignore_index=True)

  def carregar_abastecimentos(self, mapa_frota: dict) -> pd.DataFrame:
    df = pd.read_excel(
        self.config.CAMINHO_ABASTECIMENTOS,
        sheet_name=0,
        dtype=str,
        keep_default_na=False,
    )

    col_placa = DataUtils.encontrar_coluna(df, ["PLACA", "CAVALO"])
    col_km = DataUtils.encontrar_coluna(
        df, ["KM ATUAL", "KM", "KM_1", "QUILOMETRAGEM"]
    )
    col_litros = DataUtils.encontrar_coluna(
        df, ["QTDE", "LITROS", "QUANTIDADE", "QTD"]
    )
    col_valor = DataUtils.encontrar_coluna(
        df,
        [
            "VALOR TOTAL",
            "VALOR",
            "TOTAL",
            "VALOR_TOTAL",
            "VR TOTAL",
            "VLR TOTAL",
            "VALOR COMBUSTIVEL",
            "VALOR (R$)",
        ],
    )
    col_motorista = DataUtils.encontrar_coluna(
        df, ["CONDUTOR", "MOTORISTA", "MOTORISTAS"]
    )
    col_data = DataUtils.encontrar_coluna(
        df,
        [
            "DATA",
            "Data",
            "DATA ABASTECIMENTO",
            "DATA_ABASTECIMENTO",
            "DATA DO ABASTECIMENTO",
            "DATA/HORA",
            "DATA HORA",
            "DATA EMISSAO",
            "DT_ABASTECIMENTO",
            "DT ABAST",
        ],
    )
    col_hora = DataUtils.encontrar_coluna(df, ["HORA", "Hora", "HORARIO", "HORA ABASTECIMENTO"])

    resultado = df.copy()
    resultado["_ORDEM_ORIGINAL"] = np.arange(len(resultado))
    resultado["PLACA_PADRONIZADA"] = resultado[col_placa].apply(
        DataUtils.padronizar_placa
    )
    resultado["KM_ATUAL_NUM"] = resultado[col_km].apply(
        DataUtils.converter_numero
    )
    resultado["QTDE_NUM"] = resultado[col_litros].apply(
        DataUtils.converter_numero
    )
    resultado["VALOR_NUM"] = (
        resultado[col_valor].apply(DataUtils.converter_numero).fillna(0.0)
        if col_valor
        else 0.0
    )
    resultado["CONDUTOR_NORMALIZADO"] = (
        resultado[col_motorista]
        .fillna("SEM MOTORISTA")
        .apply(DataUtils.normalizar_texto)
    )

    if col_data:
      resultado["DATA_ORIGINAL"] = resultado[col_data]
      resultado["DATA_FILTRO"] = resultado[col_data].apply(criar_data_filtro)
      resultado["DATA_NUM"] = resultado["DATA_FILTRO"]
      resultado["DATA"] = resultado["DATA_FILTRO"]
      resultado["DATA_HORA_ABASTECIMENTO"] = resultado[col_data].apply(_parse_datetime_flex)
      if col_hora:
        hora_series = resultado[col_hora].apply(_parse_datetime_flex)
        mascara_hora = hora_series.notna() & resultado["DATA_HORA_ABASTECIMENTO"].notna()
        resultado.loc[mascara_hora, "DATA_HORA_ABASTECIMENTO"] = (
            resultado.loc[mascara_hora, "DATA_HORA_ABASTECIMENTO"].dt.normalize()
            + (hora_series.loc[mascara_hora] - pd.Timestamp("1899-12-30")).where(
                hora_series.loc[mascara_hora] < pd.Timestamp("1900-01-01"),
                pd.to_timedelta(hora_series.loc[mascara_hora].dt.hour * 3600 + hora_series.loc[mascara_hora].dt.minute * 60 + hora_series.loc[mascara_hora].dt.second, unit="s"),
            )
        )
        # Caso a coluna de hora tenha vindo como datetime-base do Excel, usa somente o horário.
        resultado.loc[mascara_hora, "DATA_HORA_ABASTECIMENTO"] = (
            resultado.loc[mascara_hora, "DATA_HORA_ABASTECIMENTO"].dt.normalize()
            + pd.to_timedelta(
                hora_series.loc[mascara_hora].dt.hour * 3600
                + hora_series.loc[mascara_hora].dt.minute * 60
                + hora_series.loc[mascara_hora].dt.second,
                unit="s",
            )
        )
    else:
      resultado["DATA_ORIGINAL"] = pd.NaT
      resultado["DATA_NUM"] = pd.NaT
      resultado["DATA_FILTRO"] = pd.NaT
      resultado["DATA_HORA_ABASTECIMENTO"] = pd.NaT

    resultado["TIPO"] = resultado["PLACA_PADRONIZADA"].map(mapa_frota)

    sem_tipo_mask = resultado["TIPO"].isna()
    placas_sem_tipo = resultado.loc[
        sem_tipo_mask, "PLACA_PADRONIZADA"
    ].unique()
    mapa_mercosul = {}

    for p in placas_sem_tipo:
      eq = DataUtils.placa_equivalente_mercosul(p)
      if eq and eq in mapa_frota:
        mapa_mercosul[p] = mapa_frota[eq]

    for idx in resultado.index[sem_tipo_mask]:
      placa = resultado.at[idx, "PLACA_PADRONIZADA"]
      if placa in mapa_mercosul:
        resultado.at[idx, "TIPO"] = mapa_mercosul[placa]

    resultado["REGISTRO_VALIDO"] = (
        (resultado["PLACA_PADRONIZADA"] != "")
        & resultado["KM_ATUAL_NUM"].notna()
        & (resultado["KM_ATUAL_NUM"] > 0)
        & resultado["QTDE_NUM"].notna()
        & (resultado["QTDE_NUM"] > 0)
    )

    return resultado


# ================================================================
# VALIDAÇÃO DO MOTORISTA PELO HISTÓRICO DE VIAGENS
# ================================================================
def associar_motorista_viagem(abastecimentos: pd.DataFrame, viagens: pd.DataFrame) -> pd.DataFrame:
  """Concilia cada abastecimento com o ciclo de viagens entre dois abastecimentos.

  Regra operacional da ficha manual:
  - o abastecimento atual normalmente fecha o ciclo iniciado no abastecimento anterior;
  - o motorista responsável é identificado pelas viagens realizadas entre os dois KM de
    abastecimento, usando placa + faixa de odômetro e janela temporal;
  - se todas as viagens candidatas do ciclo pertencem a um único motorista, a atribuição
    é automática;
  - se houver mais de um motorista possível no mesmo ciclo, o sistema não "chuta":
    mantém o motorista original e marca PENDENTE DE VALIDAÇÃO;
  - o KM/média continuam sendo calculados pela sequência da placa, independentemente
    do motorista que ficou associado ao abastecimento.
  """
  base = abastecimentos.copy()
  base["MOTORISTA_ABASTECIMENTO_ORIGINAL"] = base.get("CONDUTOR_NORMALIZADO", "").astype(str)
  base["MOTORISTA_VIAGEM"] = ""
  base["MOTORISTA_CONSIDERADO"] = base["MOTORISTA_ABASTECIMENTO_ORIGINAL"]
  base["STATUS_VALIDACAO_VIAGEM"] = "SEM ARQUIVO DE VIAGENS" if viagens is None or viagens.empty else "SEM ABASTECIMENTO ANTERIOR"
  for c in ["VIAGEM_ORIGEM", "VIAGEM_DESTINO", "VIAGEM_ARQUIVO", "VIAGENS_CICLO_MOTORISTAS"]:
    base[c] = ""
  for c in ["VIAGEM_ODM_INICIAL", "VIAGEM_ODM_FINAL", "VIAGEM_KM_TOTAL", "KM_ABASTECIMENTO_ANTERIOR"]:
    base[c] = np.nan
  for c in ["VIAGEM_DATA_INICIO", "VIAGEM_DATA_FIM", "DATA_HORA_ABASTECIMENTO_ANTERIOR"]:
    base[c] = pd.Series(pd.NaT, index=base.index, dtype="datetime64[ns]")
  base["VIAGENS_CICLO_QTD"] = 0

  if base.empty or viagens is None or viagens.empty:
    return base

  viagens = viagens.copy()
  viagens = viagens[
      viagens["PLACA_VIAGEM"].notna()
      & (viagens["PLACA_VIAGEM"].astype(str).str.strip() != "")
      & viagens["_ODM_MIN"].notna()
      & viagens["_ODM_MAX"].notna()
      & viagens["MOTORISTA_VIAGEM"].notna()
      & (viagens["MOTORISTA_VIAGEM"].astype(str).str.strip() != "")
  ].copy()
  if viagens.empty:
    return base

  viagens["VIAGEM_DATA_INICIO"] = viagens["VIAGEM_DATA_INICIO"].apply(_parse_datetime_flex)
  viagens["VIAGEM_DATA_FIM"] = viagens["VIAGEM_DATA_FIM"].apply(_parse_datetime_flex)
  por_placa = {placa: grp for placa, grp in viagens.groupby("PLACA_VIAGEM", sort=False)}

  # A sequência por placa é a referência do ciclo. Ordenamos todas as linhas para
  # encontrar o abastecimento imediatamente anterior, inclusive de outra competência.
  base["_TMP_DT"] = pd.to_datetime(base.get("DATA_HORA_ABASTECIMENTO", base.get("DATA_NUM")), errors="coerce")
  base["_TMP_DT"] = base["_TMP_DT"].apply(lambda x: _parse_datetime_flex(x) if pd.notna(x) else pd.NaT)
  base = base.sort_values(["PLACA_PADRONIZADA", "KM_ATUAL_NUM", "_TMP_DT"], kind="stable")

  for placa, idxs in base.groupby("PLACA_PADRONIZADA", sort=False).groups.items():
    idx_list = list(idxs)
    # Mantém a ordem temporal/odômetro para identificar o abastecimento anterior.
    idx_list = sorted(idx_list, key=lambda i: (
        pd.Timestamp(base.at[i, "_TMP_DT"]) if pd.notna(base.at[i, "_TMP_DT"]) else pd.Timestamp("1900-01-01"),
        float(base.at[i, "KM_ATUAL_NUM"]) if pd.notna(base.at[i, "KM_ATUAL_NUM"]) else float("inf"),
    ))
    cand_viagens = por_placa.get(placa)
    if cand_viagens is None or cand_viagens.empty:
      for i in idx_list:
        base.at[i, "STATUS_VALIDACAO_VIAGEM"] = "NÃO LOCALIZADO"
      continue

    for pos, idx in enumerate(idx_list):
      km_atual = pd.to_numeric(base.at[idx, "KM_ATUAL_NUM"], errors="coerce")
      if pd.isna(km_atual) or km_atual <= 0:
        continue
      if pos == 0:
        base.at[idx, "STATUS_VALIDACAO_VIAGEM"] = "SEM ABASTECIMENTO ANTERIOR"
        continue

      idx_prev = idx_list[pos - 1]
      km_prev = pd.to_numeric(base.at[idx_prev, "KM_ATUAL_NUM"], errors="coerce")
      if pd.isna(km_prev) or km_prev >= km_atual:
        base.at[idx, "STATUS_VALIDACAO_VIAGEM"] = "CICLO KM INVÁLIDO"
        continue

      dt_atual = base.at[idx, "_TMP_DT"]
      dt_prev = base.at[idx_prev, "_TMP_DT"]
      if pd.isna(dt_atual):
        dt_atual = base.at[idx, "DATA_NUM"] if "DATA_NUM" in base.columns else pd.NaT
      if pd.isna(dt_prev):
        dt_prev = base.at[idx_prev, "DATA_NUM"] if "DATA_NUM" in base.columns else pd.NaT
      dt_atual = _parse_datetime_flex(dt_atual)
      dt_prev = _parse_datetime_flex(dt_prev)

      base.at[idx, "KM_ABASTECIMENTO_ANTERIOR"] = float(km_prev)
      if pd.notna(dt_prev):
        base.at[idx, "DATA_HORA_ABASTECIMENTO_ANTERIOR"] = dt_prev

      # O ciclo é o intervalo entre o KM do abastecimento anterior e o KM do atual.
      # Uma viagem candidata deve cruzar esse intervalo e ficar temporalmente entre
      # os abastecimentos, admitindo até 2 dias após o fim da viagem para o fechamento
      # do tanque (caso mostrado na ficha: viagem termina dia 30 e abastece dia 31).
      ciclo_ini = float(km_prev)
      ciclo_fim = float(km_atual)
      cand = cand_viagens.copy()
      cand = cand[(cand["_ODM_MAX"] > ciclo_ini) & (cand["_ODM_MIN"] <= ciclo_fim)].copy()

      if pd.notna(dt_prev):
        cand = cand[cand["VIAGEM_DATA_FIM"].isna() | (cand["VIAGEM_DATA_FIM"] >= pd.Timestamp(dt_prev) - pd.Timedelta(days=1))]
      if pd.notna(dt_atual):
        limite_fim = pd.Timestamp(dt_atual) + pd.Timedelta(days=2)
        cand = cand[cand["VIAGEM_DATA_INICIO"].isna() | (cand["VIAGEM_DATA_INICIO"] <= limite_fim)]

      if cand.empty:
        base.at[idx, "STATUS_VALIDACAO_VIAGEM"] = "NÃO LOCALIZADO NO CICLO"
        continue

      cand["_MOTORISTA_N"] = cand["MOTORISTA_VIAGEM"].apply(DataUtils.normalizar_texto)
      motoristas = sorted([m for m in cand["_MOTORISTA_N"].dropna().unique().tolist() if m])
      base.at[idx, "VIAGENS_CICLO_QTD"] = int(len(cand))
      base.at[idx, "VIAGENS_CICLO_MOTORISTAS"] = " | ".join(motoristas)

      # Soma a cobertura de KM do ciclo por motorista. Se somente um motorista
      # executou o ciclo, a associação é segura mesmo com várias pernas (carregado/vazio).
      coberturas = {}
      for _, v in cand.iterrows():
        inicio = max(float(v["_ODM_MIN"]), ciclo_ini)
        fim = min(float(v["_ODM_MAX"]), ciclo_fim)
        cobertura = max(0.0, fim - inicio)
        mot = v["_MOTORISTA_N"]
        coberturas[mot] = coberturas.get(mot, 0.0) + cobertura

      if len(motoristas) == 1:
        motorista_viagem = motoristas[0]
        escolhido = cand[cand["_MOTORISTA_N"] == motorista_viagem].sort_values(["VIAGEM_DATA_FIM", "_ODM_MAX"], kind="stable").iloc[-1]
        base.at[idx, "MOTORISTA_VIAGEM"] = motorista_viagem
        base.at[idx, "MOTORISTA_CONSIDERADO"] = motorista_viagem
        original = DataUtils.normalizar_texto(base.at[idx, "MOTORISTA_ABASTECIMENTO_ORIGINAL"])
        base.at[idx, "STATUS_VALIDACAO_VIAGEM"] = "VALIDADO PELO CICLO" if original == motorista_viagem else "CORRIGIDO PELO CICLO"
        base.at[idx, "VIAGEM_ORIGEM"] = str(escolhido.get("VIAGEM_ORIGEM", ""))
        base.at[idx, "VIAGEM_DESTINO"] = str(escolhido.get("VIAGEM_DESTINO", ""))
        base.at[idx, "VIAGEM_ARQUIVO"] = str(escolhido.get("VIAGEM_ARQUIVO", ""))
        base.at[idx, "VIAGEM_ODM_INICIAL"] = escolhido.get("VIAGEM_ODM_INICIAL", np.nan)
        base.at[idx, "VIAGEM_ODM_FINAL"] = escolhido.get("VIAGEM_ODM_FINAL", np.nan)
        base.at[idx, "VIAGEM_KM_TOTAL"] = escolhido.get("VIAGEM_KM_TOTAL", np.nan)
        base.at[idx, "VIAGEM_DATA_INICIO"] = escolhido.get("VIAGEM_DATA_INICIO", pd.NaT)
        base.at[idx, "VIAGEM_DATA_FIM"] = escolhido.get("VIAGEM_DATA_FIM", pd.NaT)
      else:
        # Não atribuir automaticamente quando o mesmo ciclo contém mais de um motorista.
        # O abastecimento permanece com o motorista original, mas fica explícito para conferência.
        base.at[idx, "STATUS_VALIDACAO_VIAGEM"] = "PENDENTE DE VALIDAÇÃO — MÚLTIPLOS MOTORISTAS"
        mot_principal = max(coberturas, key=coberturas.get) if coberturas else ""
        # Mostra a maior cobertura apenas como referência, sem alterar o responsável.
        if mot_principal:
          cand_principal = cand[cand["_MOTORISTA_N"] == mot_principal]
          if not cand_principal.empty:
            escolhido = cand_principal.sort_values(["VIAGEM_DATA_FIM", "_ODM_MAX"], kind="stable").iloc[-1]
            base.at[idx, "VIAGEM_ORIGEM"] = str(escolhido.get("VIAGEM_ORIGEM", ""))
            base.at[idx, "VIAGEM_DESTINO"] = str(escolhido.get("VIAGEM_DESTINO", ""))
            base.at[idx, "VIAGEM_ARQUIVO"] = str(escolhido.get("VIAGEM_ARQUIVO", ""))
            base.at[idx, "VIAGEM_ODM_INICIAL"] = escolhido.get("VIAGEM_ODM_INICIAL", np.nan)
            base.at[idx, "VIAGEM_ODM_FINAL"] = escolhido.get("VIAGEM_ODM_FINAL", np.nan)
            base.at[idx, "VIAGEM_KM_TOTAL"] = escolhido.get("VIAGEM_KM_TOTAL", np.nan)
            base.at[idx, "VIAGEM_DATA_INICIO"] = escolhido.get("VIAGEM_DATA_INICIO", pd.NaT)
            base.at[idx, "VIAGEM_DATA_FIM"] = escolhido.get("VIAGEM_DATA_FIM", pd.NaT)

  base = base.drop(columns=["_TMP_DT"], errors="ignore")
  # O cálculo de prêmio usa o motorista considerado; nos casos pendentes, permanece o original.
  base["CONDUTOR_NORMALIZADO"] = base["MOTORISTA_CONSIDERADO"].apply(DataUtils.normalizar_texto)
  return base


# ================================================================
# CÁLCULO DE PREMIAÇÕES
# ================================================================
class RewardEngine:

  @staticmethod
  def calcular_eventos_consumo(abastecimentos: pd.DataFrame) -> pd.DataFrame:
    base = abastecimentos[abastecimentos["REGISTRO_VALIDO"]].copy()
    base["_DATA_ORDENACAO"] = base["DATA_NUM"].fillna(
        pd.Timestamp("1900-01-01")
    )
    base = base.sort_values(
        ["PLACA_PADRONIZADA", "_DATA_ORDENACAO", "KM_ATUAL_NUM", "_ORDEM_ORIGINAL"],
        kind="stable",
    ).copy()

    base["KM_ANTERIOR"] = base.groupby("PLACA_PADRONIZADA")[
        "KM_ATUAL_NUM"
    ].shift(1)
    base["KM_RODADO_EVENTO"] = base["KM_ATUAL_NUM"] - base["KM_ANTERIOR"]

    base["REGISTRO_CONSUMO_VALIDO"] = (
        base["KM_ANTERIOR"].notna()
        & base["KM_RODADO_EVENTO"].notna()
        & (base["KM_RODADO_EVENTO"] > 0)
        & base["QTDE_NUM"].notna()
        & (base["QTDE_NUM"] > 0)
    )

    base["KM_CONSUMO"] = np.where(
        base["REGISTRO_CONSUMO_VALIDO"], base["KM_RODADO_EVENTO"], np.nan
    )
    base["LITROS_CONSUMO"] = np.where(
        base["REGISTRO_CONSUMO_VALIDO"], base["QTDE_NUM"], np.nan
    )
    base["TIPO_CALCULO"] = (
        base["TIPO"].fillna("GERAL").replace({"TOCO": "TRUCK"})
    )

    return base.reset_index(drop=True)

  def faixa_mais_proxima(
      self,
      media: float,
      tipo: str,
      precos: pd.DataFrame,
      base_motorista: str = "",
  ) -> dict:
    if pd.isna(media) or media <= 0:
      return {
          "MEDIA_FAIXA": np.nan,
          "PREMIO": 0.0,
          "STATUS_PREMIO": "SEM MEDIA",
      }

    tipo_norm = DataUtils.normalizar_texto(tipo)
    base_norm = DataUtils.normalizar_texto(base_motorista)

    tabela = pd.DataFrame()

    if ("BITRUCK" in tipo_norm or tipo_norm == "BITRUCK") and (
        "UBERABA" in base_norm or "UBERABA" in tipo_norm
    ):
      tabela = precos[precos["TIPO"].str.contains("UBERABA", na=False)].copy()

    if tabela.empty:
      tabela = precos[precos["TIPO"] == tipo_norm].copy()

    if tabela.empty:
      tabela = precos[precos["TIPO"].str.contains(tipo_norm, na=False)].copy()

    if tabela.empty and " " in tipo_norm:
      primeira_palavra = tipo_norm.split()[0]
      tabela = precos[
          precos["TIPO"].str.contains(primeira_palavra, na=False)
      ].copy()

    if tabela.empty:
      tabela = precos.copy()

    if tabela.empty:
      return {
          "MEDIA_FAIXA": np.nan,
          "PREMIO": 0.0,
          "STATUS_PREMIO": "SEM FAIXA",
      }

    tabela = tabela.sort_values("MEDIA").copy()
    media_min = float(tabela["MEDIA"].min())
    media_max = float(tabela["MEDIA"].max())
    media_class = round(float(media), 2)

    if media_class < media_min:
      return {
          "MEDIA_FAIXA": media_min,
          "PREMIO": 0.0,
          "STATUS_PREMIO": "DESCLASSIFICADO",
      }

    if media_class >= media_max:
      linha_max = tabela.iloc[-1]
      return {
          "MEDIA_FAIXA": float(linha_max["MEDIA"]),
          "PREMIO": float(linha_max["PREMIO"]),
          "STATUS_PREMIO": "TETO",
      }

    faixa_atingida = tabela[tabela["MEDIA"] <= media_class]
    if not faixa_atingida.empty:
      linha = faixa_atingida.iloc[-1]
      return {
          "MEDIA_FAIXA": float(linha["MEDIA"]),
          "PREMIO": float(linha["PREMIO"]),
          "STATUS_PREMIO": "OK",
      }

    return {
        "MEDIA_FAIXA": np.nan,
        "PREMIO": 0.0,
        "STATUS_PREMIO": "DESCLASSIFICADO",
    }

  def calcular_premios(
      self,
      eventos: pd.DataFrame,
      precos: pd.DataFrame,
      cadastro: pd.DataFrame,
      categorias_customizadas: dict = None,
  ) -> pd.DataFrame:
    colunas_saida = [
        "MOTORISTA_CHAVE",
        "CATEGORIA_ABASTECIMENTO",
        "MOTORISTA",
        "BASE",
        "CATEGORIA",
        "STATUS_MOTORISTA",
        "KM_TOTAL",
        "LITROS_TOTAL",
        "KM_CAT",
        "LITROS_CAT",
        "QTD_ABASTECIMENTOS",
        "PLACAS",
        "MEDIA_CALCULADA",
        "MEDIA_FAIXA",
        "PREMIO",
        "STATUS_PREMIO",
        "PREMIO_BRUTO",
        "DIAS_AUSENCIA",
        "DIAS_EFETIVOS",
        "MOTIVO_DESCLASSIFICACAO",
    ]

    if categorias_customizadas is None:
      categorias_customizadas = {}

    if eventos.empty:
      return pd.DataFrame(columns=colunas_saida)

    base = eventos[eventos["REGISTRO_CONSUMO_VALIDO"]].copy()
    if base.empty:
      return pd.DataFrame(columns=colunas_saida)

    base["CATEGORIA_ABASTECIMENTO"] = (
        base["TIPO"].fillna("GERAL").replace({"TOCO": "TRUCK"})
    )
    base["MOTORISTA_CHAVE"] = (
        base["CONDUTOR_NORMALIZADO"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
    )

    cad = cadastro.copy()
    cad["MOTORISTA_CHAVE"] = (
        cad["MOTORISTA_CADASTRO"].astype(str).str.strip().str.upper()
    )

    base = base.merge(
        cad[[
            "MOTORISTA_CHAVE",
            "TIPO_CADASTRO",
            "BASE_CADASTRO",
            "EH_FOLGUISTA",
            "STATUS",
        ]],
        on="MOTORISTA_CHAVE",
        how="left",
    )
    base["TIPO_CADASTRO"] = base["TIPO_CADASTRO"].fillna("")
    base["EH_FOLGUISTA"] = base["EH_FOLGUISTA"].fillna(False)
    base["STATUS"] = base["STATUS"].fillna("ATIVO")

    registros = []
    for _, grupo in base.groupby("MOTORISTA_CHAVE", sort=False):
      mot_chave = grupo["MOTORISTA_CHAVE"].iloc[0]
      eh_folguista = grupo["EH_FOLGUISTA"].iloc[0]
      tipo_cad = grupo["TIPO_CADASTRO"].iloc[0]
      custom_legacy = categorias_customizadas.get(mot_chave, "")

      # Regra nova: a categoria manual pode ser definida por MOTORISTA + PLACA.
      # Regra antiga continua aceita quando só houver MOTORISTA_CHAVE.
      grupo = grupo.copy()
      grupo["CHAVE_CAT_MANUAL"] = (
          grupo.apply(
              lambda r: normalizar_chave_categoria_customizada(
                  r["MOTORISTA_CHAVE"], r["PLACA_PADRONIZADA"]
              ),
              axis=1,
          )
      )
      grupo["CATEGORIA_MANUAL"] = grupo["CHAVE_CAT_MANUAL"].map(
          categorias_customizadas
      ).fillna("")

      if custom_legacy:
        grupo["CATEGORIA_MANUAL"] = grupo["CATEGORIA_MANUAL"].replace("", custom_legacy)

      manual_mask = grupo["CATEGORIA_MANUAL"].astype(str).str.strip() != ""
      categorias_abastecimento = [
          str(x).strip().upper()
          for x in grupo.loc[grupo["CATEGORIA_ABASTECIMENTO"].notna(), "CATEGORIA_ABASTECIMENTO"]
          if str(x).strip()
      ]
      categorias_unicas = sorted(set(categorias_abastecimento))

      if manual_mask.any():
        # Mapeamento manual por placa tem prioridade absoluta.
        grupo["CATEGORIA_ELEGIVEL"] = np.where(
            manual_mask,
            grupo["CATEGORIA_MANUAL"],
            grupo["CATEGORIA_MANUAL"].replace("", np.nan).ffill().bfill().fillna(
                tipo_cad if tipo_cad else (categorias_unicas[0] if categorias_unicas else "TRUCK")
            ),
        )
        grupo["USA_CATEGORIA_MANUAL"] = manual_mask
      elif len(categorias_unicas) == 1:
        # Quando todos os abastecimentos do motorista são de uma única categoria,
        # usamos a categoria real da frota/abastecimento. Não deixamos o
        # TIPO_CADASTRO sobrescrever a categoria efetivamente trabalhada.
        grupo["CATEGORIA_ELEGIVEL"] = categorias_unicas[0]
        grupo["USA_CATEGORIA_MANUAL"] = False
      elif eh_folguista:
        # Folguista sem mapeamento manual: usa a categoria em que rodou mais KM.
        soma = grupo.groupby("CATEGORIA_ABASTECIMENTO")["KM_CONSUMO"].sum()
        cat_elegivel = (
            soma.idxmax()
            if not soma.empty
            else (tipo_cad if tipo_cad else "TRUCK")
        )
        grupo["CATEGORIA_ELEGIVEL"] = cat_elegivel
        grupo["USA_CATEGORIA_MANUAL"] = False
      else:
        # Para múltiplas categorias sem mapeamento manual, mantemos a categoria
        # cadastral como fallback para não alterar a regra já existente.
        grupo["CATEGORIA_ELEGIVEL"] = tipo_cad if tipo_cad else grupo["CATEGORIA_ABASTECIMENTO"].iloc[0]
        grupo["USA_CATEGORIA_MANUAL"] = False

      registros.append(grupo)

    if not registros:
      return pd.DataFrame(columns=colunas_saida)

    df_eleg = pd.concat(registros, ignore_index=True)

    df_eleg["EH_CATEGORIA_ELEGIVEL"] = np.where(
        df_eleg["USA_CATEGORIA_MANUAL"],
        True,
        df_eleg["CATEGORIA_ABASTECIMENTO"] == df_eleg["CATEGORIA_ELEGIVEL"],
    )
    df_eleg["KM_CAT_ELEGIVEL"] = np.where(
        df_eleg["EH_CATEGORIA_ELEGIVEL"], df_eleg["KM_CONSUMO"], 0
    )
    df_eleg["LITROS_CAT_ELEGIVEL"] = np.where(
        df_eleg["EH_CATEGORIA_ELEGIVEL"], df_eleg["LITROS_CONSUMO"], 0
    )

    resumo = df_eleg.groupby("MOTORISTA_CHAVE", as_index=False).agg(
        MOTORISTA=("CONDUTOR_NORMALIZADO", "first"),
        BASE=("BASE_CADASTRO", "first"),
        CATEGORIA=("CATEGORIA_ELEGIVEL", "first"),
        STATUS_MOTORISTA=("STATUS", "first"),
        KM_TOTAL=("KM_CONSUMO", "sum"),
        LITROS_TOTAL=("LITROS_CONSUMO", "sum"),
        KM_CAT=("KM_CAT_ELEGIVEL", "sum"),
        LITROS_CAT=("LITROS_CAT_ELEGIVEL", "sum"),
        QTD_ABASTECIMENTOS=("LITROS_CONSUMO", "count"),
        PLACAS=("PLACA_PADRONIZADA", lambda s: " | ".join(sorted(set(s)))),
    )

    resumo["MEDIA_CALCULADA"] = np.where(
        resumo["LITROS_CAT"] > 0,
        resumo["KM_CAT"] / resumo["LITROS_CAT"],
        np.nan,
    )

    faixas = resumo.apply(
        lambda r: self.faixa_mais_proxima(
            r["MEDIA_CALCULADA"],
            r["CATEGORIA"],
            precos,
            base_motorista=r["BASE"],
        ),
        axis=1,
    )

    resumo_df = pd.concat(
        [resumo.reset_index(drop=True), pd.DataFrame(list(faixas))], axis=1
    )
    resumo_df["PREMIO_BRUTO"] = resumo_df["PREMIO"]
    resumo_df["DIAS_AUSENCIA"] = 0
    resumo_df["DIAS_EFETIVOS"] = 30
    resumo_df["MOTIVO_DESCLASSIFICACAO"] = np.where(
        resumo_df["STATUS_PREMIO"] == "DESCLASSIFICADO",
        "Média de consumo abaixo do limite mínimo da categoria",
        "Elegível / Em conformidade",
    )

    return resumo_df


# ================================================================
# GERADOR DE DADOS DE MÚLTIPLAS PLACAS
# ================================================================
def gerar_dados_multiplas_placas(eventos: pd.DataFrame):
  if eventos.empty:
    return pd.DataFrame(), []

  base = eventos[eventos["REGISTRO_CONSUMO_VALIDO"]].copy()
  if base.empty:
    return pd.DataFrame(), []

  base["MOTORISTA_CHAVE"] = (
      base["CONDUTOR_NORMALIZADO"]
      .fillna("")
      .astype(str)
      .str.strip()
      .str.upper()
  )
  base["CATEGORIA_ABASTECIMENTO"] = (
      base["TIPO"].fillna("GERAL").replace({"TOCO": "TRUCK"})
  )

  placas_por_motorista = base.groupby("MOTORISTA_CHAVE")[
      "PLACA_PADRONIZADA"
  ].nunique()
  mots_multi = placas_por_motorista[placas_por_motorista > 1].index.tolist()

  base_multi = base[base["MOTORISTA_CHAVE"].isin(mots_multi)].copy()
  if base_multi.empty:
    return pd.DataFrame(), []

  resumo_placa = base_multi.groupby(
      [
          "MOTORISTA_CHAVE",
          "CONDUTOR_NORMALIZADO",
          "PLACA_PADRONIZADA",
          "CATEGORIA_ABASTECIMENTO",
      ],
      as_index=False,
  ).agg(
      KM_TOTAL=("KM_CONSUMO", "sum"),
      LITROS_TOTAL=("LITROS_CONSUMO", "sum"),
      QTD_ABASTECIMENTOS=("LITROS_CONSUMO", "count"),
  )

  resumo_placa["MEDIA_CALCULADA"] = np.where(
      resumo_placa["LITROS_TOTAL"] > 0,
      resumo_placa["KM_TOTAL"] / resumo_placa["LITROS_TOTAL"],
      np.nan,
  )

  df_exibicao = resumo_placa.rename(columns={
      "CONDUTOR_NORMALIZADO": "MOTORISTA",
      "PLACA_PADRONIZADA": "PLACA",
      "CATEGORIA_ABASTECIMENTO": "CATEGORIA_VEICULO",
      "KM_TOTAL": "KM TOTAL",
      "LITROS_TOTAL": "LITROS TOTAL",
      "MEDIA_CALCULADA": "MÉDIA (KM/L)",
      "QTD_ABASTECIMENTOS": "QTD ABASTECIMENTOS",
  })[[
      "MOTORISTA",
      "PLACA",
      "CATEGORIA_VEICULO",
      "KM TOTAL",
      "LITROS TOTAL",
      "MÉDIA (KM/L)",
      "QTD ABASTECIMENTOS",
  ]]

  df_exibicao["MÉDIA (KM/L)"] = df_exibicao["MÉDIA (KM/L)"].apply(
      lambda x: f"{x:.2f}".replace(".", ",") if pd.notna(x) else "-"
  )

  lista_nomes_mots = sorted(
      base_multi["CONDUTOR_NORMALIZADO"].unique().tolist()
  )
  return df_exibicao, lista_nomes_mots


# ================================================================
# CONSTANTES DE CRITÉRIOS DE DESCLASSIFICAÇÃO (PILAR 1)
# ================================================================
CRITERIOS_PILAR_1 = [
    (
        "1 - Controle de velocidade, limite máx de 80 km/h (1 Ponto/evento até"
        " 129)"
    ),
    (
        "2 - Controle de jornada, macros e intervalos incorretos (1"
        " Ponto/evento até 129)"
    ),
    "3 - Não realização correta do check list diário (1 Ponto/evento até 129)",
    (
        "4 - Deszelo com documentação e comprovantes de carga/descarga (1"
        " Ponto/evento até 129)"
    ),
    (
        "5 - Distração com freadas bruscas, risco de colisão ou manobra perigosa"
        " (1 Ponto/evento até 129)"
    ),
    "6 - Uso do celular em direção [DESCLASSIFICADO]",
    "7 - Estacionar ou parada com veículo em L [DESCLASSIFICADO]",
    "8 - Identificação de ausência do motorista [DESCLASSIFICADO]",
    "9 - Paradas em locais proibidos [DESCLASSIFICADO]",
    "10 - Ausência do cinto de segurança em direção [DESCLASSIFICADO]",
    "11 - Vedar as câmeras [DESCLASSIFICADO]",
    (
        "12 - Comportamento inadequado do motorista dentro e fora do veículo"
        " [DESCLASSIFICADO]"
    ),
    (
        "13 - Picos acima de 80 km/h, com mais de 30 infrações por período"
        " [DESCLASSIFICADO]"
    ),
    "14 - Não cumprir determinações e escalas estipuladas [DESCLASSIFICADO]",
    (
        "15 - Erros operacionais (Carregamento/Descarregamento incorreto ou"
        " Derramamento/Contaminação) [DESCLASSIFICADO]"
    ),
]


# ================================================================
# RECALCULO DE AUSÊNCIAS E DESCLASSIFICAÇÕES
# ================================================================
def _dias_ausencia_por_competencia(
    df_ausencias: pd.DataFrame,
    data_inicio_comp,
    data_fim_comp,
) -> dict:
    """Distribui cada afastamento somente pelos dias que caem na competência 26-25.

    Registros antigos sem DATA_FIM usam DATA_INICIO + DIAS - 1 como fim.
    Retorna um mapa MOTORISTA normalizado -> dias de ausência dentro da competência.
    """
    if df_ausencias is None or df_ausencias.empty or "MOTORISTA" not in df_ausencias.columns:
        return {}

    ini_comp = parse_data_filtro(data_inicio_comp)
    fim_comp = parse_data_filtro(data_fim_comp)
    if ini_comp is None or fim_comp is None:
        return {}

    ini_comp = pd.Timestamp(ini_comp).normalize()
    fim_comp = pd.Timestamp(fim_comp).normalize()
    acumulado = {}

    for _, row in df_ausencias.iterrows():
        mot = DataUtils.normalizar_texto(row.get("MOTORISTA", ""))
        if not mot:
            continue

        dt_ini = parse_data_filtro(row.get("DATA_INICIO", ""))
        if dt_ini is None or pd.isna(dt_ini):
            continue
        dt_ini = pd.Timestamp(dt_ini).normalize()

        dt_fim = parse_data_filtro(row.get("DATA_FIM", ""))
        if dt_fim is None or pd.isna(dt_fim):
            dias = pd.to_numeric(row.get("DIAS", 0), errors="coerce")
            try:
                dias = int(dias)
            except Exception:
                dias = 0
            if dias <= 0:
                continue
            dt_fim = dt_ini + pd.Timedelta(days=dias - 1)
        else:
            dt_fim = pd.Timestamp(dt_fim).normalize()

        if dt_fim < dt_ini:
            continue

        inicio_intersecao = max(dt_ini, ini_comp)
        fim_intersecao = min(dt_fim, fim_comp)
        if inicio_intersecao <= fim_intersecao:
            dias_intersecao = int((fim_intersecao - inicio_intersecao).days + 1)
            acumulado[mot] = acumulado.get(mot, 0) + dias_intersecao

    return acumulado


def filtrar_desclassificacoes_competencia(df_desclassificacoes: pd.DataFrame, data_inicio_comp=None, data_fim_comp=None) -> pd.DataFrame:
  """Retorna somente desclassificações lançadas dentro da competência 26-25.

  A competência é inclusiva no início e no fim. Registros antigos sem DATA_EVENTO
  são mantidos no histórico, mas não participam do cálculo mensal até receberem
  uma data, evitando que uma desclassificação de um mês seja carregada para outro.
  """
  if df_desclassificacoes is None or df_desclassificacoes.empty:
    return pd.DataFrame() if df_desclassificacoes is None else df_desclassificacoes.copy()
  df = df_desclassificacoes.copy()
  if data_inicio_comp is None or data_fim_comp is None or "DATA_EVENTO" not in df.columns:
    return df
  ini = pd.Timestamp(data_inicio_comp).normalize()
  fim = pd.Timestamp(data_fim_comp).normalize()
  datas = df["DATA_EVENTO"].apply(parse_data_filtro)
  mask = datas.notna() & (datas >= ini) & (datas <= fim)
  return df.loc[mask].copy()


def aplicar_regras_gerais(
    df_resumo_original: pd.DataFrame,
    df_ausencias: pd.DataFrame,
    df_desclassificacoes: pd.DataFrame,
    data_inicio_comp=None,
    data_fim_comp=None,
) -> pd.DataFrame:
  if df_resumo_original.empty:
    return df_resumo_original.copy()

  res = df_resumo_original.copy()

  motivos_iniciais = []
  for idx in res.index:
    st = res.at[idx, "STATUS_PREMIO"]
    if st == "DESCLASSIFICADO":
      motivos_iniciais.append(
          "Média de consumo abaixo do limite mínimo da categoria"
      )
    else:
      motivos_iniciais.append("Elegível / Em conformidade")
  res["MOTIVO_DESCLASSIFICACAO"] = motivos_iniciais

  if not df_ausencias.empty and "MOTORISTA" in df_ausencias.columns:
    if data_inicio_comp is not None and data_fim_comp is not None:
        soma_dias = _dias_ausencia_por_competencia(
            df_ausencias, data_inicio_comp, data_fim_comp
        )
    else:
        # Compatibilidade com chamadas antigas: soma total dos afastamentos.
        df_aus_tmp = df_ausencias.copy()
        df_aus_tmp["DIAS"] = pd.to_numeric(
            df_aus_tmp["DIAS"], errors="coerce"
        ).fillna(0)
        soma_dias = {
            DataUtils.normalizar_texto(k): int(v)
            for k, v in df_aus_tmp.groupby("MOTORISTA")["DIAS"].sum().to_dict().items()
        }

    res["DIAS_AUSENCIA"] = (
        res["MOTORISTA"].apply(DataUtils.normalizar_texto).map(soma_dias).fillna(0).astype(int)
    )
    # A régua de prêmio continua sendo baseada em 30 dias.
    # O diferencial é que os dias de afastamento agora pertencem somente à competência correta.
    res["DIAS_EFETIVOS"] = np.maximum(0, 30 - res["DIAS_AUSENCIA"])
    res["PREMIO"] = res.apply(
        lambda r: max(0.0, r["PREMIO_BRUTO"] * (r["DIAS_EFETIVOS"] / 30.0)),
        axis=1,
    )
  else:
    res["DIAS_AUSENCIA"] = 0
    res["DIAS_EFETIVOS"] = 30
    res["PREMIO"] = res["PREMIO_BRUTO"]

  # Desclassificações são eventos mensais: somente lançamentos da competência
  # atual podem afetar o prêmio. Isso impede que um evento de agosto permaneça
  # ativo na competência seguinte.
  df_desclassificacoes_comp = filtrar_desclassificacoes_competencia(
      df_desclassificacoes, data_inicio_comp, data_fim_comp
  )

  if (
      not df_desclassificacoes_comp.empty
      and "MOTORISTA" in df_desclassificacoes_comp.columns
  ):
    for idx in res.index:
      m_nome = res.at[idx, "MOTORISTA"]
      g = df_desclassificacoes_comp[df_desclassificacoes_comp["MOTORISTA"] == m_nome]
      if not g.empty:
        motivos_pilar1 = []
        diretos = g[g["TIPO_IMPACTO"] == "DESCLASSIFICADO"]
        if not diretos.empty:
          crit_limpos = [
              c.split("[")[0].strip() for c in diretos["CRITERIO"].unique()
          ]
          motivos_pilar1.append(f"Infração Pilar 1: {', '.join(crit_limpos)}")

        tot_pontos = pd.to_numeric(g["PONTOS"], errors="coerce").fillna(0).sum()
        if tot_pontos > 129:
          motivos_pilar1.append(
              f"Excesso de Pontos Pilar 1 ({int(tot_pontos)} pts - máx 129)"
          )

        if motivos_pilar1:
          res.at[idx, "PREMIO"] = 0.0
          res.at[idx, "STATUS_PREMIO"] = "DESCLASSIFICADO"

          mot_existente = res.at[idx, "MOTIVO_DESCLASSIFICACAO"]
          novo_mot = " | ".join(motivos_pilar1)
          if mot_existente and "Média" in mot_existente:
            res.at[idx, "MOTIVO_DESCLASSIFICACAO"] = (
                f"{mot_existente} + {novo_mot}"
            )
          else:
            res.at[idx, "MOTIVO_DESCLASSIFICACAO"] = novo_mot

  # Motorista INATIVO não participa do pagamento do prêmio.
  # O histórico continua no sistema, mas o valor a pagar é zerado.
  if "STATUS_MOTORISTA" in res.columns:
    inativos = (
        res["STATUS_MOTORISTA"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
        .eq("INATIVO")
    )
    if inativos.any():
      res.loc[inativos, "PREMIO"] = 0.0
      res.loc[inativos, "STATUS_PREMIO"] = "INATIVO"
      res.loc[inativos, "MOTIVO_DESCLASSIFICACAO"] = (
          "Motorista inativo - prêmio desconsiderado"
      )

  return res


# ================================================================
# GERADOR DE DATAFRAME EXCLUSIVO DO RH
# ================================================================
def _contagens_abastecimento_periodo():
  """Abastecimentos por motorista no período selecionado: total e pendentes de validação."""
  try:
    ab = globals().get("abastecimentos"); di = globals().get("dt_ini"); df_ = globals().get("dt_fim")
    if ab is None or ab.empty or di is None or df_ is None or "CONDUTOR_NORMALIZADO" not in ab.columns:
      return {}, {}
    d = pd.to_datetime(ab["DATA_FILTRO"], errors="coerce").dt.normalize()
    sub = ab.loc[(d >= pd.Timestamp(di)) & (d <= pd.Timestamp(df_))]
    nome = sub["CONDUTOR_NORMALIZADO"].fillna("").astype(str).str.strip().str.upper()
    tot = nome.value_counts().to_dict()
    pend = {}
    if "STATUS_VALIDACAO_MANUAL" in sub.columns:
      pend = nome[sub["STATUS_VALIDACAO_MANUAL"] == "PENDENTE"].value_counts().to_dict()
    return tot, pend
  except Exception:
    return {}, {}


def _motivo_sem_premio_linha(r, pend=None):
  """Explica por que o motorista (linha do resultado) ficou sem prêmio. Vazio se recebeu prêmio."""
  try:
    if float(pd.to_numeric(r.get("PREMIO", 0), errors="coerce") or 0) > 0:
      return ""
  except Exception:
    pass
  st_ = str(r.get("STATUS_PREMIO", "")).strip().upper()
  mot = str(r.get("MOTIVO_DESCLASSIFICACAO", "") or "").strip()
  if mot.upper().startswith("ELEGÍVEL") or mot.upper().startswith("ELEGIVEL"):
    mot = ""
  media = pd.to_numeric(r.get("MEDIA_CALCULADA"), errors="coerce")
  faixa = pd.to_numeric(r.get("MEDIA_FAIXA"), errors="coerce")
  if mot.startswith("Média de consumo abaixo") and pd.notna(media):
    mot = f"Média {media:.2f} km/L abaixo do mínimo da categoria" + (f" ({faixa:.2f} km/L)" if pd.notna(faixa) else "")
  if mot:
    texto = mot
  elif st_ == "SEM MEDIA":
    texto = "Sem média válida: sem consumo/KM válido na competência"
  elif st_ == "SEM FAIXA":
    texto = "Sem faixa de prêmio cadastrada para a categoria/base"
  elif st_ == "DESCLASSIFICADO":
    texto = "Desclassificado"
  else:
    dias_ef = pd.to_numeric(r.get("DIAS_EFETIVOS"), errors="coerce")
    bruto = pd.to_numeric(r.get("PREMIO_BRUTO"), errors="coerce")
    if pd.notna(dias_ef) and dias_ef <= 0:
      texto = "Ausência (férias/atestado) no período inteiro"
    elif pd.notna(bruto) and bruto > 0:
      texto = "Descontos (excesso de velocidade/jornada) zeraram o prêmio"
    else:
      texto = "Prêmio zerado pela faixa de consumo"
  if pend:
    n = int(pend.get(str(r.get("MOTORISTA", "")).strip().upper(), 0) or 0)
    if n:
      texto += f" · {n} abastecimento(s) aguardando validação"
  return texto


def _motivo_sem_resultado(nome_up, tot, pend):
  """Motorista ativo que nem aparece no resultado da competência."""
  n_pend = int(pend.get(nome_up, 0) or 0)
  n_tot = int(tot.get(nome_up, 0) or 0)
  if n_pend:
    return f"{n_pend} abastecimento(s) aguardando validação"
  if n_tot:
    return f"{n_tot} abastecimento(s) no período, sem consumo válido para calcular a média"
  return "Sem abastecimento na competência"


def tooltip_sem_premio_html(res_f):
  """Balão (ao passar o mouse) com os motoristas sem prêmio e o motivo."""
  try:
    df = res_f[pd.to_numeric(res_f["PREMIO"], errors="coerce").fillna(0) <= 0]
    if df.empty:
      return ""
    _tot, pend = _contagens_abastecimento_periodo()
    linhas = [f'<div class="tip-row"><b>{_esc(r["MOTORISTA"])}</b><span>{_esc(_motivo_sem_premio_linha(r, pend))}</span></div>'
              for _, r in df.sort_values("MOTORISTA").head(60).iterrows()]
    mais = f'<div class="tip-more">+{len(df) - 60} outros: veja o Relatório RH</div>' if len(df) > 60 else ""
    return '<div class="ov-tip"><div class="tip-title">Motoristas sem prêmio e o motivo</div>' + "".join(linhas) + mais + "</div>"
  except Exception:
    return ""


def gerar_tabela_rh(df_resumo: pd.DataFrame, filtros: dict = None) -> pd.DataFrame:
  """Gera o relatório do RH a partir do cadastro oficial completo.

  Regra: todo motorista ATIVO no cadastro oficial deve aparecer no RH,
  mesmo sem abastecimento, sem consumo válido, em férias ou atestado.
  Quando não houver prêmio calculado para a competência, o valor fica R$ 0,00.
  A filial e o código funcional vêm exclusivamente da Gestão de Cadastros.
  """
  colunas_saida = ["CÓDIGO FUNCIONAL", "NOME", "FILIAL", "VALOR PAGO", "MOTIVO SEM PRÊMIO"]

  try:
    cad_rh = (cadastro_all.copy() if isinstance(globals().get("cadastro_all"), pd.DataFrame)
              else cadastro.copy() if isinstance(globals().get("cadastro"), pd.DataFrame)
              else pd.DataFrame())
    if cad_rh.empty:
      return pd.DataFrame(columns=colunas_saida)

    # Somente motoristas ativos entram no RH. Férias/atestado não alteram o status cadastral.
    if "STATUS" in cad_rh.columns:
      cad_rh = cad_rh[
          cad_rh["STATUS"].fillna("ATIVO").astype(str).str.strip().str.upper().eq("ATIVO")
      ].copy()

    # Usuário de consulta vê somente os ativos da filial autorizada.
    if not is_admin and FILIAL_ACESSO not in ("", "TODAS") and "BASE_CADASTRO" in cad_rh.columns:
      cad_rh = cad_rh[
          cad_rh["BASE_CADASTRO"].apply(DataUtils.normalizar_texto) == FILIAL_ACESSO
      ].copy()

    # Filtros laterais (filial, motorista, categoria, placa) também valem para o RH
    restringir_por_resultado = False
    if filtros:
      f_fil = filtros.get("filial")
      if f_fil and f_fil != "TODAS" and "BASE_CADASTRO" in cad_rh.columns:
        cad_rh = cad_rh[cad_rh["BASE_CADASTRO"].apply(DataUtils.normalizar_texto) == DataUtils.normalizar_texto(f_fil)].copy()
      f_mot = filtros.get("motorista")
      if f_mot and f_mot != "TODOS":
        cad_rh = cad_rh[cad_rh["MOTORISTA_CADASTRO"].apply(DataUtils.normalizar_texto) == DataUtils.normalizar_texto(f_mot)].copy()
      f_cat = filtros.get("categoria")
      restringir_por_resultado = bool(str(filtros.get("placa") or "").strip()) or bool(f_cat and f_cat != "TODAS")

    cad_rh["_MOTORISTA_RH"] = cad_rh["MOTORISTA_CADASTRO"].apply(DataUtils.normalizar_texto)
    cad_rh = cad_rh[cad_rh["_MOTORISTA_RH"].ne("")].copy()
    cad_rh = cad_rh.drop_duplicates("_MOTORISTA_RH", keep="last")

    # Resultado da competência, quando existir. Ausentes do cálculo recebem zero.
    calc = df_resumo.copy() if isinstance(df_resumo, pd.DataFrame) else pd.DataFrame()
    if not calc.empty and "MOTORISTA" in calc.columns:
      calc["_MOTORISTA_RH"] = calc["MOTORISTA"].apply(DataUtils.normalizar_texto)
      if "PREMIO" not in calc.columns:
        calc["PREMIO"] = 0.0
      calc["PREMIO"] = pd.to_numeric(calc["PREMIO"], errors="coerce").fillna(0.0)
      # O prêmio já é o valor final após regras/descontos.
      premio_por_motorista = calc.groupby("_MOTORISTA_RH", as_index=False)["PREMIO"].sum()
    else:
      premio_por_motorista = pd.DataFrame(columns=["_MOTORISTA_RH", "PREMIO"])

    tot_ab, pend_ab = _contagens_abastecimento_periodo()
    motivos_calc = {}
    if not calc.empty and "_MOTORISTA_RH" in calc.columns:
      for chave_m, g_m in calc.groupby("_MOTORISTA_RH"):
        if g_m["PREMIO"].sum() <= 0:
          motivos_calc[chave_m] = _motivo_sem_premio_linha(g_m.iloc[0], pend_ab)

    if restringir_por_resultado:
      # Categoria/placa pertencem aos abastecimentos: só entram motoristas que aparecem no resultado filtrado
      cad_rh = cad_rh[cad_rh["_MOTORISTA_RH"].isin(set(premio_por_motorista["_MOTORISTA_RH"]))].copy()
    rh = cad_rh[["_MOTORISTA_RH", "MOTORISTA_CADASTRO", "BASE_CADASTRO", "CODIGO_FUNCIONAL"]].copy()
    rh = rh.merge(premio_por_motorista, on="_MOTORISTA_RH", how="left")
    rh["PREMIO"] = pd.to_numeric(rh["PREMIO"], errors="coerce").fillna(0.0)
    rh["CODIGO_FUNCIONAL"] = rh["CODIGO_FUNCIONAL"].fillna("").astype(str).str.strip()

    # Fallback somente para códigos já cadastrados no arquivo auxiliar durante a transição.
    codigos_fallback = carregar_codigos_funcionais()
    rh["CODIGO_FUNCIONAL"] = rh.apply(
        lambda r: r["CODIGO_FUNCIONAL"] if r["CODIGO_FUNCIONAL"] else codigos_fallback.get(r["_MOTORISTA_RH"], ""),
        axis=1,
    )

    def formatar_valor_pago(x):
      try:
        return f"R$ {float(x):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
      except Exception:
        return "R$ 0,00"

    out = pd.DataFrame({
        "CÓDIGO FUNCIONAL": rh["CODIGO_FUNCIONAL"],
        "NOME": rh["MOTORISTA_CADASTRO"],
        "FILIAL": rh["BASE_CADASTRO"].fillna("").astype(str),
        "VALOR PAGO": rh["PREMIO"].map(formatar_valor_pago),
        "MOTIVO SEM PRÊMIO": [
            "" if prem > 0 else (motivos_calc.get(k) or _motivo_sem_resultado(k, tot_ab, pend_ab))
            for k, prem in zip(rh["_MOTORISTA_RH"], rh["PREMIO"])
        ],
    })
    return out.sort_values(["FILIAL", "NOME"], kind="stable").reset_index(drop=True)
  except Exception as exc:
    print(f"Erro ao gerar tabela RH completa: {exc}")
    return pd.DataFrame(columns=colunas_saida)


def _valor_rh_float(v):
  try:
    return float(str(v).upper().replace("R$", "").replace(" ", "").replace(".", "").replace(",", "."))
  except Exception:
    return 0.0


def _rh_para_exportacao(df: pd.DataFrame, incluir_motivo: bool = True) -> pd.DataFrame:
  out = df.copy()
  if "VALOR PAGO" in out.columns:
    out["VALOR PAGO"] = out["VALOR PAGO"].map(lambda v: f"{_valor_rh_float(v):.2f}".replace(".", ","))
  if not incluir_motivo and "MOTIVO SEM PRÊMIO" in out.columns:
    out = out.drop(columns=["MOTIVO SEM PRÊMIO"])
  return out


def gerar_pdf_rh(df: pd.DataFrame, titulo: str, subtitulo: str, rodape: str) -> bytes:
  """PDF (A4 paisagem) do relatório do RH, sem dependências extras (usa matplotlib)."""
  import io, textwrap
  import matplotlib
  from matplotlib.backends.backend_pdf import PdfPages
  from matplotlib.figure import Figure
  cols = list(df.columns)
  pesos = {"CÓDIGO FUNCIONAL": 0.12, "NOME": 0.28, "FILIAL": 0.14, "VALOR PAGO": 0.12, "MOTIVO SEM PRÊMIO": 0.34}
  larg = np.array([pesos.get(c, 0.2) for c in cols], dtype=float)
  larg = larg / larg.sum()
  quebra = {"NOME": 34, "MOTIVO SEM PRÊMIO": 58, "FILIAL": 18}
  linhas = []
  for _, r in df.iterrows():
    cel = [textwrap.fill(str(r[c]), quebra.get(c, 40)) if str(r[c]) else "" for c in cols]
    linhas.append((cel, max(x.count("\n") + 1 for x in cel)))
  altura_util, alt_cab = 0.95, 0.045
  paginas, atual, acum = [], [], alt_cab
  for cel, n in linhas:
    h = 0.024 + 0.016 * (n - 1)
    if acum + h > altura_util and atual:
      paginas.append(atual); atual, acum = [], alt_cab
    atual.append((cel, h)); acum += h
  paginas.append(atual)
  buf = io.BytesIO()
  with PdfPages(buf) as pdf:
    for i, pag in enumerate(paginas):
      fig = Figure(figsize=(11.69, 8.27))
      fig.text(0.04, 0.95, titulo, fontsize=15, weight="bold", color="#17215C")
      fig.text(0.04, 0.925, subtitulo, fontsize=8.5, color="#555555")
      ax = fig.add_axes([0.04, 0.07, 0.92, 0.84]); ax.axis("off")
      tab = ax.table(cellText=[c for c, _ in pag] or [[""] * len(cols)], colLabels=cols, colWidths=list(larg), loc="upper left", cellLoc="left")
      tab.auto_set_font_size(False); tab.set_fontsize(7.5)
      for (rr, cc), cell in tab.get_celld().items():
        cell.set_edgecolor("#D0D5DD"); cell.set_linewidth(0.5)
        if rr == 0:
          cell.set_height(alt_cab); cell.set_facecolor("#17215C"); cell.get_text().set_color("white"); cell.get_text().set_weight("bold")
        else:
          cell.set_height(pag[rr - 1][1] if pag else 0.024)
          cell.set_facecolor("#F5F7FA" if rr % 2 == 0 else "white")
          if cols[cc] == "VALOR PAGO" and _valor_rh_float(cell.get_text().get_text()) == 0.0:
            cell.get_text().set_color("#C0392B"); cell.get_text().set_weight("bold")
      fig.text(0.04, 0.03, rodape, fontsize=8.5, weight="bold", color="#17215C")
      fig.text(0.96, 0.03, f"Página {i + 1}/{len(paginas)}", fontsize=8, ha="right", color="#555555")
      pdf.savefig(fig)
  return buf.getvalue()


def estilizar_rh_zerados(df: pd.DataFrame):
  """Destaca em vermelho os valores zerados no relatório RH."""
  if df is None or df.empty:
    return df

  def _zero(v):
    try:
      texto = str(v).strip().upper().replace("R$", "").replace(" ", "")
      texto = texto.replace(".", "").replace(",", ".")
      return float(texto) == 0.0
    except Exception:
      return False

  def _estilo(v):
    return "color: red; font-weight: 700" if _zero(v) else ""

  styler = df.style
  if "VALOR PAGO" in df.columns:
    styler = styler.map(_estilo, subset=["VALOR PAGO"])
  return styler


# ================================================================
# FILTRAGEM E RECÁLCULO DO DASHBOARD POR DATA E DEMAIS CRITÉRIOS
# ================================================================
def aplicar_filtros(
    dt_ini,
    dt_fim,
    motorista,
    placa,
    categoria,
    filial,
    df_ausencias,
    df_desclassificacoes,
    mapa_cat_custom=None,
):
  if mapa_cat_custom is None:
    mapa_cat_custom = carregar_categorias_customizadas()

  evt_f = eventos.copy()
  det_f = abastecimentos.copy()

  d_i = parse_data_filtro(dt_ini)
  d_f = parse_data_filtro(dt_fim)

  def aplicar_periodo(df):
    if df.empty:
      return df

    out = df.copy()
    if "DATA_FILTRO" in out.columns:
      datas = pd.to_datetime(out["DATA_FILTRO"], errors="coerce").dt.normalize()
    elif "DATA_NUM" in out.columns:
      datas = pd.to_datetime(out["DATA_NUM"], errors="coerce").dt.normalize()
    elif "DATA_ORIGINAL" in out.columns:
      datas = out["DATA_ORIGINAL"].apply(parse_data_filtro)
    else:
      return out

    mascara = datas.notna()

    if d_i is not None and pd.notna(d_i):
      ini = pd.Timestamp(d_i).normalize()
      mascara &= datas >= ini

    if d_f is not None and pd.notna(d_f):
      fim_exclusivo = pd.Timestamp(d_f).normalize() + pd.Timedelta(days=1)
      mascara &= datas < fim_exclusivo

    out["DATA_FILTRO"] = datas
    return out.loc[mascara].copy()

  evt_f = aplicar_periodo(evt_f)
  det_f = aplicar_periodo(det_f)

  if motorista and motorista != "TODOS":
    m_norm = DataUtils.normalizar_texto(motorista)
    evt_f = evt_f[
        evt_f["CONDUTOR_NORMALIZADO"]
        .apply(DataUtils.normalizar_texto)
        .str.contains(m_norm, na=False)
    ]
    det_f = det_f[
        det_f["CONDUTOR_NORMALIZADO"]
        .apply(DataUtils.normalizar_texto)
        .str.contains(m_norm, na=False)
    ]

  if placa and placa.strip():
    p_norm = DataUtils.padronizar_placa(placa)
    evt_f = evt_f[evt_f["PLACA_PADRONIZADA"] == p_norm]
    det_f = det_f[det_f["PLACA_PADRONIZADA"] == p_norm]

  if categoria and categoria != "TODAS":
    c_norm = DataUtils.normalizar_texto(categoria)
    evt_f = evt_f[evt_f["TIPO_CALCULO"] == c_norm]
    det_f = det_f[
        det_f["TIPO"]
        .fillna("")
        .replace({"TOCO": "TRUCK"})
        .apply(DataUtils.normalizar_texto)
        == c_norm
    ]

  if filial and filial != "TODAS":
    f_norm = DataUtils.normalizar_texto(filial)
    mapa_filial = {}
    if not cadastro.empty:
      cad_tmp = cadastro.copy()
      for _, row in cad_tmp.iterrows():
        chave = DataUtils.normalizar_texto(row.get("MOTORISTA_CADASTRO", ""))
        base = DataUtils.normalizar_texto(row.get("BASE_CADASTRO", ""))
        if chave:
          mapa_filial[chave] = base

    evt_f = evt_f[
        evt_f["CONDUTOR_NORMALIZADO"].map(
            lambda x: mapa_filial.get(DataUtils.normalizar_texto(x), "")
        )
        == f_norm
    ]
    det_f = det_f[
        det_f["CONDUTOR_NORMALIZADO"].map(
            lambda x: mapa_filial.get(DataUtils.normalizar_texto(x), "")
        )
        == f_norm
    ]

  resumo_periodo = engine.calcular_premios(
      evt_f, precos, cadastro, categorias_customizadas=mapa_cat_custom
  )
  res_f = aplicar_regras_gerais(
      resumo_periodo,
      df_ausencias,
      df_desclassificacoes,
      data_inicio_comp=d_i,
      data_fim_comp=d_f,
  )

  df_multi, mots_multi = gerar_dados_multiplas_placas(evt_f)

  tot_premio = (
      float(res_f["PREMIO"].sum())
      if (not res_f.empty and "PREMIO" in res_f.columns)
      else 0.0
  )
  if pd.isna(tot_premio):
    tot_premio = 0.0

  tot_km = (
      float(res_f["KM_TOTAL"].sum())
      if (not res_f.empty and "KM_TOTAL" in res_f.columns)
      else 0.0
  )
  if pd.isna(tot_km):
    tot_km = 0.0

  tot_litros = (
      float(res_f["LITROS_TOTAL"].sum())
      if (not res_f.empty and "LITROS_TOTAL" in res_f.columns)
      else 0.0
  )
  if pd.isna(tot_litros):
    tot_litros = 0.0

  tot_gasto_combustivel = (
      float(det_f["VALOR_NUM"].sum())
      if (not det_f.empty and "VALOR_NUM" in det_f.columns)
      else 0.0
  )
  if pd.isna(tot_gasto_combustivel):
    tot_gasto_combustivel = 0.0

  tot_media_geral = (tot_km / tot_litros) if tot_litros > 0 else 0.0
  if pd.isna(tot_media_geral):
    tot_media_geral = 0.0

  # KPI de motoristas: fonte exclusiva = cadastro oficial completo.
  # Não depende de abastecimento, consumo, férias, atestado ou prêmio calculado.
  cad_kpi = cadastro_all.copy() if isinstance(globals().get("cadastro_all"), pd.DataFrame) else (cadastro.copy() if isinstance(cadastro, pd.DataFrame) else pd.DataFrame())
  if not is_admin and FILIAL_ACESSO not in ("", "TODAS"):
    cad_kpi = cad_kpi[
        cad_kpi["BASE_CADASTRO"].apply(DataUtils.normalizar_texto) == FILIAL_ACESSO
    ].copy()
  if not cad_kpi.empty:
    if "STATUS" in cad_kpi.columns:
      cad_kpi = cad_kpi[
          cad_kpi["STATUS"].fillna("ATIVO").astype(str).str.strip().str.upper().eq("ATIVO")
      ].copy()
    if motorista and motorista != "TODOS":
      m_kpi = DataUtils.normalizar_texto(motorista)
      cad_kpi = cad_kpi[
          cad_kpi["MOTORISTA_CADASTRO"].apply(DataUtils.normalizar_texto) == m_kpi
      ]
    if filial and filial != "TODAS" and (is_admin or FILIAL_ACESSO in ("", "TODAS")):
      f_kpi = DataUtils.normalizar_texto(filial)
      cad_kpi = cad_kpi[
          cad_kpi["BASE_CADASTRO"].apply(DataUtils.normalizar_texto) == f_kpi
      ]
    tot_mots = int(cad_kpi["MOTORISTA_CADASTRO"].nunique())
  else:
    tot_mots = 0

  res_view = res_f.copy()
  if not res_view.empty:

    def fmt_premio(x):
      if pd.isna(x):
        return "R$ 0,00"
      try:
        return (
            f"R$ {float(x):,.2f}".replace(",", "X")
            .replace(".", ",")
            .replace("X", ".")
        )
      except Exception:
        return "R$ 0,00"

    def fmt_media(x):
      if pd.isna(x):
        return "-"
      try:
        return f"{float(x):.2f}".replace(".", ",")
      except Exception:
        return str(x)

    if "PREMIO" in res_view.columns:
      res_view["PREMIO"] = res_view["PREMIO"].map(fmt_premio)
    if "PREMIO_BRUTO" in res_view.columns:
      res_view["PREMIO_BRUTO"] = res_view["PREMIO_BRUTO"].map(fmt_premio)
    if "MEDIA_CALCULADA" in res_view.columns:
      res_view["MEDIA_CALCULADA"] = res_view["MEDIA_CALCULADA"].map(fmt_media)
    if "MEDIA_FAIXA" in res_view.columns:
      res_view["MEDIA_FAIXA"] = res_view["MEDIA_FAIXA"].map(fmt_media)

  col_data_detalhe = (
      "DATA_FILTRO" if "DATA_FILTRO" in det_f.columns else "DATA_NUM"
  )
  det_view = det_f.sort_values(
      [col_data_detalhe, "_ORDEM_ORIGINAL"], kind="stable"
  ).copy()
  det_view = det_view.drop(
      columns=[c for c in ["_DATA_ORDENACAO"] if c in det_view.columns],
      errors="ignore",
  )

  rh_view = gerar_tabela_rh(res_f)

  f_premio = (
      f"R$ {tot_premio:,.2f}".replace(",", "X")
      .replace(".", ",")
      .replace("X", ".")
  )
  f_gasto_comb = (
      f"R$ {tot_gasto_combustivel:,.2f}".replace(",", "X")
      .replace(".", ",")
      .replace("X", ".")
  )
  f_km = (
      f"{tot_km:,.1f} km".replace(",", "X")
      .replace(".", ",")
      .replace("X", ".")
  )
  f_litros = (
      f"{tot_litros:,.1f} L".replace(",", "X")
      .replace(".", ",")
      .replace("X", ".")
  )
  f_media = f"{tot_media_geral:.2f} km/L".replace(".", ",")
  f_mots = f"{tot_mots}"

  dropdown_mots_multi = mots_multi if mots_multi else ["NENHUM MOTORISTA"]

  return (
      f_premio,
      f_gasto_comb,
      f_km,
      f_litros,
      f_media,
      f_mots,
      res_view,
      rh_view,
      det_view,
      df_multi,
      dropdown_mots_multi,
      res_f,
  )


# ================================================================
# GERADOR DE RECIBOS DE PREMIAÇÃO
# ================================================================
LOGO_CIAPETRO_B64 = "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"


def gerar_html_unico_recibo(
    row_data: pd.Series,
    motorista_sel: str,
    periodo_ini: str,
    periodo_fim: str,
    fator_c: str,
) -> str:
  base_val = row_data.get("BASE", "")
  if pd.isna(base_val) or str(base_val).strip() == "":
    base_val = "CIANORTE"

  tipo_val = row_data.get("CATEGORIA", "")

  km_raw = row_data.get("KM_CAT", row_data.get("KM_TOTAL", 0))
  try:
    km_val = (
        "0" if pd.isna(km_raw) else f"{float(km_raw):,.0f}".replace(",", ".")
    )
  except Exception:
    km_val = "0"

  dias_ef = row_data.get("DIAS_EFETIVOS", 30)
  dias_efetivos_val = 30 if pd.isna(dias_ef) else int(dias_ef)

  media_raw = row_data.get("MEDIA_CALCULADA", np.nan)
  if pd.isna(media_raw):
    media_val = "-"
  else:
    try:
      media_val = f"{float(media_raw):.2f}".replace(".", ",")
    except Exception:
      media_val = str(media_raw)

  premio_raw = row_data.get("PREMIO", 0.0)
  premio_float = 0.0 if pd.isna(premio_raw) else float(premio_raw)
  val_total_str = (
      f"R$ {premio_float:,.2f}".replace(",", "X")
      .replace(".", ",")
      .replace("X", ".")
  )

  eventos_jornada = int(pd.to_numeric(row_data.get("EVENTOS_CONTROLE_JORNADA", 0), errors="coerce") or 0)
  eventos_excesso = int(pd.to_numeric(row_data.get("EVENTOS_EXCESSO_VELOCIDADE", 0), errors="coerce") or 0)
  desconto_jornada = float(pd.to_numeric(row_data.get("DESCONTO_CONTROLE_JORNADA", 0), errors="coerce") or 0)
  desconto_excesso = float(pd.to_numeric(row_data.get("DESCONTO_EXCESSO_VELOCIDADE", 0), errors="coerce") or 0)
  total_controles = eventos_jornada + eventos_excesso
  valor_total_controles = desconto_jornada + desconto_excesso
  percentual_controles = (100.0 if eventos_excesso > 30 else 0.0)
  valor_total_controles_str = (
      f"R$ {valor_total_controles:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
  )

  motivo_descl = row_data.get(
      "MOTIVO_DESCLASSIFICACAO", "Elegível / Em conformidade"
  )
  if pd.isna(motivo_descl) or not str(motivo_descl).strip():
    motivo_descl = "Elegível / Em conformidade"

  status_premio = row_data.get("STATUS_PREMIO", "OK")
  eh_desclassificado = (status_premio == "DESCLASSIFICADO") or (
      premio_float == 0.0 and motivo_descl != "Elegível / Em conformidade"
  )

  bg_motivo = "#FEE2E2" if eh_desclassificado else "#FFFFFF"
  fg_motivo = "#991B1B" if eh_desclassificado else "#000000"
  hdr_motivo_bg = "#EF4444" if eh_desclassificado else "#D0E0F0"
  hdr_motivo_fg = "#FFFFFF" if eh_desclassificado else "#000000"

  motorista_h = _html.escape(str(motorista_sel))
  base_h = _html.escape(str(base_val))
  tipo_h = _html.escape(str(tipo_val if not pd.isna(tipo_val) else ""))
  motivo_h = _html.escape(str(motivo_descl))
  pontos_neg = int(pd.to_numeric(row_data.get("PONTOS_NEGATIVOS", 0), errors="coerce") or 0)
  cor_motivo = "#B91C1C" if eh_desclassificado else "#1F2937"
  indicadores = [
      ("KM rodado", km_val), ("Média", media_val), ("Fator de carga", fator_c), ("Outros controles", "0"),
      ("Jornada", eventos_jornada), ("Excesso de velocidade", eventos_excesso), ("Pontos negativos", pontos_neg),
  ]
  linhas_ind = "".join(
      f'<tr style="background:{"#F5F7FA" if i % 2 else "#FFFFFF"};"><td style="padding:8px 12px;border:1px solid #D9E0EA;width:58%;">{_html.escape(str(a))}</td>'
      f'<td style="padding:8px 12px;border:1px solid #D9E0EA;">{_html.escape(str(b))}</td></tr>'
      for i, (a, b) in enumerate(indicadores)
  )
  linhas_ind += (
      f'<tr style="background:{"#FEF2F2" if eh_desclassificado else "#F5F7FA"};"><td style="padding:8px 12px;border:1px solid #D9E0EA;">Motivo de desclassificação</td>'
      f'<td style="padding:8px 12px;border:1px solid #D9E0EA;color:{cor_motivo};font-weight:{"700" if eh_desclassificado else "400"};">{motivo_h}</td></tr>'
  )
  rotulo = 'style="background:#E8F0F8;color:#17215C;font-weight:700;padding:9px 12px;border:1px solid #D9E0EA;width:30%;font-size:12px;"'
  valor = 'style="padding:9px 12px;border:1px solid #D9E0EA;font-size:13px;"'
  return f"""
    <div class="recibo-card" style="background:#FFFFFF;padding:26px 30px 18px 30px;max-width:700px;margin:0 auto 20px auto;font-family:Arial,Helvetica,sans-serif;color:#1F2937;border:1px solid #CBD5E1;border-radius:10px;box-sizing:border-box;">
      <div style="text-align:center;">
        <img src="data:image/png;base64,{LOGO_CIAPETRO_B64}" alt="Ciapetro" style="width:190px;height:auto;display:inline-block;">
        <div style="font-size:23px;font-weight:800;color:#17215C;margin-top:10px;letter-spacing:.3px;">DEMONSTRATIVO DE PREMIAÇÃO</div>
        <div style="font-size:11px;color:#6B7280;margin-top:3px;">COMPETÊNCIA: {periodo_ini} A {periodo_fim}</div>
      </div>
      <div style="height:3px;background:#FFD400;margin:12px 0 14px 0;"></div>

      <div style="font-size:12px;font-weight:800;color:#17215C;margin-bottom:6px;">IDENTIFICAÇÃO DO MOTORISTA</div>
      <table style="width:100%;border-collapse:collapse;">
        <tr><td {rotulo}>MOTORISTA</td><td {valor}>{motorista_h}</td></tr>
        <tr><td {rotulo}>FILIAL</td><td {valor}>{base_h}</td></tr>
        <tr><td {rotulo}>CATEGORIA</td><td {valor}>{tipo_h}</td></tr>
        <tr><td {rotulo}>DIAS EFETIVOS</td><td {valor}>{dias_efetivos_val}</td></tr>
      </table>

      <div style="font-size:12px;font-weight:800;color:#17215C;margin:16px 0 6px 0;">INDICADORES DE DESEMPENHO</div>
      <table style="width:100%;border-collapse:collapse;font-size:12px;">
        <tr style="background:#172A6B;color:#FFFFFF;"><th style="text-align:left;padding:9px 12px;border:1px solid #172A6B;">INDICADOR</th><th style="text-align:left;padding:9px 12px;border:1px solid #172A6B;">RESULTADO</th></tr>
        {linhas_ind}
      </table>

      <div style="background:#0B80B5;color:#FFFFFF;text-align:center;padding:14px 10px 16px 10px;margin-top:16px;-webkit-print-color-adjust:exact;print-color-adjust:exact;">
        <div style="font-size:12px;font-weight:800;letter-spacing:.4px;">VALOR TOTAL DA PREMIAÇÃO</div>
        <div style="font-size:32px;font-weight:800;margin-top:8px;">{val_total_str}</div>
      </div>

      <div style="font-size:12px;font-weight:800;color:#17215C;margin:16px 0 4px 0;">DECLARAÇÃO</div>
      <div style="font-size:11px;line-height:1.45;color:#1F2937;">Declaro que conferi as informações apresentadas neste demonstrativo e estou ciente dos critérios estabelecidos na Política de Premiação dos Motoristas.</div>

      <table style="width:100%;border-collapse:collapse;margin-top:34px;">
        <tr>
          <td style="width:50%;border-top:1.5px solid #6B7280;padding-top:3px;font-size:10px;color:#6B7280;">Assinatura do motorista</td>
          <td style="width:4%;"></td>
          <td style="width:46%;border-top:1.5px solid #6B7280;padding-top:3px;font-size:10px;color:#6B7280;">Local e data</td>
        </tr>
        <tr><td style="padding-top:5px;font-size:11px;font-weight:800;">{motorista_h}</td><td></td><td></td></tr>
      </table>

      <div style="font-size:10px;color:#6B7280;margin-top:12px;">Documento referente à competência de {periodo_ini} a {periodo_fim}.</div>
      <div style="height:3px;background:#FFD400;margin:16px 0 6px 0;"></div>
      <div style="text-align:center;font-size:10px;color:#6B7280;">CIAPETRO &nbsp;|&nbsp; DEMONSTRATIVO DE PREMIAÇÃO</div>
    </div>
    """


def gerar_recibos_lote(
    filial_sel: str,
    motorista_sel: str,
    periodo_ini: str,
    periodo_fim: str,
    fator_c: str,
    df_resumo: pd.DataFrame,
) -> str:
  if not motorista_sel or motorista_sel in ("SELECIONE...", ""):
    return (
        "<div style='text-align: center; padding: 40px; color: #64748B; "
        "font-size: 15px;'>👉 Por favor, selecione um motorista ou a opção de "
        "TODOS DA FILIAL para gerar os recibos.</div>"
    )

  res_f = df_resumo.copy()

  if "STATUS_MOTORISTA" in res_f.columns:
    res_f = res_f[res_f["STATUS_MOTORISTA"] == "ATIVO"]

  if str(motorista_sel).startswith("TODOS"):
    if filial_sel and filial_sel != "TODAS":
      f_norm = DataUtils.normalizar_texto(filial_sel)
      res_f = res_f[res_f["BASE"].apply(DataUtils.normalizar_texto) == f_norm]

    lista_mots = sorted(list(res_f["MOTORISTA"].dropna().unique()))
    if not lista_mots:
      return (
          f"<div style='text-align: center; padding: 40px; color:"
          f" #EF4444;'>Nenhum motorista encontrado na filial '{filial_sel}'.</div>"
      )
  else:
    lista_mots = [motorista_sel]

  recibos_html = []

  cards_html = []
  for m_nome in lista_mots:
    row = res_f[res_f["MOTORISTA"] == m_nome].copy()
    if not row.empty:
      # O recibo usa o resultado final consolidado do motorista.
      # Se houver duplicidade residual, prioriza o registro com maior prêmio e
      # status final de cálculo, evitando pegar uma linha intermediária.
      if "PREMIO" in row.columns:
        row["_PREMIO_NUM"] = pd.to_numeric(row["PREMIO"], errors="coerce").fillna(0.0)
        row = row.sort_values(["_PREMIO_NUM"], ascending=False)
      card_html = gerar_html_unico_recibo(
          row.iloc[0], m_nome, periodo_ini, periodo_fim, fator_c
      )
      cards_html.append(card_html)

  if not cards_html:
    return (
        "<div style='text-align: center; padding: 40px; color: #64748B;'>👉"
        " Nenhum recibo gerado (verifique se o motorista selecionado está"
        " Inativo).</div>"
    )

  cards = "".join(cards_html)
  cards_b64 = base64.b64encode(cards.encode("utf-8")).decode("ascii")
  controls_html = f"""
    <div class="no-print" style="background:#F8FAFC;border:1px solid #CBD5E1;padding:12px 18px;border-radius:10px;margin-bottom:18px;display:flex;justify-content:space-between;align-items:center;gap:16px;">
      <div style="font-size:14px;font-weight:700;color:#17215C;">📄 {len(lista_mots)} recibo(s) pronto(s)</div>
      <button id="printRecibosBtn" style="background:#17215C;color:#FFFFFF;border:0;padding:10px 18px;border-radius:8px;font-weight:800;cursor:pointer;font-size:13px;">🖨️ Imprimir recibo(s)</button>
    </div>
    <script>
    (() => {{
      const btn = document.getElementById('printRecibosBtn');
      if (!btn) return;
      const b64 = '{cards_b64}';
      btn.addEventListener('click', () => {{
        const bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
        const html = new TextDecoder('utf-8').decode(bytes);
        const w = window.open('', '_blank', 'width=1000,height=800');
        if (!w) {{
          alert('O navegador bloqueou a janela de impressão. Libere os pop-ups para este site e tente novamente.');
          return;
        }}
        w.document.open();
        w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Recibos de Premiação</title><style>
          @page {{ size:A4; margin:10mm; }}
          * {{ -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }}
          html,body {{ margin:0; padding:0; background:#fff; color:#000; font-family:Arial,sans-serif; }}
          .recibo-container {{ width:100%; }}
          .recibo-card {{ break-after:page; page-break-after:always; box-shadow:none !important; margin:0 auto !important; }}
          .recibo-card:last-child {{ break-after:auto; page-break-after:auto; }}
        </style></head><body><div class="recibo-container">${{html}}</div><script>window.onload=()=>{{setTimeout(()=>window.print(),350);}}<\/script></body></html>`);
        w.document.close();
        w.focus();
      }});
    }})();
    </script>
  """
  return controls_html + "<div class='recibo-container' style='display:flex;flex-direction:column;gap:30px;'>" + cards + "</div>"



st.set_page_config(page_title="SISTEMA DE GERENCIAMENTO DE PREMIAÇÃO - TRANSPORTE", page_icon="🚚", layout="wide", initial_sidebar_state="expanded")

# ================================================================
# SISTEMA DE TEMAS VISUAIS (seletor estilo sistemas corporativos)
# ================================================================
import json as _json
import html as _html

TEMA_PADRAO = "dinamico"
ARQUIVO_TEMAS_USUARIOS = os.path.join(DATA_DIR, "temas_usuarios.json")

TEMAS = {
    "dinamico": {
        "nome": "Dinâmico", "icone": "⚡",
        "desc": "Escuro com acentos vivos e cartões coloridos (visual do Robô Fiscal).",
        "scheme": "dark",
        "bg": "radial-gradient(ellipse at 8% 0%, rgba(56,189,248,.11), transparent 36%), radial-gradient(ellipse at 96% 4%, rgba(167,139,250,.11), transparent 32%), #0a1020",
        "bg_solid": "#0a1020", "side": "#0b1325",
        "surface": "#101a2e", "surface2": "#14223c", "line": "#25364f",
        "text": "#eaf1ff", "muted": "#8fa3c0",
        "accent": "#38bdf8", "tab": "#f59e0b",
        "k": ["#38bdf8", "#22c55e", "#f59e0b", "#a78bfa", "#ef4444", "#22d3ee"],
        "hero": "linear-gradient(110deg,#14223c 0%,#101a2e 60%,#122238 100%)",
        "hero_text": "#f4f8ff", "hero_muted": "#9fb4d2",
        "input": "#0c1628", "btn": "#16253f", "btn_text": "#eaf1ff", "btn_hover": "#1d3556",
        "shadow": "0 8px 26px rgba(0,0,0,.32)", "radius": "16px", "lift": "-3px",
        "periodo_bg": "linear-gradient(135deg,#38bdf8,#818cf8)", "periodo_text": "#04111f",
        "logo_bg": "linear-gradient(145deg,#38bdf8,#6366f1)",
        "chart": ["#38bdf8", "#22c55e", "#f59e0b", "#a78bfa", "#ef4444", "#22d3ee"],
    },
    "azul": {
        "nome": "Azul Ciapetro", "icone": "🔷",
        "desc": "Identidade da Ciapetro: azul-marinho, azul ciano e amarelo.",
        "scheme": "dark",
        "bg": "linear-gradient(160deg,#0a1140 0%,#0f1950 55%,#091037 100%)",
        "bg_solid": "#0a1140", "side": "#09103a",
        "surface": "#141f66", "surface2": "#1a2776", "line": "#2d3d9a",
        "text": "#f2f6ff", "muted": "#a9b8f0",
        "accent": "#0099DA", "tab": "#FFD400",
        "k": ["#2bb5f0", "#35d08a", "#FFD400", "#8d9bff", "#ff6b7a", "#5fd4ff"],
        "hero": "linear-gradient(110deg,#17215C 0%,#0b5f9e 100%)",
        "hero_text": "#ffffff", "hero_muted": "#c9d8ff",
        "input": "#0e1752", "btn": "#0099DA", "btn_text": "#ffffff", "btn_hover": "#14aef5",
        "shadow": "0 8px 24px rgba(3,8,40,.38)", "radius": "14px", "lift": "-2px",
        "periodo_bg": "#FFD400", "periodo_text": "#000000",
        "logo_bg": "linear-gradient(145deg,#FFD400,#e0a800)",
        "chart": ["#0099DA", "#FFD400", "#5fd4ff", "#8d9bff", "#35d08a", "#ff9f43"],
    },
    "black": {
        "nome": "Black", "icone": "🌑",
        "desc": "Preto puro, minimalista, com destaque dourado.",
        "scheme": "dark",
        "bg": "#050505", "bg_solid": "#050505", "side": "#0b0b0b",
        "surface": "#111111", "surface2": "#181818", "line": "#262626",
        "text": "#f5f5f5", "muted": "#9b9b9b",
        "accent": "#e5e5e5", "tab": "#facc15",
        "k": ["#e5e5e5", "#4ade80", "#facc15", "#c084fc", "#f87171", "#67e8f9"],
        "hero": "linear-gradient(110deg,#171717 0%,#0e0e0e 100%)",
        "hero_text": "#ffffff", "hero_muted": "#a8a8a8",
        "input": "#0d0d0d", "btn": "#1c1c1c", "btn_text": "#f5f5f5", "btn_hover": "#2a2a2a",
        "shadow": "0 6px 18px rgba(0,0,0,.6)", "radius": "10px", "lift": "-1px",
        "periodo_bg": "#facc15", "periodo_text": "#000000",
        "logo_bg": "linear-gradient(145deg,#facc15,#d97706)",
        "chart": ["#e5e5e5", "#facc15", "#4ade80", "#c084fc", "#f87171", "#67e8f9"],
    },
    "tradicional": {
        "nome": "Tradicional", "icone": "🏢",
        "desc": "Claro e sóbrio, no padrão dos sistemas corporativos clássicos.",
        "scheme": "light",
        "bg": "#f2f4f8", "bg_solid": "#f2f4f8", "side": "#ffffff",
        "surface": "#ffffff", "surface2": "#f6f8fc", "line": "#d7dfeb",
        "text": "#172033", "muted": "#5d6b82",
        "accent": "#1d4ed8", "tab": "#17215C",
        "k": ["#1d4ed8", "#15803d", "#b45309", "#6d28d9", "#b91c1c", "#0e7490"],
        "hero": "linear-gradient(110deg,#17215C 0%,#1e3a8a 100%)",
        "hero_text": "#ffffff", "hero_muted": "#c9d6f5",
        "input": "#ffffff", "btn": "#17215C", "btn_text": "#ffffff", "btn_hover": "#24348a",
        "shadow": "0 2px 8px rgba(16,24,40,.08)", "radius": "8px", "lift": "0px",
        "periodo_bg": "#17215C", "periodo_text": "#ffffff",
        "logo_bg": "linear-gradient(145deg,#FFD400,#E1B700)",
        "chart": ["#17215C", "#0099DA", "#E1B700", "#1F5F8B", "#D59A00", "#D66D00"],
    },
}

# Cores "antigas" dos gráficos -> posição na paleta do tema ativo
_MAPA_COR_GRAFICO = {"#17215C": 0, "#0099DA": 1, "#E1B700": 2, "#1F5F8B": 3, "#D59A00": 4, "#D66D00": 5}


def _carregar_temas_usuarios():
    try:
        with open(ARQUIVO_TEMAS_USUARIOS, "r", encoding="utf-8") as f:
            dados = _json.load(f)
        return dados if isinstance(dados, dict) else {}
    except Exception:
        return {}


def _salvar_tema_usuario(usuario, tema):
    if not usuario:
        return
    try:
        dados = _carregar_temas_usuarios()
        dados[str(usuario)] = tema
        os.makedirs(os.path.dirname(ARQUIVO_TEMAS_USUARIOS) or ".", exist_ok=True)
        with open(ARQUIVO_TEMAS_USUARIOS, "w", encoding="utf-8") as f:
            _json.dump(dados, f, ensure_ascii=False, indent=2)
        remoto_enviar_arquivo(ARQUIVO_TEMAS_USUARIOS)
    except Exception as exc:
        print(f"Não foi possível salvar o tema do usuário: {exc}")


if "tema" not in st.session_state or st.session_state.get("tema") not in TEMAS:
    st.session_state["tema"] = TEMA_PADRAO


def _tema_atual():
    return TEMAS.get(st.session_state.get("tema", TEMA_PADRAO), TEMAS[TEMA_PADRAO])


def _tc(cor):
    """Converte a cor antiga de um gráfico para a paleta do tema ativo."""
    t = _tema_atual()
    idx = _MAPA_COR_GRAFICO.get(str(cor).upper())
    return t["chart"][idx] if idx is not None else cor


def _card_bg(fig):
    """Desenha o fundo arredondado (cartão) atrás de um gráfico matplotlib."""
    from matplotlib.patches import FancyBboxPatch
    t = _tema_atual()
    w, h = fig.get_size_inches()
    patch = FancyBboxPatch(
        (0.004, 0.006), 0.992, 0.988,
        boxstyle="round,pad=0,rounding_size=0.028", mutation_aspect=w / h,
        transform=fig.transFigure, facecolor=t["surface"], edgecolor=t["line"],
        linewidth=1.0, zorder=-100,
    )
    fig.add_artist(patch)


_CSS_TEMA_BASE = """
.stApp{background:var(--bg-img);color:var(--text);}
.block-container{max-width:1840px;padding-top:2.6rem;padding-bottom:2rem;}
header[data-testid="stHeader"]{background:transparent;}
.stApp p,.stApp label,.stApp li,.stApp span{color:var(--text);}
.stMarkdown h1,.stMarkdown h2,.stMarkdown h3,.stMarkdown h4{color:var(--text);letter-spacing:-.3px;}
small,.stCaption,[data-testid="stCaptionContainer"],[data-testid="stCaptionContainer"] *{color:var(--muted)!important;}
a{color:var(--accent)!important;}
hr{border-color:var(--line)!important;}
:focus-visible{outline-color:var(--accent)!important;}

/* ---------- Barra lateral ---------- */
section[data-testid="stSidebar"]{background:var(--side);border-right:1px solid var(--line);}
section[data-testid="stSidebar"] *{color:var(--text)!important;}
section[data-testid="stSidebar"] .stSelectbox label,section[data-testid="stSidebar"] .stTextInput label{
  color:var(--muted)!important;font-size:.76rem!important;font-weight:750!important;letter-spacing:.25px;}
section[data-testid="stSidebar"] hr{border-color:var(--line)!important;}
section[data-testid="stSidebar"] .side-user{background:var(--surface2);border:1px solid var(--line);
  border-radius:12px;padding:10px 12px;margin-bottom:12px;}
section[data-testid="stSidebar"] .side-user .su-name{font-weight:850;color:var(--tab)!important;}
section[data-testid="stSidebar"] .side-user .su-line{font-size:12px;color:var(--muted)!important;}
section[data-testid="stSidebar"] .side-periodo{background:var(--periodo-bg);border-radius:12px;
  padding:11px 12px;margin:8px 0 14px;box-shadow:var(--shadow);}
section[data-testid="stSidebar"] .side-periodo *{color:var(--periodo-text)!important;}
section[data-testid="stSidebar"] .side-periodo .sp-l{font-size:11px;font-weight:850;letter-spacing:.5px;opacity:.85;}
section[data-testid="stSidebar"] .side-periodo .sp-v{font-size:15px;font-weight:900;}

/* ---------- Cabeçalho (hero) ---------- */
.hero{background:var(--hero);border:1px solid var(--line);border-radius:var(--radius);
  padding:16px 22px;margin:0 0 6px;box-shadow:var(--shadow);}
.logo-bar{display:flex;align-items:center;gap:16px;}
.logo{width:54px;height:54px;flex:0 0 54px;border-radius:calc(var(--radius) - 2px);background:var(--logo-bg);
  display:flex;align-items:center;justify-content:center;font-size:27px;
  box-shadow:0 6px 18px rgba(0,0,0,.28),inset 0 1px 0 rgba(255,255,255,.3);}
.hero-title{display:flex;align-items:center;gap:12px;flex-wrap:wrap;}
.stApp .hero h1{margin:0!important;padding:0!important;font-size:1.3rem;font-weight:850;
  letter-spacing:-.5px;line-height:1.15;color:var(--hero-text);}
.stApp .hero .hero-badge{display:inline-flex;align-items:center;gap:6px;font-size:.72rem;font-weight:800;
  padding:3px 10px;border-radius:999px;color:var(--hero-text);
  background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.22);}
.hero-meta{display:flex;flex-wrap:wrap;gap:6px 20px;margin-top:8px;}
.stApp .hero .chip{font-size:.78rem;color:var(--hero-muted);}
.stApp .hero .chip b{color:var(--hero-text);font-weight:800;}

/* ---------- Seletor de tema (ícone) ---------- */
[data-testid="stPopover"] button{background:var(--surface);border:1px solid var(--line);border-radius:12px;
  color:var(--text)!important;font-weight:750;min-height:44px;box-shadow:var(--shadow);transition:all .15s ease;}
[data-testid="stPopover"] button *{color:var(--text)!important;}
[data-testid="stPopover"] button:hover{border-color:var(--accent);transform:translateY(-1px);}
[data-testid="stPopoverBody"],div[data-baseweb="popover"] > div{background:var(--surface2)!important;
  border:1px solid var(--line);border-radius:14px;}
.tema-dots{display:flex;gap:5px;margin:2px 0 8px;}
.tema-dots i{width:16px;height:16px;border-radius:50%;display:inline-block;border:1px solid rgba(128,128,128,.35);}

/* ---------- Abas (estilo painel corporativo) ---------- */
.stTabs [data-baseweb="tab-list"]{gap:2px;background:transparent;padding:0;border-bottom:1px solid var(--line);margin-bottom:14px;}
.stTabs [data-baseweb="tab"]{height:auto;padding:11px 16px;background:transparent;border-radius:0;border:0;color:var(--muted);transition:all .15s ease;}
.stTabs [data-baseweb="tab"] p{color:inherit!important;font-weight:650;font-size:.92rem;}
.stTabs [data-baseweb="tab"]:hover{color:var(--text);background:color-mix(in srgb,var(--tab) 8%,transparent);}
.stTabs [aria-selected="true"]{color:var(--tab)!important;background:transparent!important;box-shadow:none!important;}
.stTabs [aria-selected="true"] p{color:var(--tab)!important;font-weight:800;}
.stTabs [data-baseweb="tab-highlight"]{background:var(--tab)!important;height:2px;}
.stTabs [data-baseweb="tab-border"]{background:var(--line)!important;}

/* ---------- Indicadores (KPI) coloridos ---------- */
.kpi{--k:var(--k1);position:relative;overflow:hidden;
  background:color-mix(in srgb,var(--k) 7%,var(--surface));
  border:1px solid color-mix(in srgb,var(--k) 42%,var(--line));
  border-radius:var(--radius);padding:14px 16px;min-height:92px;box-shadow:var(--shadow);
  transition:transform .16s ease,border-color .16s ease;}
.kpi:hover{transform:translateY(var(--lift));border-color:var(--k);}
.kpi .label{color:var(--muted);font-size:.7rem;font-weight:800;letter-spacing:.45px;text-transform:uppercase;margin-bottom:8px;}
.kpi .value{color:var(--k);font-size:1.5rem;font-weight:850;letter-spacing:-.4px;line-height:1.1;}
[data-testid="stHorizontalBlock"] > div:nth-child(1) .kpi{--k:var(--k1);}
[data-testid="stHorizontalBlock"] > div:nth-child(2) .kpi{--k:var(--k2);}
[data-testid="stHorizontalBlock"] > div:nth-child(3) .kpi{--k:var(--k3);}
[data-testid="stHorizontalBlock"] > div:nth-child(4) .kpi{--k:var(--k4);}
[data-testid="stHorizontalBlock"] > div:nth-child(5) .kpi{--k:var(--k5);}
[data-testid="stHorizontalBlock"] > div:nth-child(6) .kpi{--k:var(--k6);}

.dashboard-shell,.dashboard-panel{background:transparent;border:0;padding:0;margin:0;box-shadow:none;}
div[data-testid="stMetric"]{background:var(--surface);border:1px solid var(--line);border-radius:var(--radius);
  padding:12px 14px;box-shadow:var(--shadow);}
div[data-testid="stMetric"] label,div[data-testid="stMetric"] label *{color:var(--muted)!important;}
div[data-testid="stMetric"] [data-testid="stMetricValue"]{color:var(--text)!important;font-weight:850;}
div[data-testid="stImage"] img,div[data-testid="stImageContainer"] img{border-radius:var(--radius);}

/* ---------- Campos e botões ---------- */
.stSelectbox [data-baseweb="select"]>div,.stTextInput input,.stDateInput input,.stNumberInput input,
.stTextArea textarea,.stMultiSelect [data-baseweb="select"]>div,
section[data-testid="stSidebar"] [data-baseweb="select"]>div,section[data-testid="stSidebar"] input{
  background:var(--input)!important;color:var(--text)!important;border:1px solid var(--line)!important;
  border-radius:10px!important;min-height:40px;}
.stSelectbox label,.stTextInput label,.stDateInput label,.stNumberInput label,.stTextArea label,.stMultiSelect label{
  color:var(--muted)!important;font-weight:700!important;}
ul[role="listbox"],[data-baseweb="menu"]{background:var(--surface2)!important;}
li[role="option"],li[role="option"] *{color:var(--text)!important;}
li[role="option"]:hover,li[aria-selected="true"]{background:color-mix(in srgb,var(--accent) 16%,transparent)!important;}
.stButton>button,.stDownloadButton>button,.stFormSubmitButton>button{background:var(--btn);color:var(--btn-text)!important;
  border:1px solid var(--line);border-radius:10px;font-weight:750;transition:all .15s ease;}
.stButton>button *,.stDownloadButton>button *,.stFormSubmitButton>button *{color:var(--btn-text)!important;}
section[data-testid="stSidebar"] .stButton>button,section[data-testid="stSidebar"] .stButton>button *{color:var(--btn-text)!important;}
.stButton>button:hover,.stDownloadButton>button:hover,.stFormSubmitButton>button:hover{background:var(--btn-hover);
  border-color:var(--accent);transform:translateY(-1px);}
.stButton>button[kind="primary"]{background:var(--accent);border-color:var(--accent);}

/* ---------- Tabelas, alertas, expansores ---------- */
[data-testid="stDataFrame"],[data-testid="stTable"]{border:1px solid var(--line);border-radius:12px;overflow:hidden;}
.stAlert,[data-testid="stAlert"]{background:var(--surface);border:1px solid var(--line);border-radius:12px;}
.stAlert *,[data-testid="stAlert"] *{color:var(--text)!important;}
[data-testid="stExpander"]{background:var(--surface);border:1px solid var(--line);border-radius:12px;}
[data-testid="stExpander"] summary,[data-testid="stExpander"] summary *{color:var(--text)!important;font-weight:750;}
[data-testid="stForm"]{background:var(--surface);border:1px solid var(--line);border-radius:var(--radius);}

/* ---------- Tela de login ---------- */
.login-brand{text-align:center;background:var(--hero);border:1px solid var(--line);border-radius:var(--radius);
  padding:22px;margin:6vh auto 18px;box-shadow:var(--shadow);}
.stApp .login-brand h1{font-size:1.4rem;color:var(--hero-text);margin:.3rem 0;padding:0;}
.stApp .login-brand p{color:var(--hero-muted);margin:0;}
"""

_CSS_MODERNO = """
[data-testid="stElementContainer"]:has(.nav-marker) + [data-testid="stElementContainer"] [role="radiogroup"],
.element-container:has(.nav-marker) + .element-container [role="radiogroup"]{gap:2px;flex-wrap:wrap;border-bottom:1px solid var(--line);margin-bottom:14px;}
[data-testid="stElementContainer"]:has(.nav-marker) + [data-testid="stElementContainer"] label,
.element-container:has(.nav-marker) + .element-container label{padding:11px 16px;margin:0;border-bottom:2px solid transparent;cursor:pointer;border-radius:0;}
[data-testid="stElementContainer"]:has(.nav-marker) + [data-testid="stElementContainer"] label > div:first-child,
.element-container:has(.nav-marker) + .element-container label > div:first-child{display:none;}
[data-testid="stElementContainer"]:has(.nav-marker) + [data-testid="stElementContainer"] label p,
.element-container:has(.nav-marker) + .element-container label p{color:var(--muted)!important;font-weight:650;font-size:.92rem;}
[data-testid="stElementContainer"]:has(.nav-marker) + [data-testid="stElementContainer"] label:has(input:checked),
.element-container:has(.nav-marker) + .element-container label:has(input:checked){border-bottom-color:var(--tab);}
[data-testid="stElementContainer"]:has(.nav-marker) + [data-testid="stElementContainer"] label:has(input:checked) p,
.element-container:has(.nav-marker) + .element-container label:has(input:checked) p{color:var(--tab)!important;font-weight:800;}

.kpi{background:var(--surface)!important;border:1px solid var(--line)!important;border-radius:var(--radius);
  padding:16px 18px;min-height:98px;position:relative;overflow:hidden;box-shadow:var(--shadow);}
.kpi:hover{border-color:var(--accent)!important;}
.kpi::before{content:"";position:absolute;left:0;top:16px;bottom:16px;width:3px;border-radius:0 3px 3px 0;background:var(--accent);}
.kpi .label{display:flex;align-items:center;gap:9px;margin-bottom:10px;}
.stApp .kpi .label span{color:var(--muted);font-size:.72rem;font-weight:800;letter-spacing:.5px;text-transform:uppercase;}
.stApp .kpi .label .ico{width:28px;height:28px;border-radius:9px;display:inline-flex;align-items:center;justify-content:center;
  font-size:14px;letter-spacing:0;background:color-mix(in srgb,var(--accent) 15%,transparent);}
.kpi .value{font-size:1.6rem;font-weight:850;letter-spacing:-.6px;line-height:1.1;
  background:var(--kpi-val);-webkit-background-clip:text;background-clip:text;color:transparent;}
.chart-card{background:var(--surface);border:1px solid var(--line);border-radius:var(--radius);padding:18px 20px;
  box-shadow:var(--shadow);margin-bottom:14px;min-height:240px;}
.chart-title{font-weight:800;font-size:.98rem;color:var(--text);}
.chart-sub{font-size:.76rem;color:var(--muted);margin:2px 0 14px;}
.bar-row{display:grid;grid-template-columns:minmax(96px,32%) 1fr auto;align-items:center;gap:12px;margin:9px 0;}
.bar-label{font-size:.8rem;font-weight:700;color:var(--text);text-align:right;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}
.bar-track{height:10px;border-radius:999px;background:color-mix(in srgb,var(--text) 9%,transparent);overflow:hidden;}
.bar-fill{height:100%;border-radius:999px;background:linear-gradient(90deg,color-mix(in srgb,var(--bc) 70%,#000),var(--bc));}
.bar-val{font-size:.8rem;font-weight:800;color:var(--text);min-width:84px;font-variant-numeric:tabular-nums;}
.overview{display:flex;gap:30px;align-items:center;flex-wrap:wrap;background:var(--surface);border:1px solid var(--line);
  border-radius:var(--radius);padding:22px 26px;box-shadow:var(--shadow);margin:4px 0 16px;}
.ov-main{flex:1;min-width:280px;}
.ov-eyebrow{font-size:.72rem;font-weight:850;letter-spacing:.6px;color:var(--muted);text-transform:uppercase;}
.ov-big{font-size:2.3rem;font-weight:850;letter-spacing:-1px;color:var(--text);line-height:1.1;margin:4px 0 2px;}
.ov-desc{font-size:.84rem;color:var(--muted);margin-bottom:14px;}
.ov-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;}
.ov-pill{border:1px solid color-mix(in srgb,var(--pc) 35%,var(--line));border-radius:calc(var(--radius) - 4px);
  padding:12px 14px;background:color-mix(in srgb,var(--pc) 8%,var(--surface2));}
.ov-pill b{display:block;font-size:1.25rem;color:var(--pc);font-weight:850;letter-spacing:-.3px;}
.stApp .ov-pill span{font-size:.75rem;color:var(--muted);}
.ov-pill{position:relative;}
.ov-tip{display:none;position:absolute;z-index:1000;top:calc(100% + 8px);left:0;width:min(480px,86vw);max-height:320px;overflow-y:auto;
  background:var(--surface2);border:1px solid var(--line);border-radius:14px;padding:12px 14px;box-shadow:0 14px 40px rgba(0,0,0,.45);text-align:left;}
.ov-pill.has-tip:hover .ov-tip{display:block;}
.ov-pill.has-tip{cursor:help;}
.ov-pill .ov-tip .tip-title{font-size:.72rem;font-weight:850;letter-spacing:.5px;text-transform:uppercase;color:var(--muted);margin-bottom:8px;}
.ov-pill .ov-tip .tip-row{padding:7px 0;border-top:1px solid var(--line);}
.ov-pill .ov-tip b{display:block;font-size:.8rem;color:var(--text);letter-spacing:0;font-weight:800;}
.stApp .ov-pill .ov-tip span{display:block;font-size:.76rem;color:var(--muted);margin-top:2px;}
.ov-pill .ov-tip .tip-more{padding-top:8px;font-size:.74rem;color:var(--muted);}
"""


def _css_tema(t):
    k = t["k"]
    variaveis = (
        f":root{{color-scheme:{t['scheme']};"
        f"--bg-img:{t['bg']};--side:{t['side']};--surface:{t['surface']};--surface2:{t['surface2']};"
        f"--line:{t['line']};--text:{t['text']};--muted:{t['muted']};--accent:{t['accent']};--tab:{t['tab']};"
        f"--k1:{k[0]};--k2:{k[1]};--k3:{k[2]};--k4:{k[3]};--k5:{k[4]};--k6:{k[5]};"
        f"--hero:{t['hero']};--hero-text:{t['hero_text']};--hero-muted:{t['hero_muted']};"
        f"--input:{t['input']};--btn:{t['btn']};--btn-text:{t['btn_text']};--btn-hover:{t['btn_hover']};"
        f"--shadow:{t['shadow']};--radius:{t['radius']};--lift:{t['lift']};"
        f"--kpi-val:{('linear-gradient(90deg,'+t['accent']+','+t['k'][3]+')') if t['nome'] in ('Dinâmico','Azul Ciapetro') else 'var(--text)'};"
        f"--periodo-bg:{t['periodo_bg']};--periodo-text:{t['periodo_text']};--logo-bg:{t['logo_bg']};}}"
    )
    return variaveis + _CSS_TEMA_BASE + _CSS_MODERNO


def injetar_tema():
    st.markdown(f"<style>{_css_tema(_tema_atual())}</style>", unsafe_allow_html=True)


def _on_tema_change():
    novo = st.session_state.get("tema_radio")
    if novo in TEMAS:
        st.session_state["tema"] = novo
        _salvar_tema_usuario(st.session_state.get("auth_usuario", ""), novo)


def seletor_tema():
    """Ícone de paleta (popover) para o usuário escolher o tema visual."""
    pop = None
    if hasattr(st, "popover"):
        try:
            pop = st.popover("Tema", icon=":material/palette:", help="Escolher o tema visual")
        except TypeError:
            try:
                pop = st.popover("🎨 Tema")
            except Exception:
                pop = None
    if pop is None:
        pop = st.expander("🎨 Tema visual")
    with pop:
        st.markdown("**Aparência**")
        st.session_state["tema_radio"] = st.session_state.get("tema", TEMA_PADRAO)
        st.radio(
            "Escolha o tema",
            list(TEMAS.keys()),
            format_func=lambda c: f"{TEMAS[c]['icone']}  {TEMAS[c]['nome']}",
            key="tema_radio",
            on_change=_on_tema_change,
            label_visibility="collapsed",
        )
        t = _tema_atual()
        pontos = "".join(f"<i style='background:{c}'></i>" for c in [t["surface"]] + t["k"][:4])
        st.markdown(f"<div class='tema-dots'>{pontos}</div>", unsafe_allow_html=True)
        st.caption(t["desc"])

def _esc(x):
    return _html.escape(str(x))


def kpi_html(lab, val):
    m = re.match(r"^(\S+)\s+(.+)$", str(lab))
    ico, txt = (m.group(1), m.group(2)) if (m and not m.group(1)[0].isalnum()) else ("", str(lab))
    chip = f'<span class="ico">{ico}</span>' if ico else ""
    return f'<div class="kpi"><div class="label">{chip}<span>{_esc(txt)}</span></div><div class="value">{_esc(val)}</div></div>'


def barras_html(titulo, sub, df, fmt, cor_idx=0, maxn=7):
    d = df.head(maxn).copy()
    d["VALOR"] = pd.to_numeric(d["VALOR"], errors="coerce").fillna(0)
    mx = float(d["VALOR"].max()) if len(d) else 0.0
    cor = _tema_atual()["chart"][cor_idx % 6]
    linhas = "".join(
        f'<div class="bar-row"><div class="bar-label" title="{_esc(i)}">{_esc(i)}</div>'
        f'<div class="bar-track"><div class="bar-fill" style="width:{(max(float(v) / mx * 100, 2.0) if mx > 0 and v > 0 else 0):.1f}%"></div></div>'
        f'<div class="bar-val">{_esc(fmt(v))}</div></div>'
        for i, v in zip(d.index, d["VALOR"])
    )
    html_ = (f'<div class="chart-card" style="--bc:{cor}"><div class="chart-title">{_esc(titulo)}</div>'
             f'<div class="chart-sub">{_esc(sub)}</div>{linhas}</div>')
    st.markdown(html_.replace("$", "&#36;"), unsafe_allow_html=True)


def overview_html(total, premiados, media_premio, f_premio, f_km, f_media, brl, tip_sem=""):
    import math
    pct = (premiados / total * 100) if total else 0.0
    r = 52
    circ = 2 * math.pi * r
    svg = (f'<svg viewBox="0 0 140 140" width="150" height="150"><circle cx="70" cy="70" r="{r}" fill="none" style="stroke:var(--line)" stroke-width="14"/>'
           f'<circle cx="70" cy="70" r="{r}" fill="none" style="stroke:var(--k2)" stroke-width="14" stroke-linecap="round" '
           f'stroke-dasharray="{circ * pct / 100:.1f} {circ:.1f}" transform="rotate(-90 70 70)"/>'
           f'<text x="70" y="68" text-anchor="middle" font-size="26" font-weight="800" style="fill:var(--text)">{pct:.1f}%</text>'
           f'<text x="70" y="88" text-anchor="middle" font-size="10" font-weight="700" style="fill:var(--muted)">COM PRÊMIO</text></svg>')
    pills = (f'<div class="ov-pill" style="--pc:var(--k2)"><b>{premiados}</b><span>Motoristas com prêmio</span></div>'
             f'<div class="ov-pill{" has-tip" if tip_sem else ""}" style="--pc:var(--k3)"><b>{total - premiados}</b><span>Sem prêmio{" ⓘ" if tip_sem else ""}</span>{tip_sem}</div>'
             f'<div class="ov-pill" style="--pc:var(--k1)"><b>{_esc(brl(media_premio))}</b><span>Prêmio médio (premiados)</span></div>'
             f'<div class="ov-pill" style="--pc:var(--k4)"><b>{_esc(f_media)}</b><span>Média KM/L da frota</span></div>')
    html_ = (f'<div class="overview">{svg}<div class="ov-main"><div class="ov-eyebrow">Visão geral da competência</div>'
             f'<div class="ov-big">{total}</div><div class="ov-desc">motoristas avaliados · total em prêmios {_esc(f_premio)} · {_esc(f_km)} rodados</div>'
             f'<div class="ov-grid">{pills}</div></div></div>')
    return html_.replace("$", "&#36;")


def render_hero(dt_ini, dt_fim):
    usuario = _html.escape(str(st.session_state.get("auth_usuario", "")))
    perfil = "Administrador" if st.session_state.get("auth_perfil") == "admin" else "Consulta"
    filial_txt = _html.escape(str(st.session_state.get("auth_filial") or "TODAS"))
    hero = (
        "<div class='hero'><div class='logo-bar'><div class='logo'>🚚</div><div>"
        "<div class='hero-title'><h1>SISTEMA DE GERENCIAMENTO DE PREMIAÇÃO - TRANSPORTE</h1>"
        f"<span class='hero-badge'>● Competência {dt_fim.strftime('%m/%Y')}</span></div>"
        "<div class='hero-meta'>"
        f"<span class='chip'>📅 Período analisado <b>{dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')}</b></span>"
        f"<span class='chip'>🏢 Filial <b>{filial_txt}</b></span>"
        f"<span class='chip'>👤 <b>{usuario}</b> · {perfil}</span>"
        "<span class='chip'>Visão gerencial de consumo, desempenho e premiação</span>"
        "</div></div></div></div>"
    )
    try:
        c_hero, c_tema = st.columns([14, 2], vertical_alignment="center")
    except TypeError:
        c_hero, c_tema = st.columns([14, 2])
    c_hero.markdown(hero, unsafe_allow_html=True)
    with c_tema:
        seletor_tema()


# ================================================================
# AUTENTICAÇÃO, PERFIS E RESTRIÇÃO POR FILIAL
# ================================================================
AUTH_ADMIN_USER = os.getenv("AUTH_ADMIN_USER", "admin")
AUTH_ADMIN_PASSWORD = os.getenv("AUTH_ADMIN_PASSWORD", "Ciapetro@2026!")
AUTH_VIEWER_USER = os.getenv("AUTH_VIEWER_USER", "consulta")
AUTH_VIEWER_PASSWORD = os.getenv("AUTH_VIEWER_PASSWORD", "consulta@2026!")

def _hash_senha(senha: str) -> str:
    return hashlib.sha256(str(senha or "").encode("utf-8")).hexdigest()

def carregar_usuarios_acesso() -> pd.DataFrame:
    cols = ["USUARIO", "NOME", "SENHA_HASH", "PERFIL", "FILIAL", "ATIVO"]
    if os.path.exists(ARQUIVO_USUARIOS_ACESSO):
        try:
            df = pd.read_csv(ARQUIVO_USUARIOS_ACESSO, dtype=str, encoding="utf-8-sig")
            for c in cols:
                if c not in df.columns:
                    df[c] = ""
            df = df[cols].fillna("")
            df["USUARIO"] = df["USUARIO"].astype(str).str.strip().str.lower()
            df["PERFIL"] = df["PERFIL"].astype(str).str.strip().str.lower()
            df["ATIVO"] = df["ATIVO"].astype(str).str.strip().str.upper().replace({"TRUE":"SIM","1":"SIM"})
            return df
        except Exception as e:
            print(f"Erro ao carregar usuários: {e}")
    return pd.DataFrame(columns=cols)

def salvar_usuarios_acesso(df: pd.DataFrame):
    garantir_diretorio()
    cols = ["USUARIO", "NOME", "SENHA_HASH", "PERFIL", "FILIAL", "ATIVO"]
    out = df.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""
    out = out[cols].copy()
    _salvar_csv_com_backup(out, ARQUIVO_USUARIOS_ACESSO)

def garantir_usuarios_iniciais():
    df = carregar_usuarios_acesso()
    registros = []
    if not ((df["USUARIO"] == AUTH_ADMIN_USER.lower()).any()):
        registros.append({"USUARIO":AUTH_ADMIN_USER.lower(),"NOME":"Administrador","SENHA_HASH":_hash_senha(AUTH_ADMIN_PASSWORD),"PERFIL":"admin","FILIAL":"TODAS","ATIVO":"SIM"})
    if not ((df["USUARIO"] == AUTH_VIEWER_USER.lower()).any()):
        registros.append({"USUARIO":AUTH_VIEWER_USER.lower(),"NOME":"Consulta Geral","SENHA_HASH":_hash_senha(AUTH_VIEWER_PASSWORD),"PERFIL":"consulta","FILIAL":"TODAS","ATIVO":"SIM"})
    if registros:
        salvar_usuarios_acesso(pd.concat([df, pd.DataFrame(registros)], ignore_index=True))

def autenticar_usuario(usuario: str, senha: str):
    garantir_usuarios_iniciais()
    usuario = str(usuario or "").strip().lower()
    senha_hash = _hash_senha(senha)
    usuarios = carregar_usuarios_acesso()
    row = usuarios[(usuarios["USUARIO"] == usuario) & (usuarios["ATIVO"].eq("SIM"))]
    if not row.empty:
        r = row.iloc[0]
        if hmac.compare_digest(str(r["SENHA_HASH"]), senha_hash):
            return {"usuario": usuario, "perfil": str(r["PERFIL"]).lower(), "filial": DataUtils.normalizar_texto(r.get("FILIAL", "TODAS")), "nome": str(r.get("NOME", usuario))}
    return None

if "auth_ok" not in st.session_state: st.session_state.auth_ok = False
if "auth_usuario" not in st.session_state: st.session_state.auth_usuario = ""
if "auth_perfil" not in st.session_state: st.session_state.auth_perfil = ""
if "auth_filial" not in st.session_state: st.session_state.auth_filial = "TODAS"
if "auth_nome" not in st.session_state: st.session_state.auth_nome = ""

if not st.session_state.auth_ok:
    garantir_usuarios_iniciais()
    injetar_tema()
    st.markdown("<div class='login-shell'><div class='login-brand'><div style='font-size:34px;'>🚚</div><h1>SISTEMA DE GERENCIAMENTO DE PREMIAÇÃO - TRANSPORTE</h1><p>Acesso protegido por login</p></div>", unsafe_allow_html=True)
    usuario_login = st.text_input("👤 Usuário", placeholder="Digite seu usuário")
    senha_login = st.text_input("🔒 Senha", type="password", placeholder="Digite sua senha")
    if st.button("🔐 Entrar", type="primary", use_container_width=True):
        autenticado = autenticar_usuario(usuario_login, senha_login)
        if autenticado:
            st.session_state.auth_ok = True
            st.session_state.auth_usuario = autenticado["usuario"]
            st.session_state.auth_perfil = autenticado["perfil"]
            st.session_state.auth_filial = autenticado["filial"] or "TODAS"
            st.session_state.auth_nome = autenticado["nome"]
            st.session_state.tema = _carregar_temas_usuarios().get(autenticado["usuario"], st.session_state.get("tema", TEMA_PADRAO))
            if st.session_state.tema not in TEMAS: st.session_state.tema = TEMA_PADRAO
            st.rerun()
        else:
            st.error("Usuário ou senha inválidos.")
    st.markdown("<div style='margin-top:18px;color:#64748B;font-size:12px;text-align:center;'>Usuários de consulta visualizam somente a filial autorizada. Administradores têm acesso completo.</div></div>", unsafe_allow_html=True)
    st.stop()

is_admin = st.session_state.auth_perfil == "admin"
FILIAL_ACESSO = DataUtils.normalizar_texto(st.session_state.auth_filial or "TODAS")

is_admin = st.session_state.auth_perfil == "admin"

injetar_tema()

def _mtime_arquivo(nome):
    try:
        return os.path.getmtime(nome)
    except Exception:
        return 0.0

# Garante que o cadastro persistente seja populado com o conjunto legado + atual uma única vez.
# Depois dessa migração, Pasta4.xlsx não é consultada em runtime.
_migracao_cadastro_count = migrar_cadastro_legado_uma_vez()

# O cache do Streamlit agora depende do horário de alteração dos arquivos-base.
# Assim, quando a planilha receber novos abastecimentos (inclusive 25/08),
# a aplicação recarrega automaticamente sem ficar presa à versão antiga da base.
_CACHE_BASE_TOKEN = (
    _mtime_arquivo("Pasta2.xlsx"),
    _mtime_arquivo("frota.xlsx"),
    _token_arquivos_abastecimentos_mensais(),
    _token_arquivos_viagens(),
    _token_arquivos_velocidade(),
    tuple(
        (nome, _mtime_arquivo(os.path.join(DATA_DIR if DATA_DIR and DATA_DIR != "." else ".", nome)))
        for nome in sorted([
            n for n in os.listdir(DATA_DIR if DATA_DIR and DATA_DIR != "." else ".")
            if re.fullmatch(r"historico_abastecimentos_\d{2}\d{4}\.csv", n, flags=re.IGNORECASE)
        ])
    ),
)

@st.cache_resource(show_spinner=False)
def carregar_base(cache_token=None):
    config = AppConfig(); config.verificar_arquivos()
    loader = DataLoader(config); engine = RewardEngine()
    precos = loader.carregar_precos()
    frota, mapa_frota = loader.carregar_frota()
    _arquivar_abastecimentos_mensais(mapa_frota)
    abastecimentos = _carregar_historico_abastecimentos_total()
    if abastecimentos.empty:
      abastecimentos = loader.carregar_abastecimentos(mapa_frota)
    viagens = loader.carregar_viagens()
    abastecimentos = associar_motorista_viagem(abastecimentos, viagens)
    eventos = engine.calcular_eventos_consumo(abastecimentos)
    return config, loader, engine, precos, frota, mapa_frota, abastecimentos, eventos

# ================================================================
# VALIDAÇÃO MANUAL DE ABASTECIMENTOS (motoristas com mais de uma placa)
# ================================================================
ARQUIVO_VALIDACOES = os.path.join(DATA_DIR, "validacoes_abastecimentos.csv")
ARQUIVO_CONFIG_VALIDACAO = os.path.join(DATA_DIR, "config_validacao.json")
COLUNAS_VALIDACOES = ["ID_ABASTECIMENTO", "ID_CONTEUDO", "MOTORISTA_VALIDADO", "MOTORISTA_ORIGINAL", "USUARIO", "DATA_VALIDACAO"]
ARQUIVO_CORRECOES = os.path.join(DATA_DIR, "correcoes_abastecimentos.csv")
COLUNAS_CORRECOES = ["ID_CORRECAO", "ACAO", "KM_CORRIGIDO", "LITROS_CORRIGIDO", "VALOR_CORRIGIDO", "PLACA_CORRIGIDA", "MOTIVO", "USUARIO", "DATA_CORRECAO"]


def carregar_correcoes_abastecimentos():
    try:
        df = pd.read_csv(ARQUIVO_CORRECOES, dtype=str, encoding="utf-8-sig").fillna("")
    except Exception:
        return pd.DataFrame(columns=COLUNAS_CORRECOES)
    for c in COLUNAS_CORRECOES:
        if c not in df.columns:
            df[c] = ""
    return df[COLUNAS_CORRECOES]


def _chaves_estaveis(ab, col_dt):
    """Identifica o abastecimento pelo CONTEÚDO da planilha (placa, data, km, litros, valor): não muda se a planilha for reordenada."""
    d = pd.to_datetime(ab[col_dt], errors="coerce").dt.strftime("%Y%m%d").fillna("")
    num = lambda c, n: pd.to_numeric(ab[c], errors="coerce").round(n).astype(str)
    base = (ab["PLACA_PADRONIZADA"].astype(str) + "|" + d + "|" + num("KM_ATUAL_NUM", 1) + "|"
            + num("QTDE_NUM", 2) + "|" + num("VALOR_NUM", 2))
    return base + "#" + base.groupby(base).cumcount().astype(str)


ARQUIVO_ALIASES_MOTORISTAS = os.path.join(DATA_DIR, "aliases_motoristas.csv")
COLUNAS_ALIASES = ["NOME_PLANILHA", "NOME_CADASTRO", "USUARIO", "DATA_VINCULO"]


def carregar_aliases_motoristas():
    try:
        df = pd.read_csv(ARQUIVO_ALIASES_MOTORISTAS, dtype=str, encoding="utf-8-sig").fillna("")
    except Exception:
        return pd.DataFrame(columns=COLUNAS_ALIASES)
    for c in COLUNAS_ALIASES:
        if c not in df.columns:
            df[c] = ""
    return df[COLUNAS_ALIASES]


def aplicar_aliases_motoristas(ab, ev):
    """Quando o nome na planilha de abastecimento difere do cadastro, usa o nome do cadastro (vínculo feito na tela)."""
    al = carregar_aliases_motoristas()
    mapa = {str(a).strip().upper(): str(b).strip().upper() for a, b in zip(al["NOME_PLANILHA"], al["NOME_CADASTRO"]) if str(a).strip() and str(b).strip()}
    if not mapa:
        return ab, ev
    def _troca(df):
        if df is None or df.empty:
            return df
        df = df.copy()
        for c in ("CONDUTOR_NORMALIZADO", "MOTORISTA_CONSIDERADO"):
            if c in df.columns:
                up = df[c].fillna("").astype(str).str.strip().str.upper()
                df[c] = up.map(lambda x: mapa.get(x, x))
        return df
    return _troca(ab), _troca(ev)


def _inicio_competencia(d):
    d = pd.Timestamp(d).normalize()
    ini = d.replace(day=26) if d.day >= 26 else (d - pd.DateOffset(months=1)).replace(day=26)
    return ini.date()


def carregar_validacoes_abastecimentos():
    try:
        df = pd.read_csv(ARQUIVO_VALIDACOES, dtype=str, encoding="utf-8-sig").fillna("")
    except Exception:
        df = pd.DataFrame(columns=COLUNAS_VALIDACOES)
    for c in COLUNAS_VALIDACOES:
        if c not in df.columns:
            df[c] = ""
    return df[COLUNAS_VALIDACOES]


def _ler_config_validacao():
    try:
        with open(ARQUIVO_CONFIG_VALIDACAO, "r", encoding="utf-8") as f:
            d = _json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return None


def salvar_exigencia_validacao(data_ini, escopo=None):
    try:
        garantir_diretorio()
        esc = escopo or (_ler_config_validacao() or {}).get("escopo") or "TODOS"
        with open(ARQUIVO_CONFIG_VALIDACAO, "w", encoding="utf-8") as f:
            _json.dump({"exigir_a_partir": (pd.Timestamp(data_ini).strftime("%Y-%m-%d") if data_ini else None),
                        "escopo": esc}, f)
        remoto_enviar_arquivo(ARQUIVO_CONFIG_VALIDACAO)
    except Exception as exc:
        print(f"Aviso: não foi possível salvar a regra de validação: {exc}")


def carregar_exigencia_validacao():
    """Data a partir da qual a validação é obrigatória (None = desligada). Padrão: início da competência atual."""
    if not os.path.exists(ARQUIVO_CONFIG_VALIDACAO):
        padrao = _inicio_competencia(date.today())
        salvar_exigencia_validacao(padrao, "TODOS")
        return padrao
    cfg = _ler_config_validacao()
    if cfg is None:
        return None
    try:
        v = cfg.get("exigir_a_partir")
        return pd.Timestamp(v).date() if v else None
    except Exception:
        return None


def carregar_escopo_validacao():
    cfg = _ler_config_validacao() or {}
    return "MULTIPLAS" if str(cfg.get("escopo", "TODOS")).upper().startswith("MULT") else "TODOS"


def aplicar_validacoes_manuais(ab, ev):
    """Aplica as validações lançadas: troca de motorista e exclusão do prêmio dos abastecimentos ainda pendentes."""
    if ab is None or ab.empty or "ID_ABASTECIMENTO" not in ab.columns:
        return ab, ev
    col_dt = "DATA_FILTRO" if "DATA_FILTRO" in ab.columns else ("DATA_NUM" if "DATA_NUM" in ab.columns else None)
    if col_dt is None or "CONDUTOR_NORMALIZADO" not in ab.columns or "PLACA_PADRONIZADA" not in ab.columns:
        return ab, ev
    ab = ab.copy()
    ab["ID_CORRECAO"] = _chaves_estaveis(ab, col_dt)
    ab["PLACA_PLANILHA"] = ab["PLACA_PADRONIZADA"]
    ab["KM_PLANILHA"] = ab["KM_ATUAL_NUM"]; ab["LITROS_PLANILHA"] = ab["QTDE_NUM"]; ab["VALOR_PLANILHA"] = ab["VALOR_NUM"]
    ab["AJUSTE"] = ""; ab["EXCLUIDO"] = False
    recalcular = False
    cor = carregar_correcoes_abastecimentos()
    if len(cor):
        cmap = cor.drop_duplicates("ID_CORRECAO", keep="last").set_index("ID_CORRECAO")
        kk = ab["ID_CORRECAO"]
        acao = kk.map(cmap["ACAO"])
        m_ex = acao.eq("EXCLUIR"); m_co = acao.eq("CORRIGIR")
        for col_ab, col_c in (("KM_ATUAL_NUM", "KM_CORRIGIDO"), ("QTDE_NUM", "LITROS_CORRIGIDO"), ("VALOR_NUM", "VALOR_CORRIGIDO")):
            novo_v = pd.to_numeric(kk.map(cmap[col_c]), errors="coerce")
            usar = m_co & novo_v.notna()
            ab.loc[usar, col_ab] = novo_v[usar]
        placa_nova = kk.map(cmap["PLACA_CORRIGIDA"]).fillna("").astype(str).str.strip()
        troca_p = m_co & (placa_nova != "")
        if troca_p.any():
            ab.loc[troca_p, "PLACA_PADRONIZADA"] = placa_nova[troca_p].apply(DataUtils.padronizar_placa)
            if "TIPO" in ab.columns:
                tipo_novo = ab.loc[troca_p, "PLACA_PADRONIZADA"].map(mapa_frota)
                for idx_ in tipo_novo.index[tipo_novo.isna()]:
                    eq_ = DataUtils.placa_equivalente_mercosul(ab.at[idx_, "PLACA_PADRONIZADA"])
                    if eq_ and eq_ in mapa_frota:
                        tipo_novo.at[idx_] = mapa_frota[eq_]
                ab.loc[troca_p, "TIPO"] = tipo_novo
        ab.loc[m_ex, "QTDE_NUM"] = 0.0
        ab.loc[m_ex, "VALOR_NUM"] = 0.0
        ab["EXCLUIDO"] = m_ex.values
        ab["AJUSTE"] = np.where(m_ex, "EXCLUÍDO", np.where(m_co, "CORRIGIDO", ""))
        ab["REGISTRO_VALIDO"] = ((ab["PLACA_PADRONIZADA"].astype(str) != "") & ab["KM_ATUAL_NUM"].notna() & (ab["KM_ATUAL_NUM"] > 0)
                                 & ab["QTDE_NUM"].notna() & (ab["QTDE_NUM"] > 0))
        recalcular = bool((m_ex | m_co).any())
    if "STATUS_VALIDACAO_VIAGEM" in ab.columns:
        ab["CONCILIACAO_VIAGENS"] = ab["STATUS_VALIDACAO_VIAGEM"]
    datas = pd.to_datetime(ab[col_dt], errors="coerce").dt.normalize()
    comp = datas.dt.year * 12 + datas.dt.month + (datas.dt.day >= 26).astype(int)
    mot0 = ab["CONDUTOR_NORMALIZADO"].fillna("").astype(str)
    chave = pd.DataFrame({"c": comp, "m": mot0, "p": ab["PLACA_PADRONIZADA"].fillna("").astype(str)})
    nplacas = chave.groupby(["c", "m"])["p"].transform("nunique")
    multi = (nplacas > 1) & (mot0.str.strip() != "") & datas.notna()
    # Lançamentos suspeitos (para a conferência): possível duplicado, km que não cresce, salto de km
    sus = pd.Series("", index=ab.index)
    ok = ab["REGISTRO_VALIDO"].astype(bool) & ~ab["EXCLUIDO"]
    if ok.any():
        ordem = ab["_ORDEM_ORIGINAL"] if "_ORDEM_ORIGINAL" in ab.columns else pd.Series(np.arange(len(ab)), index=ab.index)
        t = ab.loc[ok, ["PLACA_PADRONIZADA", "KM_ATUAL_NUM"]].assign(_d=datas[ok].fillna(pd.Timestamp("1900-01-01")), _o=ordem[ok])
        t = t.sort_values(["PLACA_PADRONIZADA", "_d", "_o"], kind="stable")
        dif = t.groupby("PLACA_PADRONIZADA")["KM_ATUAL_NUM"].diff()
        sus.loc[dif[dif <= 0].index] = "KM NÃO CRESCE"
        sus.loc[dif[dif > 3000].index] = "SALTO DE KM"
        dk = (ab["PLACA_PADRONIZADA"].astype(str) + "|" + datas.dt.strftime("%Y%m%d").fillna("") + "|"
              + ab["QTDE_NUM"].round(2).astype(str) + "|" + ab["VALOR_NUM"].round(2).astype(str))
        dup = ok & dk.groupby(dk).transform("size").gt(1)
        sus.loc[dup & (sus == "")] = "POSSÍVEL DUPLICADO"
        sus.loc[dup & (sus != "") & ~sus.str.contains("DUPLICADO")] += " + POSSÍVEL DUPLICADO"
    ab["SUSPEITA"] = sus
    ini_exig = carregar_exigencia_validacao()
    if ini_exig:
        alvo = multi if carregar_escopo_validacao() == "MULTIPLAS" else datas.notna()
        exige = alvo & (datas >= pd.Timestamp(ini_exig))
    else:
        exige = pd.Series(False, index=ab.index)
    exige = exige & ~ab["EXCLUIDO"]

    vdf = carregar_validacoes_abastecimentos()
    leg = vdf["ID_CONTEUDO"].astype(str).str.strip() == ""
    if leg.any():
        # Migra validações antigas (que apontavam para a posição da linha) para o identificador por conteúdo.
        # Só migra se o motorista original da linha atual for o mesmo que foi registrado: evita validar a linha errada.
        col_orig = "MOTORISTA_ABASTECIMENTO_ORIGINAL" if "MOTORISTA_ABASTECIMENTO_ORIGINAL" in ab.columns else "CONDUTOR_NORMALIZADO"
        por_id = ab.drop_duplicates("ID_ABASTECIMENTO").set_index(ab.drop_duplicates("ID_ABASTECIMENTO")["ID_ABASTECIMENTO"].fillna("").astype(str))
        for i_ in vdf.index[leg]:
            rid = str(vdf.at[i_, "ID_ABASTECIMENTO"])
            if rid in por_id.index:
                if DataUtils.normalizar_texto(por_id.at[rid, col_orig]) == DataUtils.normalizar_texto(vdf.at[i_, "MOTORISTA_ORIGINAL"]):
                    vdf.at[i_, "ID_CONTEUDO"] = por_id.at[rid, "ID_CORRECAO"]
        ok_m = vdf["ID_CONTEUDO"].astype(str).str.strip() != ""
        if (~ok_m).any():
            try:
                vdf[~ok_m].to_csv(ARQUIVO_VALIDACOES.replace(".csv", "_nao_migradas.csv"), index=False, encoding="utf-8-sig")
            except Exception:
                pass
        vdf = vdf[ok_m].copy()
        _salvar_csv_com_backup(vdf[COLUNAS_VALIDACOES], ARQUIVO_VALIDACOES)
    vmap = {str(i): str(m) for i, m in zip(vdf["ID_CONTEUDO"], vdf["MOTORISTA_VALIDADO"]) if str(m).strip()}
    ids = ab["ID_CORRECAO"].astype(str)
    validado = ids.isin(vmap)
    novo = ids.map(vmap)
    novo_norm = novo.fillna("").apply(DataUtils.normalizar_texto)
    mudou = validado & (novo_norm != mot0)
    status = pd.Series(np.where(ab["EXCLUIDO"], "EXCLUIDO", np.where(validado, np.where(mudou, "CORRIGIDO", "VALIDADO"), np.where(exige, "PENDENTE", ""))), index=ab.index)

    ab["MULTI_PLACA"] = multi.astype(bool)
    ab["EXIGE_VALIDACAO"] = exige.astype(bool)
    ab["STATUS_VALIDACAO_MANUAL"] = status
    if "MOTORISTA_CONSIDERADO" not in ab.columns:
        ab["MOTORISTA_CONSIDERADO"] = mot0
    ab.loc[validado, "MOTORISTA_CONSIDERADO"] = novo[validado]
    ab.loc[validado, "CONDUTOR_NORMALIZADO"] = novo_norm[validado]
    rot = {"VALIDADO": "VALIDADO MANUALMENTE", "CORRIGIDO": "CORRIGIDO MANUALMENTE",
           "PENDENTE": "PENDENTE DE VALIDAÇÃO — MÚLTIPLAS PLACAS", "EXCLUIDO": "EXCLUÍDO (DUPLICADO/INVÁLIDO)"}
    if "STATUS_VALIDACAO_VIAGEM" in ab.columns:
        m_ = status.isin(list(rot))
        ab.loc[m_, "STATUS_VALIDACAO_VIAGEM"] = status[m_].map(rot)

    if recalcular:
        try:
            ev = engine.calcular_eventos_consumo(ab)  # refaz o consumo com km/litros corrigidos e sem os excluídos
        except Exception as exc:
            print(f"Aviso: não foi possível recalcular o consumo com as correções: {exc}")
    if ev is not None and not ev.empty and "ID_ABASTECIMENTO" in ev.columns:
        ev = ev.copy()
        _idmap = dict(zip(ab["ID_ABASTECIMENTO"].fillna("").astype(str), ids))
        eids = ev["ID_ABASTECIMENTO"].fillna("").astype(str).map(_idmap).fillna("")
        ev_val = eids.isin(vmap)
        if ev_val.any():
            n_ = eids.map(vmap)
            ev.loc[ev_val, "CONDUTOR_NORMALIZADO"] = n_[ev_val].fillna("").apply(DataUtils.normalizar_texto)
            if "MOTORISTA_CONSIDERADO" in ev.columns:
                ev.loc[ev_val, "MOTORISTA_CONSIDERADO"] = n_[ev_val]
        pend = set(ids[status == "PENDENTE"])
        if pend:
            ev = ev[~eids.isin(pend)].copy()
    return ab, ev


def _view_validacao(df, col_motor):
    mot = df["MOTORISTA_CONSIDERADO"].fillna("").astype(str).replace({"": None})
    return pd.DataFrame({
        "ID": df["ID_CORRECAO"].astype(str).values,
        "VALIDAR": df["STATUS_VALIDACAO_MANUAL"].isin(["VALIDADO", "CORRIGIDO"]).values,
        "DATA": pd.to_datetime(df["DATA_FILTRO"], errors="coerce").dt.strftime("%d/%m/%Y").values,
        "PLACA": df["PLACA_PADRONIZADA"].astype(str).values,
        "ORIGINAL NA PLANILHA": df.get("MOTORISTA_ABASTECIMENTO_ORIGINAL", df["CONDUTOR_NORMALIZADO"]).astype(str).values,
        "CONCILIAÇÃO (VIAGENS)": df.get("CONCILIACAO_VIAGENS", pd.Series("", index=df.index)).astype(str).values,
        col_motor: mot.values,
        "LITROS": pd.to_numeric(df.get("QTDE_NUM"), errors="coerce").values,
        "KM": pd.to_numeric(df.get("KM_ATUAL_NUM"), errors="coerce").values,
        "VALOR": pd.to_numeric(df.get("VALOR_NUM"), errors="coerce").values,
        "SUSPEITA": df["SUSPEITA"].replace({"": "—"}).values if "SUSPEITA" in df.columns else "—",
        "AJUSTE": df["AJUSTE"].replace({"": "—"}).values if "AJUSTE" in df.columns else "—",
        "STATUS": df["STATUS_VALIDACAO_MANUAL"].replace({"": "—"}).values,
    })


def _render_validacao_abastecimentos(dt_ini, dt_fim):
    import math
    st.markdown("### ✅ Validação dos abastecimentos")
    st.caption("Confira se cada abastecimento está com o motorista correto. Se precisar, troque em “Motorista considerado” e marque "
               "“Validar”. Abastecimentos que ainda não foram validados ficam FORA do prêmio.")
    ab = abastecimentos
    if ab is None or ab.empty or "STATUS_VALIDACAO_MANUAL" not in ab.columns:
        st.info("Não há abastecimentos para validar.")
        return
    ini_exig = carregar_exigencia_validacao()
    escopo = carregar_escopo_validacao()
    with st.expander("⚙️ Regra de exigência da validação"):
        ligado = st.checkbox("Exigir validação", value=ini_exig is not None, key="val_exigir", disabled=not is_admin)
        data_exig = st.date_input("Exigir a partir de", value=ini_exig or _inicio_competencia(date.today()),
                                  key="val_exigir_data", disabled=not is_admin)
        esc_lbl = st.radio("Quais abastecimentos precisam de validação",
                           ["Todos os abastecimentos", "Somente motoristas com mais de uma placa"],
                           index=0 if escopo == "TODOS" else 1, key="val_escopo", disabled=not is_admin)
        st.caption("Competências anteriores à data escolhida não são afetadas (já foram pagas).")
        if st.button("Salvar regra", key="val_exigir_salvar", disabled=not is_admin):
            salvar_exigencia_validacao(data_exig if ligado else None, "TODOS" if esc_lbl.startswith("Todos") else "MULTIPLAS")
            st.rerun()

    datas = pd.to_datetime(ab["DATA_FILTRO"], errors="coerce").dt.normalize()
    m_base = (datas >= pd.Timestamp(dt_ini)) & (datas <= pd.Timestamp(dt_fim))
    if escopo == "MULTIPLAS":
        m_base &= ab["MULTI_PLACA"]
    sub_all = ab.loc[m_base].copy()
    if sub_all.empty:
        st.success("Nenhum abastecimento a validar nesta competência.")
        return
    stt = sub_all["STATUS_VALIDACAO_MANUAL"]
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Abastecimentos", len(sub_all))
    c2.metric("Pendentes", int((stt == "PENDENTE").sum()))
    c3.metric("Validados", int((stt == "VALIDADO").sum()))
    c4.metric("Corrigidos (motorista trocado)", int((stt == "CORRIGIDO").sum()))
    if int((stt == "PENDENTE").sum()):
        st.warning("Abastecimentos pendentes ainda NÃO estão compondo o prêmio dos motoristas.")

    fa, fb, fc = st.columns(3)
    mots = sorted(sub_all["CONDUTOR_NORMALIZADO"].dropna().astype(str).replace({"": "(SEM MOTORISTA)"}).unique().tolist())
    mot_sel = fa.selectbox("Motorista", ["TODOS"] + mots, key="val_mot")
    placa_sel = fb.text_input("Placa", key="val_placa")
    st_sel = fc.selectbox("Mostrar", ["Pendentes", "Todos", "Validados / corrigidos", "Suspeitos (duplicado / KM)", "KM corrigido / excluídos"], key="val_status")
    n_sus = int((sub_all["SUSPEITA"] != "").sum()); n_aj = int((sub_all["AJUSTE"] != "").sum())
    st.caption(f"⚠️ {n_sus} lançamento(s) suspeito(s) (possível duplicado ou KM inconsistente) · 🛠️ {n_aj} corrigido(s)/excluído(s) manualmente")
    sub = sub_all
    if mot_sel != "TODOS":
        sub = sub[sub["CONDUTOR_NORMALIZADO"].astype(str).replace({"": "(SEM MOTORISTA)"}) == mot_sel]
    if placa_sel.strip():
        sub = sub[sub["PLACA_PADRONIZADA"].astype(str).str.contains(placa_sel.strip().upper().replace("-", ""), na=False)]
    if st_sel == "Pendentes":
        sub = sub[sub["STATUS_VALIDACAO_MANUAL"] == "PENDENTE"]
    elif st_sel == "Validados / corrigidos":
        sub = sub[sub["STATUS_VALIDACAO_MANUAL"].isin(["VALIDADO", "CORRIGIDO"])]
    elif st_sel.startswith("Suspeitos"):
        sub = sub[sub["SUSPEITA"] != ""]
    elif st_sel.startswith("KM corrigido"):
        sub = sub[sub["AJUSTE"] != ""]
    if sub.empty:
        st.info("Nada a mostrar com esses filtros.")
        return
    sub = sub.sort_values(["CONDUTOR_NORMALIZADO", "DATA_FILTRO"])
    por_pag = 150
    n_pag = max(1, math.ceil(len(sub) / por_pag))
    pagina = int(st.number_input(f"Página (de {n_pag}) — {len(sub)} abastecimento(s)", min_value=1, max_value=n_pag, value=1, step=1, key="val_pag")) if n_pag > 1 else 1
    page = sub.iloc[(pagina - 1) * por_pag: pagina * por_pag]

    nomes = set(sub_all["MOTORISTA_CONSIDERADO"].fillna("").astype(str))
    try:
        nomes |= set(cadastro["MOTORISTA_CADASTRO"].dropna().astype(str))
    except Exception:
        pass
    opcoes = sorted(n for n in nomes if n.strip())
    col_motor = "MOTORISTA CONSIDERADO"
    view = _view_validacao(page, col_motor)
    edited = st.data_editor(
        view, hide_index=True, use_container_width=True, num_rows="fixed",
        key=f"val_editor_{mot_sel}_{placa_sel}_{st_sel}_{pagina}_{len(view)}",
        disabled=[c for c in view.columns if c not in ("VALIDAR", col_motor)] if is_admin else list(view.columns),
        column_config={"ID": None,
                       "VALIDAR": st.column_config.CheckboxColumn("Validar", help="Marque para validar este abastecimento"),
                       col_motor: st.column_config.SelectboxColumn("Motorista considerado", options=opcoes, required=False)},
    )
    if not is_admin:
        st.info("Somente o administrador pode validar ou trocar o motorista.")
        return
    st.markdown("#### 🔁 Trocar o motorista de um abastecimento")
    st.caption("Use quando o abastecimento foi feito por um motorista, mas o km rodado é de outro. Filtre acima por placa ou motorista, "
               "escolha o(s) abastecimento(s), indique o motorista correto e clique em trocar. A troca já deixa o abastecimento validado.")
    base_troca = sub.head(500)
    orig_col = base_troca.get("MOTORISTA_ABASTECIMENTO_ORIGINAL", base_troca["CONDUTOR_NORMALIZADO"]).astype(str)
    rotulos = {}
    for i_, d_, p_, l_, k_, m_ in zip(base_troca["ID_CORRECAO"].astype(str),
                                      pd.to_datetime(base_troca["DATA_FILTRO"], errors="coerce").dt.strftime("%d/%m/%Y"),
                                      base_troca["PLACA_PADRONIZADA"].astype(str),
                                      pd.to_numeric(base_troca.get("QTDE_NUM"), errors="coerce").fillna(0),
                                      pd.to_numeric(base_troca.get("KM_ATUAL_NUM"), errors="coerce").fillna(0),
                                      base_troca["MOTORISTA_CONSIDERADO"].fillna("").astype(str)):
        rotulos[i_] = f"{d_} | {p_} | {l_:.1f} L | {k_:.0f} km | {m_ or '(sem motorista)'}"
    for i_, s_ in zip(base_troca["ID_CORRECAO"].astype(str), base_troca["SUSPEITA"].astype(str)):
        if s_.strip() and i_ in rotulos:
            rotulos[i_] += f"  ⚠️ {s_}"
    # Seleções antigas (de outro filtro/página) que não existem mais na lista atual são descartadas
    if st.session_state.get("corr_id") not in ([""] + list(rotulos.keys())):
        st.session_state["corr_id"] = ""
    if "troca_ids" in st.session_state:
        st.session_state["troca_ids"] = [i for i in st.session_state["troca_ids"] if i in rotulos]
    ids_troca = st.multiselect("Abastecimento(s) a trocar", list(rotulos.keys()), format_func=lambda x: rotulos.get(x, x), key="troca_ids")
    novo_mot = st.selectbox("Passar para o motorista (digite para buscar)", [""] + opcoes, key="troca_mot")
    if st.button("🔁 Trocar motorista e validar", key="troca_btn", disabled=not (ids_troca and novo_mot)):
        orig_map = dict(zip(base_troca["ID_CORRECAO"].astype(str), orig_col))
        atual_t = carregar_validacoes_abastecimentos()
        atual_t = atual_t[~atual_t["ID_CONTEUDO"].isin(ids_troca)]
        novas_t = pd.DataFrame({
            "ID_CONTEUDO": ids_troca,
            "MOTORISTA_VALIDADO": novo_mot,
            "MOTORISTA_ORIGINAL": [orig_map.get(i, "") for i in ids_troca],
            "USUARIO": str(st.session_state.get("auth_usuario", "")),
            "DATA_VALIDACAO": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        })
        _salvar_csv_com_backup(pd.concat([atual_t, novas_t], ignore_index=True)[COLUNAS_VALIDACOES], ARQUIVO_VALIDACOES)
        st.success(f"{len(ids_troca)} abastecimento(s) passado(s) para {novo_mot} e validado(s).")
        st.rerun()
    st.markdown("---")

    st.markdown("#### 🛠️ Corrigir KM (ou excluir lançamento duplicado)")
    st.caption("Se o KM veio errado na planilha, informe o KM correto: o consumo (km rodado entre abastecimentos) é recalculado com o valor corrigido. "
               "Se o lançamento estiver duplicado, exclua-o (ele deixa de contar em litros, valor e consumo). Litros e valor também podem ser ajustados.")
    alvo = st.selectbox("Abastecimento", [""] + list(rotulos.keys()), format_func=lambda x: rotulos.get(x, "— escolha —"), key="corr_id")
    _linhas_alvo = base_troca[base_troca["ID_CORRECAO"].astype(str) == alvo] if alvo else base_troca.iloc[0:0]
    if alvo and _linhas_alvo.empty:
        st.info("Esse abastecimento não está mais na lista com os filtros atuais. Escolha novamente.")
    elif alvo:
        lin = _linhas_alvo.iloc[0]
        st.caption(f"Na planilha: placa {lin['PLACA_PLANILHA']} · KM {lin['KM_PLANILHA']:.0f} · {lin['LITROS_PLANILHA']:.2f} L · R$ {lin['VALOR_PLANILHA']:.2f}")
        acao_sel = st.radio("O que fazer", ["Corrigir KM / litros / valor", "Excluir (lançamento duplicado ou inválido)"], horizontal=True, key="corr_acao")
        km_n = lt_n = vl_n = placa_n = None
        if acao_sel.startswith("Corrigir"):
            x1, x2, x3 = st.columns(3)
            km_n = x1.number_input("KM correto", value=float(lin["KM_ATUAL_NUM"] or 0), step=1.0, format="%.0f", key=f"corr_km_{alvo}")
            lt_n = x2.number_input("Litros", value=float(lin["QTDE_NUM"] or 0), step=1.0, format="%.2f", key=f"corr_lt_{alvo}")
            vl_n = x3.number_input("Valor (R$)", value=float(lin["VALOR_NUM"] or 0), step=1.0, format="%.2f", key=f"corr_vl_{alvo}")
            placa_n = st.text_input("Placa correta", value=str(lin["PLACA_PADRONIZADA"]), key=f"corr_placa_{alvo}",
                                    help="Informe a placa onde o abastecimento deveria estar. O consumo é recalculado nas duas placas.")
            placa_n = DataUtils.padronizar_placa(placa_n) if str(placa_n).strip() else str(lin["PLACA_PADRONIZADA"])
            if placa_n != str(lin["PLACA_PADRONIZADA"]) and placa_n not in mapa_frota:
                st.warning("Essa placa não está na frota cadastrada: o tipo do veículo não será identificado. Confira a digitação.")
            if placa_n != str(lin["PLACA_PADRONIZADA"]):
                st.info("Ao trocar a placa, confira também o motorista na tabela acima (ele vem da conciliação das viagens da placa antiga).")
        motivo = st.text_input("Motivo (opcional)", key=f"corr_motivo_{alvo}")
        if st.button("Aplicar correção", key="corr_btn"):
            cor_at = carregar_correcoes_abastecimentos()
            cor_at = cor_at[cor_at["ID_CORRECAO"] != str(lin["ID_CORRECAO"])]
            nova = pd.DataFrame([{
                "ID_CORRECAO": str(lin["ID_CORRECAO"]), "ACAO": "CORRIGIR" if km_n is not None else "EXCLUIR",
                "KM_CORRIGIDO": "" if km_n is None else str(km_n), "LITROS_CORRIGIDO": "" if lt_n is None else str(lt_n),
                "VALOR_CORRIGIDO": "" if vl_n is None else str(vl_n),
                "PLACA_CORRIGIDA": "" if (placa_n is None or placa_n == str(lin["PLACA_PLANILHA"])) else placa_n, "MOTIVO": motivo,
                "USUARIO": str(st.session_state.get("auth_usuario", "")), "DATA_CORRECAO": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}])
            _salvar_csv_com_backup(pd.concat([cor_at, nova], ignore_index=True)[COLUNAS_CORRECOES], ARQUIVO_CORRECOES)
            st.success("Correção aplicada; o consumo foi recalculado.")
            st.rerun()
    ajust = sub_all[sub_all["AJUSTE"] != ""]
    if len(ajust):
        rot_aj = {str(r.ID_CORRECAO): f"{r.AJUSTE} | {r.PLACA_PLANILHA if r.PLACA_PLANILHA == r.PLACA_PADRONIZADA else r.PLACA_PLANILHA + ' → ' + r.PLACA_PADRONIZADA} | {pd.to_datetime(r.DATA_FILTRO).strftime('%d/%m/%Y')} | KM planilha {r.KM_PLANILHA:.0f} → {r.KM_ATUAL_NUM:.0f}"
                  for r in ajust.head(200).itertuples()}
        if st.session_state.get("corr_desfazer") not in ([""] + list(rot_aj.keys())):
            st.session_state["corr_desfazer"] = ""
        des = st.selectbox("Desfazer uma correção/exclusão", [""] + list(rot_aj.keys()), format_func=lambda x: rot_aj.get(x, "— escolha —"), key="corr_desfazer")
        if des and st.button("↩️ Desfazer correção", key="corr_desfazer_btn"):
            cor_at = carregar_correcoes_abastecimentos()
            _salvar_csv_com_backup(cor_at[cor_at["ID_CORRECAO"] != des], ARQUIVO_CORRECOES)
            st.success("Correção desfeita.")
            st.rerun()
    st.markdown("---")

    b1, b2 = st.columns(2)
    salvar = b1.button("💾 Salvar validações marcadas (esta página)", key="val_salvar", use_container_width=True)
    todos = b2.button(f"✔️ Validar TODOS os {len(sub)} filtrados (como estão)", key="val_todos", use_container_width=True)
    if salvar or todos:
        orig = dict(zip(view["ID"], view["VALIDAR"]))
        if todos:
            ed = _view_validacao(sub[sub["STATUS_VALIDACAO_MANUAL"] != "EXCLUIDO"], col_motor)
            ed["VALIDAR"] = True
            trocas = dict(zip(edited["ID"].astype(str), edited[col_motor]))
            ed[col_motor] = [trocas.get(i, m) for i, m in zip(ed["ID"], ed[col_motor])]
            desmarcados = []
        else:
            ed = edited.copy()
            desmarcados = [i for i in ed.loc[~ed["VALIDAR"], "ID"].astype(str) if orig.get(i, False)]
        marcados = ed[ed["VALIDAR"] & (ed["STATUS"] != "EXCLUIDO")]
        sem_mot = marcados[col_motor].isna() | (marcados[col_motor].astype(str).str.strip() == "")
        if sem_mot.any():
            st.warning(f"{int(sem_mot.sum())} abastecimento(s) sem motorista foram ignorados: escolha o motorista antes de validar.")
            marcados = marcados[~sem_mot]
        atual = carregar_validacoes_abastecimentos()
        atual = atual[~atual["ID_CONTEUDO"].isin(marcados["ID"].astype(str).tolist() + desmarcados)]
        novas = pd.DataFrame({
            "ID_CONTEUDO": marcados["ID"].astype(str).values,
            "MOTORISTA_VALIDADO": marcados[col_motor].astype(str).values,
            "MOTORISTA_ORIGINAL": marcados["ORIGINAL NA PLANILHA"].astype(str).values,
            "USUARIO": str(st.session_state.get("auth_usuario", "")),
            "DATA_VALIDACAO": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        })
        _salvar_csv_com_backup(pd.concat([atual, novas], ignore_index=True)[COLUNAS_VALIDACOES], ARQUIVO_VALIDACOES)
        st.success(f"{len(novas)} validação(ões) salva(s); {len(desmarcados)} removida(s).")
        st.rerun()


config, loader, engine, precos, frota, mapa_frota, abastecimentos, eventos = carregar_base(_CACHE_BASE_TOKEN)
cadastro = loader.carregar_cadastro_motoristas()  # leve: lido a cada execução, sem recarregar planilhas
abastecimentos, eventos = aplicar_aliases_motoristas(abastecimentos, eventos)
abastecimentos, eventos = aplicar_validacoes_manuais(abastecimentos, eventos)
cadastro_all = cadastro.copy()

# Restringe todo o aplicativo à filial vinculada ao usuário de consulta.
if not is_admin and FILIAL_ACESSO not in ("", "TODAS"):
    cadastro = cadastro[cadastro["BASE_CADASTRO"].apply(DataUtils.normalizar_texto) == FILIAL_ACESSO].copy()
    nomes_visiveis = set(cadastro["MOTORISTA_CADASTRO"].astype(str))
    placas_visiveis = set(eventos.loc[eventos["CONDUTOR_NORMALIZADO"].isin(nomes_visiveis), "PLACA_PADRONIZADA"].dropna().astype(str))
    frota = frota[frota["PLACA_PADRONIZADA"].isin(placas_visiveis)].copy()

if "ausencias" not in st.session_state: st.session_state.ausencias = carregar_ausencias()
if "desclassificacoes" not in st.session_state: st.session_state.desclassificacoes = carregar_desclassificacoes()
if "categorias_vigencia" not in st.session_state: st.session_state.categorias_vigencia = carregar_categorias_vigencia()
if "mapa_cat_custom" not in st.session_state: st.session_state.mapa_cat_custom = carregar_categorias_customizadas()
if "excesso_velocidade" not in st.session_state: st.session_state.excesso_velocidade = carregar_excesso_velocidade()
if "controle_jornada" not in st.session_state: st.session_state.controle_jornada = carregar_controle_jornada()

datas_validas = abastecimentos["DATA_FILTRO"].dropna() if "DATA_FILTRO" in abastecimentos.columns else eventos["DATA_NUM"].dropna()
min_dt = datas_validas.min().date() if not datas_validas.empty else date(2026,1,1)
max_dt = datas_validas.max().date() if not datas_validas.empty else date(2026,12,31)

def _token_dados_app():
    """Assinatura dos arquivos de dados gravados pelo app: muda só quando alguém lança/edita algo."""
    saida = []
    try:
        for root, dirs, files in os.walk(DATA_DIR):
            dirs[:] = [d for d in dirs if d not in ("backups", "__pycache__") and not d.startswith(".")]
            for n in files:
                if n in ("temas_usuarios.json",) or n.endswith(".tmp"):
                    continue
                if os.path.splitext(n)[1].lower() in (".csv", ".json", ".parquet"):
                    e = os.stat(os.path.join(root, n))
                    saida.append((n, e.st_mtime_ns, e.st_size))
    except OSError:
        pass
    return tuple(sorted(saida))

def _copiar_res(x):
    if isinstance(x, pd.DataFrame):
        return x.copy()
    if isinstance(x, (tuple, list)):
        return type(x)(_copiar_res(i) for i in x)
    return x

def _memo(chave, fn):
    memo = getattr(_PERSIST, "memo", None)
    if memo is None:
        memo = _PERSIST.memo = {}
    if chave in memo:
        return _copiar_res(memo[chave])
    val = fn()
    if len(memo) >= 12:
        memo.pop(next(iter(memo)))
    memo[chave] = val
    return _copiar_res(val)

def carregar_interacoes_manuais_automatico(dt_ini, dt_fim):
    chave = ("interacoes", str(dt_ini), str(dt_fim), _token_arquivos_interacoes(), _token_dados_app())
    return _memo(chave, lambda: _carregar_interacoes_manuais_raw(dt_ini, dt_fim))

def _categoria_eventos_auto(auto, base):
    """Categoria de cada motorista (para o valor por evento): a do resultado; senão, a do cadastro."""
    auto = auto.copy()
    mapa_cat = {}
    try:
        rr = base[-1]
        if isinstance(rr, pd.DataFrame) and not rr.empty and "MOTORISTA" in rr.columns and "CATEGORIA" in rr.columns:
            mapa_cat = {DataUtils.normalizar_texto(m): normalizar_categoria_evento(c) for m, c in zip(rr["MOTORISTA"], rr["CATEGORIA"]) if str(m).strip()}
    except Exception:
        pass
    mapa_cad = {}
    try:
        for _, r in cadastro.iterrows():
            mapa_cad[DataUtils.normalizar_texto(r.get("MOTORISTA_CADASTRO", ""))] = normalizar_categoria_evento(r.get("TIPO_CADASTRO", ""))
    except Exception:
        pass
    auto["CATEGORIA"] = auto["MOTORISTA"].map(lambda m: mapa_cat.get(m) or mapa_cad.get(m) or "")
    return auto

def carregar_excesso_velocidade_automatico(dt_ini, dt_fim, *a, **k):
    chave = ("vel", str(dt_ini), str(dt_fim), _token_arquivos_velocidade(), _token_dados_app())
    return _memo(chave, lambda: _carregar_excesso_velocidade_automatico_raw(dt_ini, dt_fim, *a, **k))

def aplicar_filtros_st(dt_ini, dt_fim, motorista, placa, categoria, filial):
    chave = ("filtros", str(dt_ini), str(dt_fim), motorista, placa, categoria, filial,
             bool(is_admin), str(FILIAL_ACESSO), _CACHE_BASE_TOKEN, _token_dados_app())
    return _memo(chave, lambda: _aplicar_filtros_st_raw(dt_ini, dt_fim, motorista, placa, categoria, filial))

def _aplicar_filtros_st_raw(dt_ini, dt_fim, motorista, placa, categoria, filial):
    if not is_admin and FILIAL_ACESSO not in ("", "TODAS"):
        filial = FILIAL_ACESSO
    di = dt_ini.strftime('%d/%m/%Y') if isinstance(dt_ini, date) else str(dt_ini)
    df = dt_fim.strftime('%d/%m/%Y') if isinstance(dt_fim, date) else str(dt_fim)
    base = aplicar_filtros(di, df, motorista, placa, categoria, filial, st.session_state.ausencias, st.session_state.desclassificacoes, st.session_state.mapa_cat_custom)

    def _eventos_no_periodo(df_eventos):
        if df_eventos is None or df_eventos.empty:
            return df_eventos
        tmp = df_eventos.copy()
        if "DATA_EVENTO" not in tmp.columns:
            return pd.DataFrame()
        datas = tmp["DATA_EVENTO"].apply(parse_data_filtro)
        ini = pd.Timestamp(dt_ini).normalize() if isinstance(dt_ini, (date, datetime, pd.Timestamp)) else parse_data_filtro(dt_ini)
        fim = pd.Timestamp(dt_fim).normalize() if isinstance(dt_fim, (date, datetime, pd.Timestamp)) else parse_data_filtro(dt_fim)
        mask = datas.notna()
        if ini is not None and pd.notna(ini):
            mask &= datas >= pd.Timestamp(ini).normalize()
        if fim is not None and pd.notna(fim):
            mask &= datas <= pd.Timestamp(fim).normalize()
        return tmp.loc[mask].copy()

    # EXCESSO DE VELOCIDADE: o extrato oficial da competência substitui
    # os lançamentos manuais daquela competência quando encontrado.
    automatico = carregar_excesso_velocidade_automatico(dt_ini, dt_fim)
    if automatico is not None and not automatico.empty:
        auto = automatico.copy()
        # A categoria do desconto segue a categoria calculada para o motorista.
        mapa_cat = {}
        if len(base) > 0 and isinstance(base[-1], pd.DataFrame) and not base[-1].empty:
            rr = base[-1].copy()
            if "MOTORISTA" in rr.columns and "CATEGORIA" in rr.columns:
                mapa_cat = {DataUtils.normalizar_texto(m): normalizar_categoria_evento(c)
                            for m,c in zip(rr["MOTORISTA"], rr["CATEGORIA"]) if str(m).strip()}
        if "CATEGORIA" not in auto.columns:
            auto["CATEGORIA"] = ""
        auto["CATEGORIA"] = auto["MOTORISTA"].map(mapa_cat).fillna("")
        # Fallback para o cadastro oficial, caso o motorista não esteja no resumo.
        if "CATEGORIA" in auto.columns:
            mapa_cad = {}
            try:
                for _,r in cadastro.iterrows():
                    mapa_cad[DataUtils.normalizar_texto(r.get("MOTORISTA_CADASTRO",""))] = normalizar_categoria_evento(r.get("TIPO_CADASTRO",""))
            except Exception:
                mapa_cad = {}
            auto["CATEGORIA"] = auto.apply(
                lambda r: r["CATEGORIA"] if str(r.get("CATEGORIA"," ")).strip() else mapa_cad.get(DataUtils.normalizar_texto(r.get("MOTORISTA","")), ""),
                axis=1,
            )
        df_excesso = auto
    else:
        df_excesso = _eventos_no_periodo(st.session_state.excesso_velocidade)

    automatico_j = carregar_interacoes_manuais_automatico(dt_ini, dt_fim)
    if automatico_j is not None and not automatico_j.empty:
        df_jornada = _categoria_eventos_auto(automatico_j, base)
    else:
        df_jornada = _eventos_no_periodo(st.session_state.controle_jornada)
    return recalcular_saida_dashboard(base, df_excesso, df_jornada)


def _motoristas_filial(df):
    """Restringe registros de eventos/cadastros à filial do usuário logado."""
    if df is None or df.empty or is_admin or FILIAL_ACESSO in ("", "TODAS"):
        return df
    tmp = df.copy()
    nomes = {DataUtils.normalizar_texto(x) for x in cadastro["MOTORISTA_CADASTRO"].dropna().astype(str)}
    if "MOTORISTA" in tmp.columns:
        return tmp[tmp["MOTORISTA"].fillna("").apply(DataUtils.normalizar_texto).isin(nomes)].copy()
    return tmp

def filtrar_ausencias_competencia(df_ausencias, data_inicio_comp, data_fim_comp):
    """Mostra somente afastamentos que tenham interseção com a competência 26-25.

    Ex.: 04/08-25/08 aparece em agosto e não aparece em setembro.
    Ex.: 04/08-02/09 aparece em agosto com 22 dias e em setembro com 8 dias.
    """
    if df_ausencias is None or df_ausencias.empty:
        return pd.DataFrame(columns=list(df_ausencias.columns) if df_ausencias is not None else [])
    ini = pd.Timestamp(data_inicio_comp).normalize()
    fim = pd.Timestamp(data_fim_comp).normalize()
    linhas=[]
    for idx,row in df_ausencias.reset_index().rename(columns={"index":"_INDICE_ORIGINAL"}).iterrows():
        di=parse_data_filtro(row.get("DATA_INICIO","")); df=parse_data_filtro(row.get("DATA_FIM",""))
        if di is None: continue
        di=pd.Timestamp(di).normalize()
        if df is None:
            n=pd.to_numeric(row.get("DIAS",0),errors="coerce")
            try: n=int(n)
            except Exception: n=0
            if n<=0: continue
            df=di+pd.Timedelta(days=n-1)
        else: df=pd.Timestamp(df).normalize()
        if df < di: continue
        inter_ini=max(di,ini); inter_fim=min(df,fim)
        if inter_ini <= inter_fim:
            novo=row.copy()
            novo["DIAS_COMPETENCIA"]=int((inter_fim-inter_ini).days+1)
            novo["_INDICE_ORIGINAL"]=int(row["_INDICE_ORIGINAL"])
            linhas.append(novo)
    if not linhas: return pd.DataFrame(columns=list(df_ausencias.columns)+["DIAS_COMPETENCIA","_INDICE_ORIGINAL"])
    return pd.DataFrame(linhas)

def ausencia_label(i, row):
    return f"[{i}] {row.get('MOTORISTA','')} — {row.get('TIPO_AUSENCIA','')} — {row.get('DATA_INICIO','')} até {row.get('DATA_FIM','')} ({row.get('DIAS',0)} dias)"

def descl_label(i, row):
    return f"[{i}] {row.get('MOTORISTA','')} — {str(row.get('CRITERIO','')).split('[',1)[0].strip()} — {row.get('DATA_EVENTO','')}"

def competencia_26_25(data_ref):
    """Retorna o início e o fim da competência que vai do dia 26 ao dia 25."""
    d = pd.Timestamp(data_ref).normalize()
    if d.day >= 26:
        inicio = d.replace(day=26)
        fim = (inicio + pd.DateOffset(months=1)).replace(day=25)
    else:
        fim = d.replace(day=25)
        inicio = (fim - pd.DateOffset(months=1)).replace(day=26)
    return inicio.date(), fim.date()

def gerar_competencias(min_data, max_data):
    """Gera as competências completas que cobrem o intervalo da base."""
    inicio, _ = competencia_26_25(min_data)
    _, fim = competencia_26_25(max_data)
    competencias = []
    cursor = pd.Timestamp(inicio)
    limite = pd.Timestamp(fim)
    while cursor <= limite:
        fim_comp = (cursor + pd.DateOffset(months=1)).replace(day=25)
        competencia_mes = fim_comp.strftime('%m/%Y')
        label = f"Competência {competencia_mes} — {cursor.strftime('%d/%m/%Y')} a {fim_comp.strftime('%d/%m/%Y')}"
        competencias.append((label, cursor.date(), fim_comp.date()))
        cursor = (cursor + pd.DateOffset(months=1)).replace(day=26)
    return competencias

def _hoje_brasil():
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("America/Sao_Paulo")).date()
    except Exception:
        return date.today()

def _max_data_lancamentos():
    """Maior data já lançada no sistema (ausências / desclassificações), para abrir a competência correspondente."""
    mx = None
    try:
        for chave, cols in (("ausencias", ["DATA_INICIO", "DATA_FIM"]), ("desclassificacoes", ["DATA_EVENTO"])):
            df_l = st.session_state.get(chave)
            if df_l is None or len(df_l) == 0:
                continue
            for c in cols:
                if c in df_l.columns:
                    d = pd.to_datetime(df_l[c], dayfirst=True, errors="coerce").max()
                    if pd.notna(d) and (mx is None or d.date() > mx):
                        mx = d.date()
    except Exception:
        pass
    return mx

# A lista de competências não depende mais só dos abastecimentos importados: a competência em
# andamento (pela data de hoje) e as que já têm lançamentos passam a existir automaticamente.
_hoje = _hoje_brasil()
_ref_max = max(max_dt, _hoje)
_lanc = _max_data_lancamentos()
if _lanc:
    _ref_max = max(_ref_max, min(_lanc, (pd.Timestamp(_hoje) + pd.Timedelta(days=40)).date()))
_ref_padrao = _hoje if _hoje >= min_dt else max_dt
competencias_disponiveis = gerar_competencias(min_dt, _ref_max)
competencias_labels = [c[0] for c in competencias_disponiveis]
competencia_padrao = next(
    (label for label, ini_c, fim_c in competencias_disponiveis
     if ini_c <= _ref_padrao <= fim_c),
    competencias_labels[-1] if competencias_labels else ""
)
competencia_lookup = {label: (ini_c, fim_c) for label, ini_c, fim_c in competencias_disponiveis}
competencia_padrao_ini, competencia_padrao_fim = competencia_lookup.get(competencia_padrao, (min_dt, max_dt))
st.session_state.mapa_cat_custom = categorias_ativas_na_competencia(st.session_state.categorias_vigencia, competencia_padrao_ini, competencia_padrao_fim)

# Valores iniciais para os filtros
initial = aplicar_filtros_st(min_dt, max_dt, "TODOS", "", "TODAS", "TODAS")
res_initial = initial[-1]
mots_cad_iniciais = cadastro_all[cadastro_all.get("STATUS", "ATIVO").astype(str).str.upper().eq("ATIVO")] if "STATUS" in cadastro_all.columns else cadastro_all.copy()
mots_lista = ["TODOS"] + sorted(mots_cad_iniciais["MOTORISTA_CADASTRO"].dropna().astype(str).unique().tolist())
cats_lista = ["TODAS"] + sorted(res_initial["CATEGORIA"].dropna().unique().tolist())
filiais_lista = ([FILIAL_ACESSO] if (not is_admin and FILIAL_ACESSO not in ("", "TODAS")) else ["TODAS"] + sorted([str(x) for x in cadastro["BASE_CADASTRO"].dropna().unique() if str(x).strip()]) )


def _limpar_filtros():
    st.session_state["flt_mot"] = "TODOS"
    st.session_state["flt_placa"] = ""
    st.session_state["flt_cat"] = "TODAS"
    if is_admin:
        st.session_state["flt_filial"] = "TODAS"


with st.sidebar:
    st.markdown("## 🔐 Acesso")
    perfil_label = "Administrador" if is_admin else "Consulta"
    st.markdown(
        f"<div class='side-user'>"
        f"<div class='su-name'>👤 {_html.escape(str(st.session_state.auth_usuario))}</div>"
        f"<div class='su-line'>Perfil: {perfil_label}</div>"
        f"<div class='su-line'>Filial: {FILIAL_ACESSO if FILIAL_ACESSO else 'TODAS'}</div></div>",
        unsafe_allow_html=True,
    )
    if st.button("🚪 Sair", key="btn_logout", use_container_width=True):
        st.session_state.auth_ok = False
        st.session_state.auth_usuario = ""
        st.session_state.auth_perfil = ""
        st.rerun()

    st.markdown("## 🔎 Filtros")
    st.markdown("### 📅 Competência de pagamento")
    st.caption("Cada competência considera o período do dia 26 ao dia 25 do mês seguinte.")
    competencia_selecionada = st.selectbox(
        "Selecionar competência",
        competencias_labels,
        index=competencias_labels.index(competencia_padrao) if competencia_padrao in competencias_labels else 0,
        help="Ex.: Competência 08/2026 = 26/07/2026 a 25/08/2026."
    )
    dt_ini, dt_fim = competencia_lookup.get(competencia_selecionada, (min_dt, max_dt))
    st.session_state.mapa_cat_custom = categorias_ativas_na_competencia(st.session_state.categorias_vigencia, dt_ini, dt_fim)

    st.markdown(
        f"<div class='side-periodo'>"
        f"<div class='sp-l'>PERÍODO SELECIONADO</div>"
        f"<div class='sp-v'>{dt_ini.strftime('%d/%m/%Y')} → {dt_fim.strftime('%d/%m/%Y')}</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    # Valores guardados que não existem mais na lista atual são descartados (evita erro ao trocar de competência)
    for _k, _op in (("flt_mot", mots_lista), ("flt_cat", cats_lista), ("flt_filial", filiais_lista)):
        if _k in st.session_state and st.session_state[_k] not in _op:
            st.session_state[_k] = _op[0]
    mot = st.selectbox("Motorista", mots_lista, key="flt_mot")
    placa = st.text_input("Placa", key="flt_placa")
    cat = st.selectbox("Categoria", cats_lista, key="flt_cat")
    filial = st.selectbox("Filial / Base", filiais_lista, disabled=(not is_admin), key="flt_filial")
    st.button("🔄 Limpar filtros", use_container_width=True, on_click=_limpar_filtros, help="Volta motorista, placa, categoria e filial ao padrão (a competência escolhida é mantida).")

render_hero(dt_ini, dt_fim)

current = aplicar_filtros_st(dt_ini, dt_fim, mot, placa, cat, filial)
(f_premio, f_gasto, f_km, f_litros, f_media, f_mots, res_view, rh_view, det_view, df_multi, mots_multi, res_f) = current

kpis=st.columns(6)
for c,(lab,val) in zip(kpis,[("💰 Total em Prêmios",f_premio),("⛽ Gasto Combustível",f_gasto),("📍 KM Rodados",f_km),("🧪 Litros",f_litros),("🎯 Média KM/L",f_media),("👥 Motoristas",f_mots)]):
    c.markdown(kpi_html(lab,val),unsafe_allow_html=True)

tab_labels=["📈 Dashboard Gráfico","📊 Resumo","⛽ Abastecimentos","✅ Validação e Múltiplas Placas","🏷️ Categorias por Placa","⚙️ Cadastros","📄 Recibos","🏥 Ausências","🚨 Excesso de Velocidade","⏱️ Controle de Jornada","🚫 Desclassificações","👔 Relatório RH"]
if is_admin:
    tab_labels.append("🔐 Usuários")
    tab_labels.append("💾 Backup e Segurança")
if st.session_state.get("aba_ativa") not in tab_labels:
    st.session_state["aba_ativa"] = tab_labels[0]
st.markdown('<div class="nav-marker"></div>', unsafe_allow_html=True)
st.radio("Seção", tab_labels, key="aba_ativa", horizontal=True, label_visibility="collapsed")
_ABA_ATIVA = tab_labels.index(st.session_state["aba_ativa"])
BACKUP_TAB_INDEX = len(tab_labels) - 1 if is_admin else None
if _ABA_ATIVA == 0:
    st.markdown("### 📈 Visão Gerencial da Competência")
    st.caption(f"Período: {dt_ini.strftime('%d/%m/%Y')} → {dt_fim.strftime('%d/%m/%Y')} | Todos os gráficos acompanham os filtros da lateral.")

    def _brl(v):
        try: return f"R$ {float(v):,.2f}".replace(",","X").replace(".",",").replace("X",".")
        except Exception: return "R$ 0,00"
    def _int(v):
        try: return f"{float(v):,.0f}".replace(",",".")
        except Exception: return "0"
    def _lit(v):
        try: return f"{float(v):,.1f} L".replace(",","X").replace(".",",").replace("X",".")
        except Exception: return "0,0 L"
    def _km(v):
        try: return f"{float(v):,.0f} km".replace(",",".")
        except Exception: return "0 km"

    if res_f.empty:
        st.info("Não há dados para os filtros selecionados.")
    else:

        premio_cat=res_f.groupby("CATEGORIA",dropna=False)["PREMIO"].sum().sort_values(ascending=False).to_frame("VALOR"); premio_cat.index=premio_cat.index.fillna("SEM CATEGORIA")
        premio_filial=res_f.assign(BASE=res_f["BASE"].fillna("SEM FILIAL").astype(str).replace({"": "SEM FILIAL"})).groupby("BASE")["PREMIO"].sum().sort_values(ascending=False).to_frame("VALOR")
        top_mots=res_f[["MOTORISTA","PREMIO"]].copy().sort_values("PREMIO",ascending=False).head(7).set_index("MOTORISTA").rename(columns={"PREMIO":"VALOR"})
        consumo_cat=res_f.groupby("CATEGORIA",dropna=False)[["KM_TOTAL","LITROS_TOTAL"]].sum().sort_values("KM_TOTAL",ascending=False); consumo_cat.index=consumo_cat.index.fillna("SEM CATEGORIA")

        _prem=pd.to_numeric(res_f["PREMIO"],errors="coerce").fillna(0)
        st.markdown(overview_html(len(res_f),int((_prem>0).sum()),float(_prem[_prem>0].mean()) if (_prem>0).any() else 0.0,f_premio,f_km,f_media,_brl,tooltip_sem_premio_html(res_f)),unsafe_allow_html=True)

        c1,c2=st.columns(2)
        with c1: barras_html("💰 Prêmio por Categoria",f"Total {_brl(premio_cat['VALOR'].sum())}",premio_cat,_brl,0)
        with c2: barras_html("🏢 Prêmio por Filial",f"{len(premio_filial)} filial(is) na competência",premio_filial,_brl,1)
        _b = res_f["BASE"].fillna("").astype(str).str.strip()
        if (_b == "").any():
            import difflib
            _nome = next((c for c in ("MOTORISTA", "CONDUTOR_NORMALIZADO", "CONDUTOR") if c in res_f.columns), None)
            _sem = res_f.loc[_b == ""]
            with st.expander(f"🔎 Ver os {len(_sem)} motorista(s) sem filial"):
                _cols = [c for c in (_nome, "PREMIO") if c]
                st.dataframe(_sem[_cols], use_container_width=True, hide_index=True)
                st.caption("O sistema liga o motorista ao cadastro pelo NOME EXATO. Se o nome na planilha de abastecimento for diferente do cadastro "
                           "(ex.: “DO” x “DOS”, “DA SILVA” x “SILVA”), ele fica sem filial. Veja abaixo o que acontece com cada um.")
                _cad_up = cadastro_all["MOTORISTA_CADASTRO"].dropna().astype(str).str.strip().str.upper() if "cadastro_all" in globals() else cadastro["MOTORISTA_CADASTRO"].dropna().astype(str).str.strip().str.upper()
                _cad_nomes = sorted(set(_cad_up))
                for _n in sorted(set(_sem[_nome].astype(str).str.strip().str.upper())) if _nome else []:
                    if _n in set(_cad_nomes):
                        st.warning(f"**{_n}** está no cadastro com este nome, mas a filial (base) está em branco. Edite o cadastro e informe a filial.")
                        continue
                    sug = difflib.get_close_matches(_n, _cad_nomes, n=5, cutoff=0.5)
                    st.markdown(f"**{_n}** — não existe no cadastro com esse nome exato.")
                    if is_admin:
                        esc = st.selectbox("Vincular ao motorista do cadastro", [""] + sug + [x for x in _cad_nomes if x not in sug],
                                           key=f"alias_sel_{_n}", help="As sugestões mais parecidas aparecem primeiro.")
                        if esc and st.button(f"Vincular {_n} → {esc}", key=f"alias_btn_{_n}"):
                            al_at = carregar_aliases_motoristas()
                            al_at = al_at[al_at["NOME_PLANILHA"].str.strip().str.upper() != _n]
                            novo_al = pd.DataFrame([{"NOME_PLANILHA": _n, "NOME_CADASTRO": esc, "USUARIO": str(st.session_state.get("auth_usuario", "")),
                                                     "DATA_VINCULO": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}])
                            _salvar_csv_com_backup(pd.concat([al_at, novo_al], ignore_index=True)[COLUNAS_ALIASES], ARQUIVO_ALIASES_MOTORISTAS)
                            st.success("Vínculo salvo.")
                            st.rerun()
                    else:
                        st.caption("Peça ao administrador para vincular este nome ao cadastro.")

        km_df=consumo_cat[["KM_TOTAL"]].rename(columns={"KM_TOTAL":"VALOR"}); lit_df=consumo_cat[["LITROS_TOTAL"]].rename(columns={"LITROS_TOTAL":"VALOR"})
        c3,c4=st.columns(2)
        with c3: barras_html("📍 KM por Categoria",f"Total {_km(km_df['VALOR'].sum())}",km_df,_km,0)
        with c4: barras_html("🧪 Litros por Categoria",f"Total {_lit(lit_df['VALOR'].sum())}",lit_df,_lit,1)

        des=[]
        if "DESCONTO_EXCESSO_VELOCIDADE" in res_f.columns: des.append(("Velocidade",float(pd.to_numeric(res_f["DESCONTO_EXCESSO_VELOCIDADE"],errors="coerce").fillna(0).sum())))
        if "DESCONTO_CONTROLE_JORNADA" in res_f.columns: des.append(("Jornada",float(pd.to_numeric(res_f["DESCONTO_CONTROLE_JORNADA"],errors="coerce").fillna(0).sum())))
        dfd=pd.DataFrame(des,columns=["TIPO","VALOR"]).set_index("TIPO") if des else pd.DataFrame({"VALOR":[0]},index=["Sem descontos"])
        c5,c6=st.columns(2)
        with c5: barras_html("🏅 Top 7 Motoristas por Prêmio","Maiores prêmios da competência",top_mots,_brl,0)
        with c6: barras_html("📉 Descontos por Pilar",f"Total {_brl(dfd['VALOR'].sum())}",dfd,_brl,4)

        ev=[]
        if "EVENTOS_EXCESSO_VELOCIDADE" in res_f.columns: ev.append(("Velocidade",float(pd.to_numeric(res_f["EVENTOS_EXCESSO_VELOCIDADE"],errors="coerce").fillna(0).sum())))
        if "EVENTOS_CONTROLE_JORNADA" in res_f.columns: ev.append(("Jornada",float(pd.to_numeric(res_f["EVENTOS_CONTROLE_JORNADA"],errors="coerce").fillna(0).sum())))
        if ev:
            evdf=pd.DataFrame(ev,columns=["TIPO","VALOR"]).set_index("TIPO")
            barras_html("⚠️ Eventos dos Pilares","Ocorrências registradas na competência",evdf,_int,2)
if _ABA_ATIVA == 1:
    st.subheader("📊 Resumo de Abastecimentos")
    st.caption(
        f"Visão consolidada dos abastecimentos da competência "
        f"{dt_ini.strftime('%d/%m/%Y')} → {dt_fim.strftime('%d/%m/%Y')}, "
        "respeitando os filtros e a filial autorizada do usuário."
    )

    # KM/Média: usamos os eventos calculados na base COMPLETA, mas restringimos
    # exatamente aos abastecimentos que aparecem em det_view (já filtrados por
    # competência + usuário/filial + motorista + placa + categoria).
    # Assim o KM_ANTERIOR continua vindo do histórico da placa, sem misturar
    # outras filiais/motoristas com o resumo atual.
    evt_resumo = eventos.copy() if eventos is not None else pd.DataFrame()
    if not evt_resumo.empty and det_view is not None and not det_view.empty:
        if "ID_ABASTECIMENTO" in evt_resumo.columns and "ID_ABASTECIMENTO" in det_view.columns:
            ids_periodo = set(det_view["ID_ABASTECIMENTO"].fillna("").astype(str).tolist())
            evt_resumo = evt_resumo[
                evt_resumo["ID_ABASTECIMENTO"].fillna("").astype(str).isin(ids_periodo)
            ].copy()
        else:
            # Fallback para bases antigas.
            evt_resumo = aplicar_periodo(evt_resumo) if 'aplicar_periodo' in globals() else evt_resumo

    ab_km = 0.0
    ab_litros = 0.0
    ab_gasto = 0.0
    ab_qtd = len(det_view) if det_view is not None else 0

    if not evt_resumo.empty:
        evt_validos = (
            evt_resumo[evt_resumo["REGISTRO_CONSUMO_VALIDO"]].copy()
            if "REGISTRO_CONSUMO_VALIDO" in evt_resumo.columns
            else evt_resumo.copy()
        )
        if "KM_CONSUMO" in evt_validos.columns:
            ab_km = float(pd.to_numeric(evt_validos["KM_CONSUMO"], errors="coerce").fillna(0).sum())

    # Litros e gasto são os abastecimentos efetivamente exibidos no resumo.
    # Não usamos a soma de todos os eventos da base, para não misturar outras
    # filiais/motoristas.
    if det_view is not None and not det_view.empty:
        if "QTDE_NUM" in det_view.columns:
            ab_litros = float(pd.to_numeric(det_view["QTDE_NUM"], errors="coerce").fillna(0).sum())
        if "VALOR_NUM" in det_view.columns:
            ab_gasto = float(pd.to_numeric(det_view["VALOR_NUM"], errors="coerce").fillna(0).sum())

    ab_media = (ab_km / ab_litros) if ab_litros > 0 else 0.0

    def _fmt_brl(v):
        return f"R$ {float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def _fmt_num(v, dec=1):
        return f"{float(v):,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")

    a1, a2, a3, a4, a5 = st.columns(5)
    a1.metric("⛽ Abastecimentos", f"{ab_qtd:,}".replace(",", "."))
    a2.metric("💰 Gasto com Combustível", _fmt_brl(ab_gasto))
    a3.metric("📍 KM", f"{_fmt_num(ab_km,1)} km")
    a4.metric("🧪 Litros", f"{_fmt_num(ab_litros,1)} L")
    a5.metric("🎯 Média", f"{_fmt_num(ab_media,2)} km/L")

    if det_view is not None and not det_view.empty:
        resumo_abast = det_view.copy()
        nome_col = "CONDUTOR_NORMALIZADO" if "CONDUTOR_NORMALIZADO" in resumo_abast.columns else None
        if nome_col:
            resumo_abast["MOTORISTA"] = resumo_abast[nome_col].astype(str)
        else:
            resumo_abast["MOTORISTA"] = "SEM MOTORISTA"

        # KM/L por motorista usa somente os eventos selecionados acima.
        evt_mot = (
            evt_resumo[evt_resumo["REGISTRO_CONSUMO_VALIDO"]].copy()
            if (not evt_resumo.empty and "REGISTRO_CONSUMO_VALIDO" in evt_resumo.columns)
            else evt_resumo.copy()
        )
        if not evt_mot.empty:
            evt_mot["MOTORISTA"] = evt_mot["CONDUTOR_NORMALIZADO"].astype(str)
            km_agg = evt_mot.groupby("MOTORISTA", as_index=False).agg(
                KM=("KM_CONSUMO", "sum"),
                LITROS_VALIDOS=("LITROS_CONSUMO", "sum"),
            )
            # Para o resumo, os litros do motorista devem refletir todos os
            # abastecimentos exibidos, mesmo quando o primeiro abastecimento
            # daquela placa não pode gerar KM de consumo.
            litros_det = resumo_abast.groupby("MOTORISTA", as_index=False)["QTDE_NUM"].sum().rename(columns={"QTDE_NUM": "LITROS"})
            km_agg = km_agg.drop(columns=["LITROS_VALIDOS"], errors="ignore").merge(litros_det, on="MOTORISTA", how="outer")
        else:
            km_agg = pd.DataFrame(columns=["MOTORISTA", "KM", "LITROS"])

        resumo_motorista = resumo_abast.groupby("MOTORISTA", as_index=False).agg(ABASTECIMENTOS=("MOTORISTA", "size"))
        if not km_agg.empty:
            gasto_mot = resumo_abast.groupby("MOTORISTA", as_index=False)["VALOR_NUM"].sum().rename(columns={"VALOR_NUM":"GASTO"}) if "VALOR_NUM" in resumo_abast.columns else pd.DataFrame(columns=["MOTORISTA","GASTO"])
            resumo_motorista = resumo_motorista.merge(km_agg, on="MOTORISTA", how="left").merge(gasto_mot, on="MOTORISTA", how="left")
        else:
            resumo_motorista["KM"] = 0.0
            resumo_motorista["LITROS"] = 0.0
            resumo_motorista["GASTO"] = 0.0
        if "KM" in resumo_motorista.columns and "LITROS" in resumo_motorista.columns:
            resumo_motorista["MÉDIA KM/L"] = (
                pd.to_numeric(resumo_motorista["KM"], errors="coerce").fillna(0) /
                pd.to_numeric(resumo_motorista["LITROS"], errors="coerce").replace(0, pd.NA)
            ).fillna(0)
        else:
            resumo_motorista["MÉDIA KM/L"] = 0.0

        sort_col = "GASTO" if "GASTO" in resumo_motorista.columns else "ABASTECIMENTOS"
        resumo_motorista = resumo_motorista.sort_values(sort_col, ascending=False)

        if "GASTO" in resumo_motorista.columns:
            resumo_motorista["GASTO"] = resumo_motorista["GASTO"].map(_fmt_brl)
        if "KM" in resumo_motorista.columns:
            resumo_motorista["KM"] = resumo_motorista["KM"].map(lambda x: f"{_fmt_num(x,1)} km")
        if "LITROS" in resumo_motorista.columns:
            resumo_motorista["LITROS"] = resumo_motorista["LITROS"].map(lambda x: f"{_fmt_num(x,1)} L")
        resumo_motorista["MÉDIA KM/L"] = resumo_motorista["MÉDIA KM/L"].map(lambda x: _fmt_num(x,2))

        st.markdown("#### 👥 Resumo por Motorista")
        st.dataframe(resumo_motorista, use_container_width=True, hide_index=True)

        st.markdown("#### ⛽ Últimos abastecimentos do período")
        colunas_abast = [c for c in ["DATA_FILTRO", "CONDUTOR_NORMALIZADO", "PLACA_PADRONIZADA", "TIPO", "KM_ATUAL_NUM", "QTDE_NUM", "VALOR_NUM"] if c in resumo_abast.columns]
        sort_cols = [c for c in ["DATA_FILTRO", "_ORDEM_ORIGINAL"] if c in resumo_abast.columns]
        ultimos = resumo_abast.sort_values(sort_cols, ascending=True) if sort_cols else resumo_abast.copy()
        if colunas_abast:
            exib = ultimos[colunas_abast].tail(20).copy().rename(columns={
                "DATA_FILTRO":"DATA", "CONDUTOR_NORMALIZADO":"MOTORISTA", "PLACA_PADRONIZADA":"PLACA",
                "TIPO":"CATEGORIA", "KM_ATUAL_NUM":"KM", "QTDE_NUM":"LITROS", "VALOR_NUM":"VALOR"
            })
            if "DATA" in exib.columns:
                exib["DATA"] = exib["DATA"].apply(lambda x: x.strftime("%d/%m/%Y") if hasattr(x, "strftime") else str(x))
            if "KM" in exib.columns:
                exib["KM"] = pd.to_numeric(exib["KM"], errors="coerce").fillna(0).map(lambda x: _fmt_num(x,1))
            if "LITROS" in exib.columns:
                exib["LITROS"] = pd.to_numeric(exib["LITROS"], errors="coerce").fillna(0).map(lambda x: _fmt_num(x,1))
            if "VALOR" in exib.columns:
                exib["VALOR"] = pd.to_numeric(exib["VALOR"], errors="coerce").fillna(0).map(_fmt_brl)
            st.dataframe(exib, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum abastecimento encontrado para os filtros e a competência selecionada.")
if _ABA_ATIVA == 5:
    st.subheader("Gestão de Cadastros")
    if not is_admin:
        st.info("Seu perfil é somente consulta. A gestão de cadastros é exclusiva do Administrador.")

    a, b = st.columns(2)
    with a:
        st.markdown("#### 👤 Novo motorista")
        n = st.text_input("Nome", key="cad_n")
        t = st.selectbox(
            "Tipo",
            sorted(precos["TIPO"].unique()) + ["FOLGUISTA"],
            key="cad_t",
        )
        base = st.text_input("Filial/Base", key="cad_b")
        data_contratacao_novo = st.text_input(
            "📅 Data de contratação (DD/MM/AAAA)",
            key="cad_data_contratacao",
            placeholder="Ex.: 15/03/2026",
        )
        codigo_funcional_novo = st.text_input(
            "🆔 Código funcional",
            key="cad_codigo_funcional",
            placeholder="Ex.: 12345",
        )
        if st.button("➕ Cadastrar motorista", key="cad_mot_btn", disabled=(not is_admin)) and n and base:
            df = carregar_motoristas_customizados()
            novo = pd.DataFrame([{
                "MOTORISTAS": DataUtils.normalizar_texto(n),
                "TIPO": DataUtils.normalizar_texto(t),
                "BASE": DataUtils.normalizar_texto(base),
            }])
            salvar_motoristas_customizados(pd.concat([df, novo], ignore_index=True))
            if str(data_contratacao_novo).strip():
                salvar_data_contratacao_motorista(n, data_contratacao_novo)
            if str(codigo_funcional_novo).strip():
                salvar_codigo_funcional_motorista(n, codigo_funcional_novo)
            pass  # cadastro é lido a cada execução; não precisa recarregar a base
            st.rerun()

    with b:
        st.markdown("#### 🚛 Nova placa")
        p = st.text_input("Placa", key="cad_p")
        tp = st.selectbox(
            "Tipo do veículo",
            sorted(precos["TIPO"].unique()),
            key="cad_tp",
        )
        if st.button("➕ Cadastrar placa", key="cad_placa_btn", disabled=(not is_admin)) and p:
            df = carregar_frota_customizada()
            novo = pd.DataFrame([{
                "CAVALO": DataUtils.padronizar_placa(p),
                "TIPO": DataUtils.normalizar_texto(tp),
            }])
            salvar_frota_customizada(pd.concat([df, novo], ignore_index=True))
            carregar_base.clear()
            st.rerun()

    st.markdown("#### 🔄 Inativar / Reativar Cadastros")
    st.caption(
        "Motoristas inativados permanecem no histórico, mas o prêmio é desconsiderado. "
        "Placas inativadas permanecem no histórico e ficam marcadas como inativas."
    )

    inativos_atual = carregar_inativos()
    col_mot, col_placa = st.columns(2)

    with col_mot:
        st.markdown("##### 👤 Motorista")
        mot_cad_lista = sorted(
            cadastro["MOTORISTA_CADASTRO"].dropna().astype(str).unique().tolist()
        )
        mot_escolhido = (
            st.selectbox(
                "Selecionar motorista para inativar/reativar",
                mot_cad_lista,
                key="inativar_mot_sel",
            )
            if mot_cad_lista else None
        )
        mot_norm = DataUtils.normalizar_texto(mot_escolhido) if mot_escolhido else ""
        mot_esta_inativo = mot_norm in inativos_atual["MOTORISTA"]
        datas_contratacao_atual = carregar_datas_motoristas()
        data_contratacao_atual = datas_contratacao_atual.get(mot_norm, "")
        data_inativacao_atual = inativos_atual["MOTORISTA"].get(mot_norm, "")
        if mot_escolhido:
            st.write(f"Status atual: {'🔴 INATIVO' if mot_esta_inativo else '🟢 ATIVO'}")
            codigos_funcionais_atual = carregar_codigos_funcionais()
            codigo_funcional_atual = codigos_funcionais_atual.get(mot_norm, "")
            d1, d2, d3 = st.columns(3)
            with d1:
                data_contratacao_edit = st.text_input(
                    "📅 Data de contratação (DD/MM/AAAA)",
                    value=data_contratacao_atual,
                    key=f"data_contratacao_edit_{mot_norm}",
                    placeholder="Ex.: 15/03/2026",
                )
            with d2:
                data_inativacao_edit = st.text_input(
                    "📅 Data de inativação (DD/MM/AAAA)",
                    value=data_inativacao_atual,
                    key=f"data_inativacao_edit_{mot_norm}",
                    placeholder="Ex.: 20/08/2026",
                )
            with d3:
                codigo_funcional_edit = st.text_input(
                    "🆔 Código funcional",
                    value=codigo_funcional_atual,
                    key=f"codigo_funcional_edit_{mot_norm}",
                    placeholder="Ex.: 12345",
                )

            if st.button("💾 Salvar Dados do Motorista", key="btn_salvar_datas_mot", disabled=(not is_admin), use_container_width=True):
                salvar_data_contratacao_motorista(mot_escolhido, data_contratacao_edit)
                salvar_codigo_funcional_motorista(mot_escolhido, codigo_funcional_edit)
                if mot_esta_inativo and str(data_inativacao_edit).strip():
                    atualizar_data_inativacao_motorista(mot_escolhido, data_inativacao_edit)
                pass  # cadastro é lido a cada execução; não precisa recarregar a base
                st.success("Datas do motorista salvas com sucesso.")
                st.rerun()

            b1, b2 = st.columns(2)
            with b1:
                if st.button("❌ Inativar Motorista", key="btn_inativar_mot",
                             disabled=((not is_admin) or mot_esta_inativo), use_container_width=True):
                    alternar_inativo("MOTORISTA", mot_escolhido, True, data_inativacao_edit)
                    pass  # cadastro é lido a cada execução; não precisa recarregar a base
                    st.rerun()
            with b2:
                if st.button("✅ Reativar Motorista", key="btn_reativar_mot",
                             disabled=((not is_admin) or (not mot_esta_inativo)), use_container_width=True):
                    alternar_inativo("MOTORISTA", mot_escolhido, False)
                    pass  # cadastro é lido a cada execução; não precisa recarregar a base
                    st.rerun()

    with col_placa:
        st.markdown("##### 🚛 Placa")
        placas_cad_lista = sorted(
            frota["PLACA_PADRONIZADA"].dropna().astype(str).unique().tolist()
        )
        placa_escolhida = (
            st.selectbox(
                "Selecionar placa para inativar/reativar",
                placas_cad_lista,
                key="inativar_placa_sel",
            )
            if placas_cad_lista else None
        )
        placa_norm = DataUtils.padronizar_placa(placa_escolhida) if placa_escolhida else ""
        placa_esta_inativa = placa_norm in inativos_atual["PLACA"]
        if placa_escolhida:
            st.write(f"Status atual: {'🔴 INATIVA' if placa_esta_inativa else '🟢 ATIVA'}")
            b3, b4 = st.columns(2)
            with b3:
                if st.button("❌ Inativar Placa", key="btn_inativar_placa",
                             disabled=((not is_admin) or placa_esta_inativa), use_container_width=True):
                    alternar_inativo("PLACA", placa_escolhida, True)
                    carregar_base.clear()
                    st.rerun()
            with b4:
                if st.button("✅ Reativar Placa", key="btn_reativar_placa",
                             disabled=((not is_admin) or (not placa_esta_inativa)), use_container_width=True):
                    alternar_inativo("PLACA", placa_escolhida, False)
                    carregar_base.clear()
                    st.rerun()

    cadastro_exib = cadastro.copy()
    if "STATUS" in cadastro_exib.columns:
        cadastro_exib["STATUS"] = cadastro_exib["STATUS"].replace({
            "ATIVO": "🟢 ATIVO",
            "INATIVO": "🔴 INATIVO",
        })
    # ============================================================
    # EDIÇÃO COMPLETA DO CADASTRO DO MOTORISTA
    # ============================================================
    st.markdown("#### ✏️ Editar cadastro completo do motorista")
    st.caption("Altere nome, código funcional, categoria, filial, datas e status. A filial informada aqui é a fonte oficial do RH.")
    cadastro_edit_lista = sorted(
        cadastro["MOTORISTA_CADASTRO"].dropna().astype(str).unique().tolist()
    )
    if cadastro_edit_lista:
        motorista_editar = st.selectbox(
            "Selecionar motorista para editar",
            cadastro_edit_lista,
            key="cadastro_motorista_editar",
        )
        motorista_editar_norm = DataUtils.normalizar_texto(motorista_editar)
        # Chaves exclusivas por motorista fazem os campos do formulário
        # reconstruírem com os valores do cadastro selecionado.
        edit_key = re.sub(r"[^A-Z0-9_]+", "_", motorista_editar_norm) or "SEM_NOME"
        linha_edit = cadastro[
            cadastro["MOTORISTA_CADASTRO"].apply(DataUtils.normalizar_texto) == motorista_editar_norm
        ]
        linha_edit = linha_edit.iloc[0] if not linha_edit.empty else pd.Series(dtype=object)

        codigos_edit = carregar_codigos_funcionais()
        datas_edit = carregar_datas_motoristas()
        inativos_edit = carregar_inativos()

        nome_atual = str(linha_edit.get("MOTORISTA_CADASTRO", motorista_editar)).strip()
        tipo_atual = str(linha_edit.get("TIPO_CADASTRO", "TRUCK")).strip() or "TRUCK"
        base_atual = str(linha_edit.get("BASE_CADASTRO", "")).strip()
        codigo_atual = str(codigos_edit.get(motorista_editar_norm, linha_edit.get("CODIGO_FUNCIONAL", "")) or "").strip()
        data_contratacao_atual_edit = str(datas_edit.get(motorista_editar_norm, linha_edit.get("DATA_CONTRATACAO", "")) or "").strip()
        data_inativacao_atual_edit = str(inativos_edit.get("MOTORISTA", {}).get(motorista_editar_norm, linha_edit.get("DATA_INATIVACAO", "")) or "").strip()
        status_atual_edit = "INATIVO" if motorista_editar_norm in inativos_edit.get("MOTORISTA", {}) else "ATIVO"

        e1,e2,e3 = st.columns(3)
        with e1:
            nome_novo_edit = st.text_input("👤 Nome do motorista", value=nome_atual, key=f"cad_edit_nome_{edit_key}")
        with e2:
            tipos_edicao = sorted(set(precos["TIPO"].dropna().astype(str).tolist() + ["FOLGUISTA"]))
            tipo_novo_edit = st.selectbox("🏷️ Categoria padrão", tipos_edicao, index=(tipos_edicao.index(tipo_atual) if tipo_atual in tipos_edicao else 0), key=f"cad_edit_tipo_{edit_key}")
        with e3:
            base_opcoes_edicao = sorted(set(cadastro["BASE_CADASTRO"].dropna().astype(str).tolist()) | {base_atual})
            base_opcoes_edicao = [x for x in base_opcoes_edicao if str(x).strip()]
            if base_atual and base_atual not in base_opcoes_edicao:
                base_opcoes_edicao.insert(0, base_atual)
            base_nova_edit = st.selectbox("🏢 Filial / Base", base_opcoes_edicao, index=(base_opcoes_edicao.index(base_atual) if base_atual in base_opcoes_edicao else 0), key=f"cad_edit_base_{edit_key}") if base_opcoes_edicao else st.text_input("🏢 Filial / Base", value=base_atual, key=f"cad_edit_base_text_{edit_key}")

        e4,e5,e6 = st.columns(3)
        with e4:
            codigo_novo_edit = st.text_input("🆔 Código funcional", value=codigo_atual, key=f"cad_edit_codigo_{edit_key}")
        with e5:
            data_contratacao_nova_edit = st.text_input("📅 Data de contratação", value=data_contratacao_atual_edit, placeholder="DD/MM/AAAA", key=f"cad_edit_data_contratacao_{edit_key}")
        with e6:
            data_inativacao_nova_edit = st.text_input("📅 Data de inativação", value=data_inativacao_atual_edit, placeholder="DD/MM/AAAA", key=f"cad_edit_data_inativacao_{edit_key}")

        status_novo_edit = st.radio(
            "🔘 Status do motorista",
            ["ATIVO", "INATIVO"],
            index=1 if status_atual_edit == "INATIVO" else 0,
            horizontal=True,
            key=f"cad_edit_status_{edit_key}",
        )

        if st.button("💾 Salvar cadastro completo", key="btn_salvar_cadastro_completo", disabled=(not is_admin), use_container_width=True):
            nome_novo_norm = DataUtils.normalizar_texto(nome_novo_edit)
            if not nome_novo_norm:
                st.error("O nome do motorista é obrigatório.")
            elif not str(base_nova_edit).strip():
                st.error("A filial / base é obrigatória.")
            elif status_novo_edit == "INATIVO" and not str(data_inativacao_nova_edit).strip():
                st.error("Informe a data de inativação para um motorista inativo.")
            else:
                # Atualiza o cadastro persistente. Se o nome mudou, substitui a linha antiga.
                df_mot = carregar_motoristas_customizados().copy()
                if df_mot.empty:
                    df_mot = pd.DataFrame(columns=["MOTORISTAS", "TIPO", "BASE"])
                for c in ["MOTORISTAS", "TIPO", "BASE"]:
                    if c not in df_mot.columns:
                        df_mot[c] = ""
                df_mot["MOTORISTAS"] = df_mot["MOTORISTAS"].apply(DataUtils.normalizar_texto)
                mask_old = df_mot["MOTORISTAS"] == motorista_editar_norm
                novo_reg = pd.DataFrame([{"MOTORISTAS": nome_novo_norm, "TIPO": DataUtils.normalizar_texto(tipo_novo_edit), "BASE": DataUtils.normalizar_texto(base_nova_edit)}])
                df_mot = df_mot.loc[~mask_old].copy()
                # Evita duplicar o novo nome. O registro editado passa a ser a referência mais recente.
                df_mot = df_mot[df_mot["MOTORISTAS"] != nome_novo_norm].copy()
                df_mot = pd.concat([df_mot, novo_reg], ignore_index=True)
                salvar_motoristas_customizados(df_mot)

                # Migra/atualiza dados vinculados ao nome quando houver alteração.
                novo_cad_key = nome_novo_norm
                if nome_novo_key := novo_cad_key:
                    # Código funcional
                    cod_df = pd.DataFrame({"MOTORISTA": list(codigos_edit.keys()), "CODIGO_FUNCIONAL": list(codigos_edit.values())})
                    if not cod_df.empty:
                        cod_df["MOTORISTA"] = cod_df["MOTORISTA"].apply(DataUtils.normalizar_texto)
                        cod_df = cod_df[cod_df["MOTORISTA"] != motorista_editar_norm]
                    cod_df = pd.concat([cod_df, pd.DataFrame([{"MOTORISTA": nome_novo_norm, "CODIGO_FUNCIONAL": str(codigo_novo_edit or '').strip()}])], ignore_index=True)
                    _salvar_csv_com_backup(cod_df, ARQUIVO_CODIGOS_FUNCIONAIS)

                    # Data de contratação
                    dt_df = pd.DataFrame({"MOTORISTA": list(datas_edit.keys()), "DATA_CONTRATACAO": list(datas_edit.values())})
                    if not dt_df.empty:
                        dt_df["MOTORISTA"] = dt_df["MOTORISTA"].apply(DataUtils.normalizar_texto)
                        dt_df = dt_df[dt_df["MOTORISTA"] != motorista_editar_norm]
                    dt_df = pd.concat([dt_df, pd.DataFrame([{"MOTORISTA": nome_novo_norm, "DATA_CONTRATACAO": str(data_contratacao_nova_edit or '').strip()}])], ignore_index=True)
                    _salvar_csv_com_backup(dt_df, ARQUIVO_DATAS_MOTORISTAS)

                    # Status / data de inativação
                    inat_df = pd.DataFrame(columns=["TIPO", "VALOR", "DATA_INATIVACAO"])
                    if os.path.exists(ARQUIVO_INATIVOS):
                        try:
                            inat_df = pd.read_csv(ARQUIVO_INATIVOS, dtype=str, encoding="utf-8-sig")
                        except Exception:
                            pass
                    for c in ["TIPO", "VALOR", "DATA_INATIVACAO"]:
                        if c not in inat_df.columns:
                            inat_df[c] = ""
                    inat_df["VALOR"] = inat_df["VALOR"].apply(DataUtils.normalizar_texto)
                    inat_df = inat_df[~((inat_df["TIPO"] == "MOTORISTA") & (inat_df["VALOR"].isin([motorista_editar_norm, nome_novo_norm])))]
                    if status_novo_edit == "INATIVO":
                        inat_df = pd.concat([inat_df, pd.DataFrame([{"TIPO": "MOTORISTA", "VALOR": nome_novo_norm, "DATA_INATIVACAO": str(data_inativacao_nova_edit or '').strip()}])], ignore_index=True)
                    _salvar_csv_com_backup(inat_df, ARQUIVO_INATIVOS)

                pass  # cadastro é lido a cada execução; não precisa recarregar a base
                st.success("Cadastro completo atualizado com sucesso. Nome, categoria, filial, código, datas e status foram gravados.")
                st.rerun()

    # ============================================================
    # VISUALIZAÇÃO DOS MOTORISTAS CADASTRADOS
    # ============================================================
    st.markdown("#### 👥 Motoristas cadastrados")
    st.caption("Lista oficial de motoristas mantida na Gestão de Cadastros. Esta tabela é apenas para conferência e não é usada como fonte externa.")
    cadastro_exib = cadastro.copy()
    if not cadastro_exib.empty:
        if "STATUS" in cadastro_exib.columns:
            cadastro_exib["STATUS"] = cadastro_exib["STATUS"].replace({
                "ATIVO": "🟢 ATIVO",
                "INATIVO": "🔴 INATIVO",
            })
        colunas_cad = [c for c in [
            "MOTORISTA_CADASTRO", "CODIGO_FUNCIONAL", "TIPO_CADASTRO",
            "BASE_CADASTRO", "EH_FOLGUISTA", "DATA_CONTRATACAO",
            "STATUS", "DATA_INATIVACAO"
        ] if c in cadastro_exib.columns]
        st.dataframe(cadastro_exib[colunas_cad], use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum motorista cadastrado.")

    # A Gestão de Cadastros usa os dados internamente, mas as tabelas de cadastro
    # não ocupam mais espaço visual nesta tela.
    if is_admin:
        cad_total = len(cadastro_all) if isinstance(cadastro_all, pd.DataFrame) else 0
        cad_ativos = int((cadastro_all["STATUS"].fillna("ATIVO").astype(str).str.upper().eq("ATIVO")).sum()) if isinstance(cadastro_all, pd.DataFrame) and "STATUS" in cadastro_all.columns else cad_total
        st.caption(f"Cadastro oficial: {cad_total} registros • {cad_ativos} ativos.")

if _ABA_ATIVA == 3:
    _render_validacao_abastecimentos(dt_ini, dt_fim)
    st.markdown('---')
    st.subheader("Média separada por placa")
    st.dataframe(df_multi,use_container_width=True,hide_index=True)
if _ABA_ATIVA == 4:
    if is_admin:
        st.subheader("Categoria considerada para pagamento")
        st.caption("Defina a categoria de pagamento por motorista + placa. Os registros abaixo podem ser editados ou excluídos individualmente.")

        # Restrição por filial: usuários de consulta só enxergam motoristas da filial autorizada.
        if is_admin:
            mot_opts=sorted(cadastro["MOTORISTA_CADASTRO"].dropna().astype(str).unique().tolist())
            eventos_cat = eventos.copy()
        else:
            mot_opts=sorted(cadastro["MOTORISTA_CADASTRO"].dropna().astype(str).unique().tolist())
            permitidos_norm={DataUtils.normalizar_texto(x) for x in mot_opts}
            eventos_cat=eventos[eventos["CONDUTOR_NORMALIZADO"].isin(permitidos_norm)].copy()
        sm=st.selectbox("Motorista",mot_opts,key="cat_mot_new") if mot_opts else ""
        sm_norm=DataUtils.normalizar_texto(sm) if sm else ""
        plate_opts=sorted(eventos_cat.loc[eventos_cat["CONDUTOR_NORMALIZADO"]==sm_norm,"PLACA_PADRONIZADA"].dropna().unique().tolist()) if sm_norm else []
        sp=st.selectbox("Placa",plate_opts,key="cat_plate_new") if plate_opts else ""
        sc=st.selectbox("Categoria",sorted(precos["TIPO"].unique()),key="cat_cat_new")
        cv1,cv2=st.columns(2)
        with cv1: cat_dt_ini=st.date_input("📅 Início da vigência",value=dt_ini,key="cat_vig_ini")
        with cv2: cat_dt_fim=st.date_input("📅 Fim da vigência",value=dt_fim,key="cat_vig_fim")
        st.caption("Por padrão, o mapeamento vale somente para a competência selecionada. Para mantê-lo em competências seguintes, defina uma data final posterior.")
        if st.button("💾 Salvar categoria",key="savecat", disabled=(not is_admin)) and sm and sp:
            if cat_dt_fim < cat_dt_ini: st.error("A data final não pode ser anterior à data inicial.")
            else:
                chave_nova=normalizar_chave_categoria_customizada(sm,sp); dfv=st.session_state.categorias_vigencia.copy(); dfv=dfv[dfv["MOTORISTA_CHAVE"].astype(str).str.upper()!=chave_nova].copy()
                dfv=pd.concat([dfv,pd.DataFrame([{"MOTORISTA_CHAVE":chave_nova,"CATEGORIA_ESCOLHIDA":DataUtils.normalizar_texto(sc),"DATA_INICIO":cat_dt_ini.strftime("%d/%m/%Y"),"DATA_FIM":cat_dt_fim.strftime("%d/%m/%Y")}])],ignore_index=True)
                st.session_state.categorias_vigencia=dfv; st.session_state.mapa_cat_custom=categorias_ativas_na_competencia(dfv,dt_ini,dt_fim); salvar_categorias_vigencia(dfv); st.success("Categoria salva com vigência definida."); st.rerun()

        mapa_atual = st.session_state.mapa_cat_custom or {}
        df_cat_custom = pd.DataFrame([
            {
                "MOTORISTA": (str(k).split("|||",1)[0] if "|||" in str(k) else str(k)),
                "PLACA": (str(k).split("|||",1)[1] if "|||" in str(k) else ""),
                "CATEGORIA": DataUtils.normalizar_texto(r.get("CATEGORIA_ESCOLHIDA","")),
                "DATA_INICIO": str(r.get("DATA_INICIO","")),
                "DATA_FIM": str(r.get("DATA_FIM","")),
                "_CHAVE": str(k),
            }
            for _,r in st.session_state.categorias_vigencia.iterrows()
            for k in [str(r.get("MOTORISTA_CHAVE","")).strip().upper()]
            if k in mapa_atual
        ])
        if not df_cat_custom.empty:
            st.markdown("### 🛠️ Gerenciar categorias da competência")
            opcoes_cat=[f"[{i}] {row['MOTORISTA']} — {row['PLACA']} — {row['CATEGORIA']} — {row['DATA_INICIO']} a {row['DATA_FIM']}" for i,row in df_cat_custom.reset_index(drop=True).iterrows()]
            selecionado_cat=st.selectbox("Selecionar registro",opcoes_cat,key="cat_registro_sel"); idx_cat=int(selecionado_cat.split("]",1)[0].replace("[","")); reg_cat=df_cat_custom.iloc[idx_cat]
            ec1,ec2,ec3=st.columns([2.0,1.25,1.45])
            with ec1: mot_edit=st.selectbox("Motorista",mot_opts,index=(mot_opts.index(reg_cat["MOTORISTA"]) if reg_cat["MOTORISTA"] in mot_opts else 0),key="cat_mot_edit") if mot_opts else ""
            with ec2:
                placas_edit=sorted(eventos.loc[eventos["CONDUTOR_NORMALIZADO"]==DataUtils.normalizar_texto(mot_edit),"PLACA_PADRONIZADA"].dropna().unique().tolist()) if mot_edit else []
                if reg_cat["PLACA"] and reg_cat["PLACA"] not in placas_edit: placas_edit=[reg_cat["PLACA"]]+placas_edit
                placa_edit=st.selectbox("Placa",placas_edit,index=(placas_edit.index(reg_cat["PLACA"]) if reg_cat["PLACA"] in placas_edit else 0),key="cat_placa_edit") if placas_edit else ""
            with ec3:
                categorias_edit=sorted(precos["TIPO"].unique().tolist()); categoria_edit=st.selectbox("Categoria",categorias_edit,index=(categorias_edit.index(reg_cat["CATEGORIA"]) if reg_cat["CATEGORIA"] in categorias_edit else 0),key="cat_categoria_edit")
            ev1,ev2=st.columns(2)
            with ev1: edit_dt_ini=st.date_input("📅 Início da vigência",value=parse_data_filtro(reg_cat["DATA_INICIO"]) or dt_ini,key="cat_edit_vig_ini")
            with ev2: edit_dt_fim=st.date_input("📅 Fim da vigência",value=parse_data_filtro(reg_cat["DATA_FIM"]) or dt_fim,key="cat_edit_vig_fim")
            ac1,ac2=st.columns(2)
            with ac1:
                if st.button("✏️ Editar / Salvar alteração",key="cat_edit_btn",disabled=(not is_admin),use_container_width=True):
                    if edit_dt_fim<edit_dt_ini: st.error("A data final não pode ser anterior à inicial.")
                    else:
                        chave_antiga=reg_cat["_CHAVE"]; chave_nova=normalizar_chave_categoria_customizada(mot_edit,placa_edit); dfv=st.session_state.categorias_vigencia.copy(); dfv=dfv[~dfv["MOTORISTA_CHAVE"].astype(str).str.upper().isin({str(chave_antiga).upper(),str(chave_nova).upper()})].copy(); dfv=pd.concat([dfv,pd.DataFrame([{"MOTORISTA_CHAVE":chave_nova,"CATEGORIA_ESCOLHIDA":DataUtils.normalizar_texto(categoria_edit),"DATA_INICIO":edit_dt_ini.strftime("%d/%m/%Y"),"DATA_FIM":edit_dt_fim.strftime("%d/%m/%Y")}])],ignore_index=True); st.session_state.categorias_vigencia=dfv; st.session_state.mapa_cat_custom=categorias_ativas_na_competencia(dfv,dt_ini,dt_fim); salvar_categorias_vigencia(dfv); st.success("Mapeamento atualizado com sucesso."); st.rerun()
            with ac2:
                if st.button("🗑️ Excluir registro",key="cat_delete_btn",disabled=(not is_admin),use_container_width=True):
                    chave_excluir=str(reg_cat["_CHAVE"]).upper(); dfv=st.session_state.categorias_vigencia[st.session_state.categorias_vigencia["MOTORISTA_CHAVE"].astype(str).str.upper()!=chave_excluir].copy(); st.session_state.categorias_vigencia=dfv; st.session_state.mapa_cat_custom=categorias_ativas_na_competencia(dfv,dt_ini,dt_fim); salvar_categorias_vigencia(dfv); st.success("Mapeamento excluído com sucesso."); st.rerun()
            st.dataframe(df_cat_custom.drop(columns=["_CHAVE"]),use_container_width=True,hide_index=True)
        else: st.info("Nenhum mapeamento manual de categoria com vigência ativa nesta competência.")
    else:
        st.subheader("Categoria por Placa — somente consulta")
        st.info("Seu perfil tem acesso somente para consulta. Edição e exclusão de categorias são exclusivas do Administrador.")
        mapa_atual=st.session_state.mapa_cat_custom or {}
        if mapa_atual:
            permitidos_norm={DataUtils.normalizar_texto(x) for x in cadastro["MOTORISTA_CADASTRO"].dropna().astype(str)}
            df_cat_view=pd.DataFrame([{"MOTORISTA":(k.split("|||",1)[0] if "|||" in k else k),"PLACA":(k.split("|||",1)[1] if "|||" in k else ""),"CATEGORIA":DataUtils.normalizar_texto(r.get("CATEGORIA_ESCOLHIDA","")),"DATA_INICIO":str(r.get("DATA_INICIO","")),"DATA_FIM":str(r.get("DATA_FIM",""))} for _,r in st.session_state.categorias_vigencia.iterrows() for k in [str(r.get("MOTORISTA_CHAVE","")).strip().upper()] if k in mapa_atual and DataUtils.normalizar_texto((k.split("|||",1)[0] if "|||" in k else k)) in permitidos_norm])
            if df_cat_view.empty: st.info("Nenhum mapeamento manual disponível para a filial autorizada nesta competência.")
            else: st.dataframe(df_cat_view,use_container_width=True,hide_index=True)
        else: st.info("Nenhum mapeamento manual disponível para a filial autorizada nesta competência.")
if _ABA_ATIVA == 11:
    st.subheader("Relatório RH")
    _filtros_rh = {"motorista": mot, "placa": placa, "categoria": cat, "filial": filial}
    rh_view = gerar_tabela_rh(res_f, filtros=_filtros_rh)
    _ativos = [f"{n}: {v}" for n, v in (("Filial", filial), ("Motorista", mot), ("Categoria", cat)) if v and v not in ("TODAS", "TODOS")]
    if str(placa or "").strip():
        _ativos.append(f"Placa: {placa}")
    st.caption("Relação dos motoristas ATIVOS no cadastro oficial, respeitando os filtros da lateral. Férias, atestados ou ausência de abastecimento não retiram o motorista do RH; nesses casos o valor fica R$ 0,00.")
    st.caption("Filtros aplicados: " + (" · ".join(_ativos) if _ativos else "nenhum (todos os motoristas ativos)"))
    _sub_rel, _sub_exp = st.tabs(["📋 Relatório", "📤 Exportar (PDF / CSV)"])
    with _sub_rel:
        st.caption(f"Motoristas listados: {len(rh_view)}")
        st.dataframe(estilizar_rh_zerados(rh_view),use_container_width=True,hide_index=True)
    with _sub_exp:
        st.caption("Exporta exatamente o que está no relatório, com os filtros atuais da lateral.")
        _inc_mot = st.checkbox("Incluir a coluna “Motivo sem prêmio”", value=True, key="rh_exp_motivo")
        _exp_df = _rh_para_exportacao(rh_view, _inc_mot)
        _tot_rh = sum(_valor_rh_float(v) for v in rh_view["VALOR PAGO"]) if "VALOR PAGO" in rh_view.columns else 0.0
        _tot_txt = f"R$ {_tot_rh:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        _nome_base = f"relatorio_rh_{dt_ini.strftime('%d%m%Y')}_{dt_fim.strftime('%d%m%Y')}"
        st.metric("Total a pagar no relatório", _tot_txt)
        _ce, _cp = st.columns(2)
        _ce.download_button("⬇️ Baixar CSV (Excel)", data=_exp_df.to_csv(index=False, sep=";").encode("utf-8-sig"),
                            file_name=_nome_base + ".csv", mime="text/csv", use_container_width=True, disabled=rh_view.empty, key="rh_csv_dl")
        if _cp.button("📄 Gerar PDF", use_container_width=True, disabled=rh_view.empty, key="rh_pdf_gerar"):
            _sub = (f"Competência {dt_ini.strftime('%d/%m/%Y')} a {dt_fim.strftime('%d/%m/%Y')} · "
                    + ("Filtros: " + " · ".join(_ativos) if _ativos else "Todos os motoristas ativos")
                    + f" · Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}")
            st.session_state["rh_pdf"] = (_nome_base + ".pdf", gerar_pdf_rh(_exp_df, "Relatório RH — Prêmio de Motoristas", _sub,
                                                                              f"{len(rh_view)} motorista(s) · Total: {_tot_txt}"))
        if st.session_state.get("rh_pdf"):
            st.download_button("⬇️ Baixar o PDF gerado", data=st.session_state["rh_pdf"][1], file_name=st.session_state["rh_pdf"][0],
                               mime="application/pdf", use_container_width=True, key="rh_pdf_dl")
            st.caption("Se mudar filtros ou a competência, clique em “Gerar PDF” novamente.")
if _ABA_ATIVA == 2:
    st.subheader("Detalhamento dos Abastecimentos")
    st.caption("O motorista considerado no cálculo é conciliado pelo ciclo entre abastecimentos: KM anterior → viagens realizadas → KM do abastecimento atual. Se o ciclo envolver mais de um motorista, fica pendente para validação.")
    cols_auditoria = [
        "DATA_FILTRO", "MOTORISTA_ABASTECIMENTO_ORIGINAL", "MOTORISTA_VIAGEM",
        "MOTORISTA_CONSIDERADO", "STATUS_VALIDACAO_VIAGEM", "KM_ABASTECIMENTO_ANTERIOR",
        "VIAGENS_CICLO_QTD", "VIAGENS_CICLO_MOTORISTAS", "PLACA_PADRONIZADA",
        "TIPO", "KM_ATUAL_NUM", "QTDE_NUM", "VALOR_NUM",
        "VIAGEM_ORIGEM", "VIAGEM_DESTINO", "VIAGEM_ARQUIVO",
    ]
    cols_auditoria = [c for c in cols_auditoria if c in det_view.columns]
    if cols_auditoria:
        st.dataframe(det_view[cols_auditoria],use_container_width=True,hide_index=True)
    else:
        st.dataframe(det_view,use_container_width=True,hide_index=True)
if _ABA_ATIVA == 6:
    st.subheader("Recibo de Premiação")
    rec_fil=st.selectbox("Filial",filiais_lista,key="rf")
    rec_mots=["TODOS OS MOTORISTAS (FILIAL AUTORIZADA)"]+sorted(res_f["MOTORISTA"].dropna().unique().tolist()) if not is_admin else ["TODOS OS MOTORISTAS (TODAS AS FILIAIS)"]+sorted(res_f["MOTORISTA"].dropna().unique().tolist()) if not res_f.empty else ["TODOS OS MOTORISTAS (TODAS AS FILIAIS)"]
    rec_mot=st.selectbox("Motorista",rec_mots,key="rm")
    rec_fac=st.text_input("Fator Carga",value="50%")
    if st.button("📄 Gerar recibo",key="rr"):
        st.session_state["recibos_html_gerados"] = gerar_recibos_lote(
            rec_fil,
            rec_mot,
            dt_ini.strftime('%d/%m/%Y'),
            dt_fim.strftime('%d/%m/%Y'),
            rec_fac,
            res_f,
        )
    if st.session_state.get("recibos_html_gerados"):
        recibos_render = str(st.session_state["recibos_html_gerados"])
        st.components.v1.html(recibos_render, height=980, scrolling=True)
if _ABA_ATIVA == 7:
    if is_admin:
        st.subheader("Lançamento de Ausências")
        st.info("Competência: dia 26 até dia 25. O período é contado de forma inclusiva.")
        a_mots=sorted(cadastro["MOTORISTA_CADASTRO"].dropna().unique().tolist())
        if a_mots:
            am=st.selectbox("Motorista",a_mots,key="am"); at=st.radio("Tipo",["Atestado Médico","Férias","Outro Afastamento"],horizontal=True,key="at")
            ai=st.date_input("Data de Início",dt_ini,key="ai"); af=st.date_input("Data Fim",dt_fim,key="af"); ad=calcular_dias_ausencia(ai.strftime('%d/%m/%Y'),af.strftime('%d/%m/%Y')); st.metric("Dias Ausente (calculado)",ad); ao=st.text_input("Observação",key="ao")
            if st.button("➕ Lançar Ausência",key="aadd", disabled=(not is_admin)):
                if ad<=0: st.error("Data final inválida")
                else:
                    novo=pd.DataFrame([{"MOTORISTA":am,"TIPO_AUSENCIA":at,"DATA_INICIO":ai.strftime('%d/%m/%Y'),"DATA_FIM":af.strftime('%d/%m/%Y'),"DIAS":ad,"OBSERVACAO":ao}]); st.session_state.ausencias=pd.concat([st.session_state.ausencias,novo],ignore_index=True); salvar_ausencias(st.session_state.ausencias); st.rerun()
        aus_comp = _motoristas_filial(filtrar_ausencias_competencia(st.session_state.ausencias, dt_ini, dt_fim))
        if not aus_comp.empty and "DIAS_COMPETENCIA" in aus_comp.columns:
            aus_exib = aus_comp.drop(columns=["_INDICE_ORIGINAL"], errors="ignore").copy()
            aus_exib["DIAS"] = aus_exib["DIAS_COMPETENCIA"]
            aus_exib = aus_exib.drop(columns=["DIAS_COMPETENCIA"], errors="ignore")
            st.dataframe(aus_exib,use_container_width=True,hide_index=True)
        else:
            st.info("Nenhuma ausência incide nesta competência.")
        if not aus_comp.empty:
            opts=[ausencia_label(int(r.get("_INDICE_ORIGINAL",i)),r) for i,r in aus_comp.reset_index(drop=True).iterrows()]; sel=st.selectbox("🗑️ Registro para excluir",opts,key="ax");
            if st.button("🗑️ Excluir registro selecionado",key="axx", disabled=(not is_admin)):
                idx=int(sel.split(']')[0].replace('[','')); st.session_state.ausencias=st.session_state.ausencias.drop(index=idx).reset_index(drop=True); salvar_ausencias(st.session_state.ausencias); st.rerun()
    else:
        st.subheader("Ausências — somente consulta")
        st.info("Seu perfil tem acesso somente para consulta. Lançamento e exclusão de ausências são exclusivos do Administrador.")
        aus_comp = _motoristas_filial(filtrar_ausencias_competencia(st.session_state.ausencias, dt_ini, dt_fim))
        if not aus_comp.empty and "DIAS_COMPETENCIA" in aus_comp.columns:
            aus_exib = aus_comp.drop(columns=["_INDICE_ORIGINAL"], errors="ignore").copy()
            aus_exib["DIAS"] = aus_exib["DIAS_COMPETENCIA"]
            aus_exib = aus_exib.drop(columns=["DIAS_COMPETENCIA"], errors="ignore")
            st.dataframe(aus_exib,use_container_width=True,hide_index=True)
        else:
            st.info("Nenhuma ausência incide nesta competência.")
if _ABA_ATIVA == 10:
    # Apenas lançamentos da competência selecionada afetam e aparecem como eventos ativos.
    df_descl_comp = filtrar_desclassificacoes_competencia(
        st.session_state.desclassificacoes, dt_ini, dt_fim
    )
    df_descl_comp = _motoristas_filial(df_descl_comp)

    if is_admin:
        st.subheader("Gestão de Desclassificações (Pilar 1)")
        st.info("Cada lançamento pertence somente à competência da DATA DO EVENTO. Ao mudar de competência, os eventos do mês anterior deixam de afetar o prêmio.")
        d_mots=sorted(cadastro["MOTORISTA_CADASTRO"].dropna().unique().tolist())
        if d_mots:
            dm=st.selectbox("Motorista",d_mots,key="dm")
            dc=st.selectbox("Critério / Infração",CRITERIOS_PILAR_1,key="dc")
            dp=st.number_input("Pontos / Eventos",min_value=1,value=1,key="dp")
            dd=st.date_input("Data do evento",value=dt_fim,key="dd")
            do=st.text_input("Observação",key="do")
            if st.button("➕ Lançar",key="dadd", disabled=(not is_admin)):
                num=int(str(dc).split('-')[0].strip()) if '-' in str(dc) else 1
                ti="DESCLASSIFICADO" if num>=6 else "PONTOS"
                novo=pd.DataFrame([{
                    "MOTORISTA":dm,
                    "CRITERIO":dc,
                    "PONTOS":dp,
                    "TIPO_IMPACTO":ti,
                    "DATA_EVENTO":dd.strftime('%d/%m/%Y'),
                    "OBSERVACAO":do,
                }])
                st.session_state.desclassificacoes=pd.concat([st.session_state.desclassificacoes,novo],ignore_index=True)
                salvar_desclassificacoes(st.session_state.desclassificacoes)
                st.rerun()

        if not df_descl_comp.empty:
            exib=df_descl_comp.copy()
            st.dataframe(exib,use_container_width=True,hide_index=True)
            base_idx=exib.copy()
            base_idx["_ORIG_INDEX"]=base_idx.index
            opts=[]
            for _,r in base_idx.iterrows():
                opts.append(f"[{int(r['_ORIG_INDEX'])}] {r.get('MOTORISTA','')} — {str(r.get('CRITERIO','')).split('[',1)[0].strip()} — {r.get('DATA_EVENTO','')}")
            sel=st.selectbox("🗑️ Registro para excluir",opts,key="dx")
            if st.button("🗑️ Excluir registro selecionado",key="dxx", disabled=(not is_admin)):
                idx=int(sel.split(']')[0].replace('[',''))
                st.session_state.desclassificacoes=st.session_state.desclassificacoes.drop(index=idx).reset_index(drop=True)
                salvar_desclassificacoes(st.session_state.desclassificacoes)
                st.rerun()
        else:
            st.info("Nenhuma desclassificação lançada na competência selecionada.")

        # ------------------------------------------------------------
        # MIGRAÇÃO DOS LANÇAMENTOS ANTIGOS
        # ------------------------------------------------------------
        # Lançamentos antigos não possuem DATA_EVENTO. Para evitar que
        # o usuário precise apagar e relançar cada item, o administrador
        # pode atribuir uma única data de enquadramento a um ou vários
        # registros. A data escolhida só define a competência 26->25;
        # não altera motorista, critério ou pontos do lançamento.
        sem_data_full = (
            st.session_state.desclassificacoes[
                st.session_state.desclassificacoes.get(
                    "DATA_EVENTO",
                    pd.Series(index=st.session_state.desclassificacoes.index, dtype=str),
                )
                .fillna("")
                .astype(str)
                .str.strip()
                .eq("")
            ]
            if not st.session_state.desclassificacoes.empty
            else pd.DataFrame()
        )
        sem_data = _motoristas_filial(sem_data_full)
        if not sem_data.empty:
            st.warning(
                "Existem lançamentos antigos sem DATA_EVENTO. Eles não afetam nenhuma competência até serem regularizados abaixo."
            )

            # Competências disponíveis para enquadramento.
            competencia_base = pd.Timestamp(dt_ini).normalize()
            competencias = []
            for k in range(-2, 13):
                inicio_c = competencia_base + pd.DateOffset(months=k)
                fim_c = inicio_c + pd.DateOffset(months=1) - pd.Timedelta(days=1)
                label_c = f"{inicio_c.strftime('%d/%m/%Y')} → {fim_c.strftime('%d/%m/%Y')}"
                competencias.append((label_c, inicio_c.date(), fim_c.date()))

            st.markdown("#### 🛠️ Regularizar lançamentos antigos")
            st.caption(
                "Selecione os registros antigos e informe a competência em que eles realmente ocorreram. "
                "A aplicação preencherá a DATA_EVENTO sem alterar os demais dados."
            )

            legado_df = sem_data.copy()
            legado_df["_IDX_ORIGINAL"] = legado_df.index
            opcoes_legado = []
            for _, r in legado_df.iterrows():
                idx_leg = int(r["_IDX_ORIGINAL"])
                opcoes_legado.append(
                    f"[{idx_leg}] {r.get('MOTORISTA','')} — "
                    f"{str(r.get('CRITERIO','')).split('[',1)[0].strip()} — "
                    f"{r.get('PONTOS',1)} ponto(s)"
                )

            selecionados_legado = st.multiselect(
                "📋 Registros antigos para regularizar",
                opcoes_legado,
                default=opcoes_legado,
                key="legado_sel_descl",
            )

            labels_comp = [x[0] for x in competencias]
            comp_label = st.selectbox(
                "📅 Competência de destino",
                labels_comp,
                index=min(2, len(labels_comp)-1),
                key="legado_comp_descl",
            )
            comp_ini, comp_fim = next((a,b) for label,a,b in competencias if label == comp_label)
            data_enq = st.date_input(
                "📌 Data de enquadramento",
                value=comp_ini,
                min_value=comp_ini,
                max_value=comp_fim,
                key="legado_data_descl",
                help="Pode ser qualquer data dentro da competência escolhida. Ela serve para enquadrar o lançamento no período 26→25."
            )

            c_mig1, c_mig2 = st.columns([1, 1])
            with c_mig1:
                st.metric("Registros antigos", len(opcoes_legado))
            with c_mig2:
                st.metric("Selecionados", len(selecionados_legado))

            if st.button(
                "✅ Aplicar competência aos registros selecionados",
                key="migrar_legado_descl",
                use_container_width=True,
                disabled=(not is_admin or not selecionados_legado),
            ):
                indices_escolhidos = []
                for texto in selecionados_legado:
                    try:
                        indices_escolhidos.append(int(texto.split("]",1)[0].replace("[","")))
                    except Exception:
                        pass

                df_atual = st.session_state.desclassificacoes.copy()
                data_str = data_enq.strftime('%d/%m/%Y')
                for idx_leg in indices_escolhidos:
                    if idx_leg in df_atual.index:
                        df_atual.at[idx_leg, "DATA_EVENTO"] = data_str

                st.session_state.desclassificacoes = df_atual
                salvar_desclassificacoes(df_atual)
                st.success(
                    f"{len(indices_escolhidos)} lançamento(s) regularizado(s) na competência {comp_label}."
                )
                st.rerun()

    else:
        st.subheader("Desclassificações — somente consulta")
        st.info("Os eventos exibidos e considerados pertencem somente à competência selecionada. Eventos de meses anteriores não permanecem ativos.")
        st.dataframe(df_descl_comp, use_container_width=True, hide_index=True)
if is_admin:
    if _ABA_ATIVA == 12:
        st.subheader("🔐 Gestão de Usuários")
        st.caption("Cadastre usuários de consulta vinculados a uma única filial. Eles não poderão acessar dados de outras filiais nem alterar lançamentos.")
        usuarios_df = carregar_usuarios_acesso()
        filiais_cadastro = sorted([str(x) for x in cadastro_all["BASE_CADASTRO"].dropna().unique() if str(x).strip()]) if "cadastro_all" in globals() else sorted([str(x) for x in cadastro["BASE_CADASTRO"].dropna().unique() if str(x).strip()])
        if not filiais_cadastro:
            filiais_cadastro = ["TODAS"]
        u1,u2 = st.columns(2)
        with u1:
            novo_usuario = st.text_input("👤 Usuário", key="usr_new_user")
            novo_nome = st.text_input("Nome", key="usr_new_name")
            novo_senha = st.text_input("🔒 Senha", type="password", key="usr_new_pass")
        with u2:
            novo_perfil = st.selectbox("Perfil", ["Consulta", "Administrador"], key="usr_new_profile")
            filial_opts = ["TODAS"] + filiais_cadastro
            nova_filial = st.selectbox("Filial autorizada", filial_opts, key="usr_new_filial")
            ativo_novo = st.checkbox("Usuário ativo", value=True, key="usr_new_active")
        if st.button("➕ Cadastrar usuário", key="usr_add_btn", type="primary", use_container_width=True):
            u = DataUtils.normalizar_texto(novo_usuario).lower()
            if not u or not novo_nome.strip() or not novo_senha:
                st.error("Informe usuário, nome e senha.")
            elif (usuarios_df["USUARIO"] == u).any():
                st.error("Esse usuário já existe.")
            elif novo_perfil == "Consulta" and nova_filial == "TODAS":
                st.error("Usuário de Consulta deve ter uma filial específica.")
            else:
                filial_gravada = "TODAS" if novo_perfil == "Administrador" else DataUtils.normalizar_texto(nova_filial)
                novo = pd.DataFrame([{"USUARIO":u,"NOME":novo_nome.strip(),"SENHA_HASH":_hash_senha(novo_senha),"PERFIL":"admin" if novo_perfil=="Administrador" else "consulta","FILIAL":filial_gravada,"ATIVO":"SIM" if ativo_novo else "NAO"}])
                salvar_usuarios_acesso(pd.concat([usuarios_df, novo], ignore_index=True))
                st.success(f"Usuário {u} cadastrado com sucesso.")
                st.rerun()
        st.markdown("#### Usuários cadastrados")
        st.dataframe(usuarios_df[["USUARIO","NOME","PERFIL","FILIAL","ATIVO"]], use_container_width=True, hide_index=True)
        if not usuarios_df.empty:
            opcoes_usr = [f"[{i}] {r['USUARIO']} — {r['NOME']} — {r['PERFIL']} — {r['FILIAL']}" for i,r in usuarios_df.reset_index(drop=True).iterrows()]
            sel_usr = st.selectbox("Selecionar usuário para manutenção", opcoes_usr, key="usr_sel")
            idx_usr = int(sel_usr.split("]")[0].replace("[",""))
            eu = usuarios_df.reset_index(drop=True).iloc[idx_usr]
            e1,e2,e3 = st.columns(3)
            with e1: novo_status = st.selectbox("Status", ["SIM","NAO"], index=0 if str(eu["ATIVO"])=="SIM" else 1, key="usr_edit_status")
            with e2: nova_senha_edit = st.text_input("Nova senha (opcional)", type="password", key="usr_edit_pass")
            with e3: nova_filial_edit = st.selectbox("Filial", ["TODAS"] + filiais_cadastro, index=((["TODAS"]+filiais_cadastro).index(eu["FILIAL"]) if eu["FILIAL"] in ["TODAS"]+filiais_cadastro else 0), key="usr_edit_filial")
            if st.button("💾 Atualizar usuário", key="usr_edit_btn", use_container_width=True):
                if str(eu["USUARIO"]).lower() == st.session_state.auth_usuario.lower() and novo_status != "SIM":
                    st.error("Não é permitido inativar o próprio usuário administrador.")
                else:
                    usuarios_df.loc[usuarios_df.index[idx_usr], "ATIVO"] = novo_status
                    if str(eu["PERFIL"]).lower() == "consulta":
                        if nova_filial_edit == "TODAS":
                            st.error("Usuário de Consulta deve permanecer vinculado a uma filial específica.")
                            st.stop()
                        usuarios_df.loc[usuarios_df.index[idx_usr], "FILIAL"] = DataUtils.normalizar_texto(nova_filial_edit)
                    if nova_senha_edit:
                        usuarios_df.loc[usuarios_df.index[idx_usr], "SENHA_HASH"] = _hash_senha(nova_senha_edit)
                    salvar_usuarios_acesso(usuarios_df)
                    st.success("Usuário atualizado.")
                    st.rerun()

if is_admin:
    if _ABA_ATIVA == BACKUP_TAB_INDEX:
        st.subheader("💾 Backup e Segurança dos Dados")
        st.info(
            "Esta área protege os dados inseridos diretamente no aplicativo: cadastros, "
            "códigos funcionais, datas, ausências, desclassificações, categorias, usuários, "
            "controles e históricos. O código cria um snapshot automático antes das gravações."
        )

        data_abs = os.path.abspath(DATA_DIR or ".")
        rs = remoto_status()
        colb1, colb2, colb3 = st.columns(3)
        with colb1:
            st.metric("Arquivos de dados", len(_arquivos_de_dados_para_backup()))
        with colb2:
            backups_info = _listar_backups_salvos()
            st.metric("Backups locais", len(backups_info))
        with colb3:
            if rs["ativo"]:
                st.success(f"🟢 Backup externo ativo ({rs['modo']})")
            else:
                st.warning("🟡 Backup externo não configurado")

        st.caption(f"Pasta de dados atual: {data_abs} · Módulo de backup: {_VERSAO_BACKUP}")
        if not rs["ativo"]:
            st.warning(
                "Sem backup externo, os dados gravados no servidor podem ser perdidos quando a hospedagem "
                "reconstruir o serviço. Configure S3_BUCKET, S3_ENDPOINT_URL, S3_ACCESS_KEY_ID e "
                "S3_SECRET_ACCESS_KEY (ou GITHUB_TOKEN e GITHUB_REPO para usar um repositório privado do GitHub, "
                "ou BACKUP_REMOTE=dir com BACKUP_REMOTE_DIR) e reinicie o app."
            )
            st.caption(
                "Variáveis detectadas → "
                + " · ".join(f"{n}: {'✅' if _cfg(n) else '❌'}" for n in ["GITHUB_TOKEN", "GITHUB_REPO", "GITHUB_BRANCH"])
                + f" · DATA_DIR: {'✅' if (os.getenv('DATA_DIR') or _cfg('DATA_DIR')) else '❌'}"
            )
            if rs["erro"]:
                st.error(f"Falha ao iniciar o backup externo: {rs['erro']}")
        else:
            if rs["erro"]:
                st.error(f"Último erro de sincronização: {rs['erro']}")
            elif rs["ultimo_ok"]:
                st.caption(f"☁️ Última sincronização com sucesso: {rs['ultimo_ok']}")

            st.markdown("#### ☁️ Backup externo")
            if rs["modo"].startswith("GitHub"):
                _tok = _cfg("GITHUB_TOKEN")
                st.caption(f"Token lido: {len(_tok)} caracteres, começa com “{_tok[:11]}”. "
                           "Um token de granularidade fina costuma ter cerca de 90 caracteres e começar com github_pat_.")
            if st.button("🔌 Testar conexão", key="remoto_testar", use_container_width=True):
                _ok, _msg = remoto_testar_conexao()
                (st.success if _ok else st.error)(_msg)
            e1, e2, e3 = st.columns(3)
            with e1:
                if st.button("☁️ Enviar tudo agora", key="remoto_enviar_tudo", use_container_width=True):
                    n_env = remoto_enviar_tudo(); remoto_snapshot(forcar=True)
                    st.success(f"{n_env} arquivo(s) enviados e snapshot criado.")
            with e2:
                if st.button("⬇️ Restaurar arquivos ausentes", key="remoto_rest_falta", use_container_width=True):
                    n_rest = remoto_restaurar(False)
                    _pos_restauracao()
                    st.success(f"{n_rest} arquivo(s) restaurados.")
                    st.rerun()
            with e3:
                conf_sobre = st.checkbox("Confirmo sobrescrever os dados atuais", key="remoto_conf_sobre")
                if st.button("♻️ Restaurar tudo (sobrescreve)", key="remoto_rest_tudo", use_container_width=True, disabled=not conf_sobre):
                    try:
                        garantir_diretorio(); os.makedirs(BACKUP_DIR, exist_ok=True)
                        with open(os.path.join(BACKUP_DIR, _nome_backup("antes_restaurar")), "wb") as f:
                            f.write(criar_backup_manual_bytes())
                    except Exception:
                        pass
                    n_rest = remoto_restaurar(True)
                    _pos_restauracao()
                    st.success(f"{n_rest} arquivo(s) restaurados do backup externo.")
                    st.rerun()

            if rs["modo"].startswith("GitHub"):
                st.caption("🗂️ O histórico de versões está nos commits do repositório do GitHub.")
            snaps = remoto_listar_snapshots()
            if snaps:
                st.markdown("#### 🗂️ Snapshots externos (histórico de versões)")
                st.dataframe(pd.DataFrame(snaps)[["ARQUIVO", "DATA", "TAMANHO"]], use_container_width=True, hide_index=True)
                sel_snap = st.selectbox("Selecionar snapshot", [x["ARQUIVO"] for x in snaps], key="remoto_snap_sel")
                item_snap = next((x for x in snaps if x["ARQUIVO"] == sel_snap), None)
                if item_snap:
                    try:
                        st.download_button("⬇️ Baixar snapshot selecionado", data=remoto_baixar_snapshot(item_snap["KEY"]),
                                           file_name=item_snap["ARQUIVO"], mime="application/zip",
                                           key="remoto_snap_dl", use_container_width=True)
                    except Exception as exc:
                        st.error(f"Não foi possível ler o snapshot: {exc}")

        with st.expander("📥 Restaurar a partir de um arquivo .zip de backup"):
            up_zip = st.file_uploader("Arquivo .zip gerado por este sistema", type=["zip"], key="restaurar_zip_up")
            conf_zip = st.checkbox("Confirmo sobrescrever os dados atuais com o conteúdo do .zip", key="restaurar_zip_conf")
            if st.button("Restaurar do .zip", key="restaurar_zip_btn", disabled=(up_zip is None or not conf_zip)):
                try:
                    n_zip = restaurar_zip_bytes(up_zip.getvalue(), sobrescrever=True)
                    _pos_restauracao()
                    st.success(f"{n_zip} arquivo(s) restaurados.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Não foi possível restaurar: {exc}")

        b1, b2 = st.columns(2)
        with b1:
            if st.button("📦 Criar backup agora", key="backup_now", type="primary", use_container_width=True):
                try:
                    caminho = None
                    garantir_diretorio()
                    os.makedirs(BACKUP_DIR, exist_ok=True)
                    caminho = os.path.join(BACKUP_DIR, _nome_backup("manual"))
                    dados = criar_backup_manual_bytes()
                    with open(caminho, "wb") as f: f.write(dados)
                    _limpar_backups_antigos()
                    st.success(f"Backup criado com sucesso: {os.path.basename(caminho)}")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Não foi possível criar o backup: {exc}")
        with b2:
            dados_atual = criar_backup_manual_bytes()
            st.download_button(
                "⬇️ Baixar backup dos dados atuais",
                data=dados_atual,
                file_name=f"backup_dados_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
                mime="application/zip",
                key="backup_download_now",
                use_container_width=True,
            )

        backups_info = _listar_backups_salvos()
        if backups_info:
            st.markdown("#### 📚 Backups automáticos e manuais armazenados")
            tabela_bk = pd.DataFrame(backups_info)[["ARQUIVO", "DATA", "TAMANHO"]]
            st.dataframe(tabela_bk, use_container_width=True, hide_index=True)

            nomes_bk = [x["ARQUIVO"] for x in backups_info]
            sel_bk = st.selectbox("Selecionar backup para baixar", nomes_bk, key="backup_sel")
            item_bk = next((x for x in backups_info if x["ARQUIVO"] == sel_bk), None)
            if item_bk and os.path.exists(item_bk["CAMINHO"]):
                with open(item_bk["CAMINHO"], "rb") as f:
                    st.download_button(
                        "⬇️ Baixar backup selecionado",
                        data=f.read(),
                        file_name=item_bk["ARQUIVO"],
                        mime="application/zip",
                        key="backup_download_selected",
                        use_container_width=True,
                    )
        else:
            st.info("Nenhum backup automático/manual foi armazenado ainda. Crie o primeiro usando os botões acima.")

        st.markdown("#### 🛡️ O que fica protegido")
        st.write(
            "Motoristas e seus dados administrativos, placas, categorias por placa, "
            "ausências, desclassificações, controle de jornada, excesso de velocidade, "
            "usuários/permissões e históricos de abastecimentos."
        )


def _render_eventos_pilar(tab, titulo, info, key_prefix, df_key, saver, is_excesso=False, df_automatico=None):
    if _ABA_ATIVA == tab:
        st.subheader(titulo)
        if not is_admin:
            st.info("Seu perfil tem acesso somente para consulta. Lançamento e exclusão de eventos são exclusivos do Administrador.")
            if is_excesso and df_automatico is not None and not df_automatico.empty:
                ex_auto = df_automatico.copy()
                # O extrato oficial traz motorista/filial/eventos, mas pode não trazer categoria.
                # Busca a categoria no resultado consolidado do motorista.
                if "CATEGORIA" not in ex_auto.columns:
                    ex_auto["CATEGORIA"] = ""
                mapa_cat_ex = {}
                if "MOTORISTA" in res_f.columns and "CATEGORIA" in res_f.columns:
                    mapa_cat_ex = {
                        DataUtils.normalizar_texto(r["MOTORISTA"]): DataUtils.normalizar_texto(r["CATEGORIA"])
                        for _, r in res_f[["MOTORISTA", "CATEGORIA"]].dropna(subset=["MOTORISTA"]).iterrows()
                        if DataUtils.normalizar_texto(r["CATEGORIA"])
                    }
                ex_auto["CATEGORIA"] = ex_auto.apply(
                    lambda r: DataUtils.normalizar_texto(r.get("CATEGORIA", "")) or mapa_cat_ex.get(DataUtils.normalizar_texto(r.get("MOTORISTA", "")), ""),
                    axis=1,
                )
                ex_auto["VALOR/EVENTO"] = ex_auto["CATEGORIA"].apply(valor_ponto_categoria)
                ex_auto["DESCONTO"] = pd.to_numeric(ex_auto["EVENTOS"], errors="coerce").fillna(0) * ex_auto["VALOR/EVENTO"]
                for _c in ["MOTORISTA","FILIAL","EVENTOS","VALOR/EVENTO","DESCONTO","ARQUIVO_FONTE"]:
                    if _c not in ex_auto.columns: ex_auto[_c] = ""
                st.dataframe(ex_auto[["MOTORISTA","FILIAL","EVENTOS","VALOR/EVENTO","DESCONTO","ARQUIVO_FONTE"]], use_container_width=True, hide_index=True)
                return
            df_at = st.session_state[df_key].copy()
            if df_at.empty:
                st.info("Nenhum lançamento registrado.")
            else:
                ex = df_at.copy()
                ex["VALOR/EVENTO"] = ex["CATEGORIA"].apply(valor_ponto_categoria)
                ex["DESCONTO"] = pd.to_numeric(ex["EVENTOS"], errors="coerce").fillna(0) * ex["VALOR/EVENTO"]
                st.dataframe(ex, use_container_width=True, hide_index=True)
            return
        else:
            st.info(info)
            if is_excesso and df_automatico is not None and not df_automatico.empty:
                st.success(f"✅ Extrato automático carregado: {len(df_automatico)} motoristas com eventos na competência {dt_ini.strftime('%d/%m/%Y')} → {dt_fim.strftime('%d/%m/%Y')}.")
                ex_auto = df_automatico.copy()
                mapa_cat_ex = {}
                if not res_f.empty and "MOTORISTA" in res_f.columns and "CATEGORIA" in res_f.columns:
                    for _, rr in res_f[["MOTORISTA", "CATEGORIA"]].dropna(subset=["MOTORISTA"]).iterrows():
                        chave = DataUtils.normalizar_texto(rr["MOTORISTA"])
                        catv = DataUtils.normalizar_texto(rr["CATEGORIA"])
                        if chave and catv:
                            mapa_cat_ex[chave] = catv
                ex_auto["CATEGORIA"] = ex_auto.get("CATEGORIA", "")
                ex_auto["CATEGORIA"] = ex_auto.apply(
                    lambda r: DataUtils.normalizar_texto(r.get("CATEGORIA", "")) or mapa_cat_ex.get(DataUtils.normalizar_texto(r.get("MOTORISTA", "")), ""),
                    axis=1,
                )
                ex_auto["VALOR/EVENTO"] = ex_auto["CATEGORIA"].map(valor_ponto_categoria).fillna(0.0)
                ex_auto["DESCONTO"] = ex_auto["EVENTOS"] * ex_auto["VALOR/EVENTO"]
                ex_auto["VALOR/EVENTO"] = ex_auto["VALOR/EVENTO"].map(lambda x:f"R$ {x:,.2f}".replace(",","X").replace(".",",").replace("X","."))
                ex_auto["DESCONTO"] = ex_auto["DESCONTO"].map(lambda x:f"R$ {x:,.2f}".replace(",","X").replace(".",",").replace("X","."))
                # Algumas versões do extrato/arquivo podem não trazer todos os
                # campos auxiliares. Exibe somente as colunas existentes,
                # evitando KeyError e mantendo a importação automática.
                colunas_auto = ["MOTORISTA", "FILIAL", "EVENTOS", "VALOR/EVENTO", "DESCONTO", "ARQUIVO_FONTE"]
                for _c in colunas_auto:
                    if _c not in ex_auto.columns:
                        ex_auto[_c] = ""
                st.dataframe(ex_auto[colunas_auto], use_container_width=True, hide_index=True)
                st.caption("Os eventos acima são usados automaticamente no cálculo do prêmio. O lançamento manual fica disponível apenas como fallback quando não houver extrato para a competência.")
                return
            st.caption("TRUCK R$ 1,40 | BITRUCK R$ 1,63 | CARRETA R$ 1,87 | BITREM R$ 2,10 | RODOTREM/RODOENTREGA R$ 2,45")
            mots=sorted(cadastro["MOTORISTA_CADASTRO"].dropna().unique().tolist())
            if mots:
                with st.form(f"form_{key_prefix}", clear_on_submit=True):
                    c1,c2,c3=st.columns(3)
                    with c1: mot_e=st.selectbox("Motorista",mots,key=f"{key_prefix}_mot")
                    mot_row=res_f[res_f["MOTORISTA"]==mot_e] if not res_f.empty else pd.DataFrame()
                    cat_default=mot_row["CATEGORIA"].iloc[0] if not mot_row.empty else (cats_lista[1] if len(cats_lista)>1 else "TRUCK")
                    cat_opts=sorted(set(list(VALOR_PONTO_POR_CATEGORIA)+[normalizar_categoria_evento(cat_default)]))
                    with c2: cat_e=st.selectbox("Categoria do evento",cat_opts,index=cat_opts.index(normalizar_categoria_evento(cat_default)) if normalizar_categoria_evento(cat_default) in cat_opts else 0,key=f"{key_prefix}_cat")
                    with c3: data_e=st.date_input("Data do evento",value=dt_fim,key=f"{key_prefix}_data")
                    qtd=st.number_input("Quantidade de eventos",min_value=1,step=1,value=1,key=f"{key_prefix}_qtd")
                    obs=st.text_input("Observação",key=f"{key_prefix}_obs")
                    if st.form_submit_button("➕ Lançar evento",use_container_width=True, disabled=(not is_admin)):
                        novo=pd.DataFrame([{"MOTORISTA":mot_e,"CATEGORIA":normalizar_categoria_evento(cat_e),"DATA_EVENTO":data_e.strftime("%d/%m/%Y"),"EVENTOS":int(qtd),"OBSERVACAO":obs}])
                        df_at=st.session_state[df_key]
                        st.session_state[df_key]=pd.concat([df_at,novo],ignore_index=True)
                        saver(st.session_state[df_key])
                        st.rerun()
            df_at=st.session_state[df_key].copy()
            if df_at.empty:
                st.info("Nenhum lançamento registrado.")
            else:
                ex=df_at.copy()
                ex["VALOR/EVENTO"]=ex["CATEGORIA"].apply(valor_ponto_categoria)
                ex["DESCONTO"]=pd.to_numeric(ex["EVENTOS"],errors="coerce").fillna(0)*ex["VALOR/EVENTO"]
                ex["VALOR/EVENTO"]=ex["VALOR/EVENTO"].map(lambda x:f"R$ {x:,.2f}".replace(",","X").replace(".",",").replace("X","."))
                ex["DESCONTO"]=ex["DESCONTO"].map(lambda x:f"R$ {x:,.2f}".replace(",","X").replace(".",",").replace("X","."))
                st.dataframe(ex,use_container_width=True,hide_index=True)
                opts=[f"[{i}] {r['MOTORISTA']} — {r['DATA_EVENTO']} — {r['EVENTOS']} evento(s)" for i,r in df_at.reset_index(drop=True).iterrows()]
                sel=st.selectbox("🗑️ Registro para excluir",opts,key=f"{key_prefix}_del")
                if st.button("🗑️ Excluir registro selecionado",key=f"{key_prefix}_del_btn", disabled=(not is_admin)):
                    idx=int(sel.split("]")[0].replace("[",""))
                    st.session_state[df_key]=df_at.drop(index=idx).reset_index(drop=True)
                    saver(st.session_state[df_key]); st.rerun()

_render_eventos_pilar(
    8, "🚨 Excesso de Velocidade",
    "Até 30 eventos: desconto por evento. Mais de 30 eventos no período: perda integral do prêmio.",
    "excesso", "excesso_velocidade", salvar_excesso_velocidade, True,
    df_automatico=carregar_excesso_velocidade_automatico(dt_ini, dt_fim)
)
_diag_j = getattr(_PERSIST, "diag_interacoes", {}) or {}
if _ABA_ATIVA == 9 and _diag_j.get("aviso"):
    st.warning(_diag_j["aviso"])
_render_eventos_pilar(
    9, "⏱️ Controle de Jornada - Macros e Intervalos Incorretos",
    "Os eventos vêm do arquivo “Interações manuais” da competência (mesma estrutura do extrato de velocidade). Cada evento desconta o valor da categoria do motorista, igual ao excesso de velocidade, e não há limite de eventos: não existe desclassificação por quantidade.",
    "jornada", "controle_jornada", salvar_controle_jornada, True,
    df_automatico=carregar_interacoes_manuais_automatico(dt_ini, dt_fim)
)
