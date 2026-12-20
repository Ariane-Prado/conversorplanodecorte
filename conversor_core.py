"""Motor puro de conversão XML Promob / Start KNR -> tabela de revisão e Excel.

Sem dependências de interface gráfica (Tkinter/CustomTkinter), reutilizado pelo
backend web FastAPI e pelos testes automatizados.
"""
import io
import re
import xml.etree.ElementTree as ET
import zipfile
import openpyxl
import pandas as pd

from constantes import (
    DICAS_COLUNAS,
    FORNECEDORES_DISPONIVEIS,
    FORNECEDORES_FORMATO_PADRAO,
    FORNECEDORES_FORMATO_TMK,
    FUNCOES_AFETADAS_TERCEIRIZACAO,
    LIMITE_MAX_COMPRIMENTO,
    LIMITE_MAX_LARGURA,
)
from regras_marcenaria import (
    _encontrar_item_ancestral,
    calcular_delta_fundo_xml,
    calcular_deltas_ajuste_df,
    deve_ignorar_item,
    eh_modulo_canto_l,
    extrair_espessura_fita,
    extrair_fabricantes_do_xml,
    extrair_modulo_pai,
    extrair_referencias,
    extrair_servicos_adicionais,
    formatar_material_com_espessura,
    mapear_contexto_modulos_xml,
    renomear_funcao,
)

COLUNAS_PADRAO = [
    "Quantidade",
    "Comprimento",
    "Largura",
    "Função",
    "Fita C1",
    "Fita C2",
    "Fita L1",
    "Fita L2",
    "Material",
    "Complemento",
    "Girar",
]

COLUNAS_TMK = [
    "ITEM",
    "QUANT",
    "COMP\n2750",
    "LARG\n1840",
    "NOME DA PEÇA",
    "SERVIÇO ADICIONAIS",
    "AMBIENTE",
    "CLIENTE",
    "OBS 1",
    "OBS 2",
    "FITA \n1ª COMP ",
    "FITA \n2ª COMP ",
    "FITA \n1ª LARG",
    "FITA \n2ª LARG",
    "COR MDF",
    "ESP MDF",
    "ESP FITA",
]


def _parse_xml_root(xml_bytes: bytes) -> ET.Element:
  """Faz o parse seguro de bytes XML em um Element raiz."""
  if not xml_bytes or not xml_bytes.strip():
    raise ValueError("O arquivo XML está vazio.")
  try:
    return ET.fromstring(xml_bytes)
  except ET.ParseError as exc:
    raise ValueError(f"Arquivo XML inválido: {exc}") from exc


def extrair_cliente_ambiente_root(root: ET.Element) -> tuple[str, str]:
  """Extrai cliente e ambiente diretamente de um Element raiz XML."""
  cliente = ""
  ambiente = ""

  for customer in root.findall(".//CUSTOMERSDATA/DATA"):
    id_attr = customer.attrib.get("ID", "").lower()
    if id_attr in ("nomecliente", "cliente", "nome"):
      val = customer.attrib.get("VALUE", "").strip()
      if val:
        cliente = val
        break

  if not cliente:
    for elem in root.iter():
      if elem.tag.upper() in ("CUSTOMER", "CLIENTE"):
        val = (
            elem.attrib.get("NAME")
            or elem.attrib.get("NOME")
            or (elem.text or "")
        ).strip()
        if val:
          cliente = val
          break

  amb = root.find(".//AMBIENTS/AMBIENT")
  if amb is not None:
    ambiente = amb.attrib.get("DESCRIPTION", "").strip()

  return cliente, ambiente


def listar_modulos_canto_l_root(root: ET.Element) -> list[dict]:
  """Lista módulos de Canto L a partir do Element raiz do XML."""
  ambients_section = root.find("AMBIENTS")
  items_source = (
      ambients_section.findall(".//ITEM")
      if ambients_section is not None
      else root.findall(".//ITEM")
  )
  parent_map = {c: p for p in root.iter() for c in p}
  vistos = set()
  modulos = []

  for item in items_source:
    refs = extrair_referencias(item)
    if deve_ignorar_item(item, refs):
      continue
    modulo_item = _encontrar_item_ancestral(item, parent_map)
    if modulo_item is None:
      continue
    modulo_nome = modulo_item.attrib.get("DESCRIPTION", "").strip()
    if not eh_modulo_canto_l(modulo_nome) or modulo_nome in vistos:
      continue
    vistos.add(modulo_nome)
    try:
      comprimento = float(modulo_item.attrib.get("WIDTH", "0"))
    except ValueError:
      comprimento = 0.0
    try:
      largura = float(modulo_item.attrib.get("DEPTH", "0"))
    except ValueError:
      largura = 0.0
    modulos.append(
        {"nome": modulo_nome, "comprimento": comprimento, "largura": largura}
    )

  return modulos


def analisar_xml_bytes(xml_bytes: bytes) -> dict:
  """Analisa o XML enviado e retorna cliente, ambiente e módulos Canto L."""
  root = _parse_xml_root(xml_bytes)
  cliente, ambiente = extrair_cliente_ambiente_root(root)
  modulos_canto_l = listar_modulos_canto_l_root(root)
  return {
      "cliente": cliente,
      "ambiente": ambiente,
      "modulos_canto_l": modulos_canto_l,
  }


def processar_xml_bytes(
    xml_bytes: bytes,
    cliente: str = "",
    ambiente: str = "",
    fornecedor_alvo: str = "Teletintas",
    modulos_terceirizados: dict | None = None,
    agrupar: bool = False,
) -> dict:
  """Processa um XML e retorna dados prontos para a tela de revisão web."""
  if fornecedor_alvo not in FORNECEDORES_DISPONIVEIS:
    raise ValueError(f"Fornecedor inválido: {fornecedor_alvo}")

  modulos_terceirizados = modulos_terceirizados or {}
  root = _parse_xml_root(xml_bytes)

  ambients_section = root.find("AMBIENTS")
  items_source = (
      ambients_section.findall(".//ITEM")
      if ambients_section is not None
      else root.findall(".//ITEM")
  )

  parent_map = {c: p for p in root.iter() for c in p}
  fab_map = extrair_fabricantes_do_xml(root)
  contexto_modulos = mapear_contexto_modulos_xml(items_source, parent_map)

  cli_xml, amb_xml = extrair_cliente_ambiente_root(root)
  nome_cliente = (cliente or "").strip() or cli_xml or "Cliente"
  nome_ambiente = (ambiente or "").strip() or amb_xml or "Ambiente"

  rows_padrao = []
  rows_tmk = []
  lista_deltas_fundo = []
  item_num_tmk = 1

  for item in items_source:
    refs = extrair_referencias(item)
    if deve_ignorar_item(item, refs):
      continue

    desc = item.attrib.get("DESCRIPTION", "").strip()
    material = refs.get("MATERIAL", "")

    funcao_formatada = renomear_funcao(desc)
    material_formatado = formatar_material_com_espessura(item, refs, fab_map)
    modulo_nome = extrair_modulo_pai(item, parent_map)
    servico_adic = extrair_servicos_adicionais(item, desc)

    bc1 = refs.get("BC1", "")
    bc2 = refs.get("BC2", "")
    bl1 = refs.get("BL1", "")
    bl2 = refs.get("BL2", "")

    comprimento = float(item.attrib.get("WIDTH", "0"))
    largura = float(item.attrib.get("DEPTH", "0"))
    margem_terceirizacao = float(modulos_terceirizados.get(modulo_nome, 0) or 0)
    if margem_terceirizacao and funcao_formatada in FUNCOES_AFETADAS_TERCEIRIZACAO:
      comprimento += margem_terceirizacao
      largura += margem_terceirizacao

    delta_fundo = calcular_delta_fundo_xml(
        item, refs, parent_map, contexto_modulos
    )
    lista_deltas_fundo.append(delta_fundo)

    qtd = int(float(item.attrib.get("QUANTITY", "1")))

    rows_padrao.append({
        "Quantidade": qtd,
        "Comprimento": comprimento,
        "Largura": largura,
        "Função": funcao_formatada,
        "Fita C1": bc1,
        "Fita C2": bc2,
        "Fita L1": bl1,
        "Fita L2": bl2,
        "Material": material_formatado,
        "Complemento": modulo_nome,
        "Girar": (
            "SIM"
            if item.attrib.get("PLATECUTTINGROTATE", "NONE") != "NONE"
            else "NÃO"
        ),
    })

    cor_mdf = refs.get("MODEL", "").strip()
    if not cor_mdf or cor_mdf.lower() == "unica":
      cor_mdf = material

    height_str = item.attrib.get("HEIGHT", "").strip()
    esp_mdf = ""
    if height_str:
      try:
        h_val = float(height_str)
        esp_mdf = f"{int(h_val) if h_val.is_integer() else h_val}mm"
      except ValueError:
        esp_mdf = ""

    esp_fita = extrair_espessura_fita(bc1, bc2, bl1, bl2)

    rows_tmk.append({
        "ITEM": item_num_tmk,
        "QUANT": qtd,
        "COMP\n2750": comprimento,
        "LARG\n1840": largura,
        "NOME DA PEÇA": funcao_formatada,
        "SERVIÇO ADICIONAIS": servico_adic,
        "AMBIENTE": nome_ambiente,
        "CLIENTE": nome_cliente,
        "OBS 1": modulo_nome,
        "OBS 2": "",
        "FITA \n1ª COMP ": "x" if bc1 else "",
        "FITA \n2ª COMP ": "x" if bc2 else "",
        "FITA \n1ª LARG": "x" if bl1 else "",
        "FITA \n2ª LARG": "x" if bl2 else "",
        "COR MDF": cor_mdf,
        "ESP MDF": esp_mdf,
        "ESP FITA": esp_fita,
    })
    item_num_tmk += 1

  if fornecedor_alvo == "TMKPlanilha":
    colunas = list(COLUNAS_TMK)
    df = pd.DataFrame(rows_tmk, columns=colunas)
  else:
    colunas = list(COLUNAS_PADRAO)
    df = pd.DataFrame(rows_padrao, columns=colunas)

  deltas_por_idx = {
      idx: delta
      for idx, delta in enumerate(lista_deltas_fundo)
      if delta != (0.0, 0.0)
  }

  if agrupar and not df.empty:
    df["_delta_comp_f"] = [d[0] for d in lista_deltas_fundo]
    df["_delta_larg_f"] = [d[1] for d in lista_deltas_fundo]
    if fornecedor_alvo == "TMKPlanilha":
      cols_agrupar = [
          "COMP\n2750",
          "LARG\n1840",
          "NOME DA PEÇA",
          "SERVIÇO ADICIONAIS",
          "AMBIENTE",
          "CLIENTE",
          "OBS 1",
          "OBS 2",
          "FITA \n1ª COMP ",
          "FITA \n2ª COMP ",
          "FITA \n1ª LARG",
          "FITA \n2ª LARG",
          "COR MDF",
          "ESP MDF",
          "ESP FITA",
          "_delta_comp_f",
          "_delta_larg_f",
      ]
      df = df.groupby(cols_agrupar, as_index=False, dropna=False)["QUANT"].sum()
      deltas_por_idx = {
          idx: (float(row["_delta_comp_f"]), float(row["_delta_larg_f"]))
          for idx, row in df.iterrows()
          if (row["_delta_comp_f"] or row["_delta_larg_f"])
      }
      df["ITEM"] = range(1, len(df) + 1)
      df = df[colunas]
    else:
      cols_agrupar = [
          "Comprimento",
          "Largura",
          "Função",
          "Fita C1",
          "Fita C2",
          "Fita L1",
          "Fita L2",
          "Material",
          "Complemento",
          "Girar",
          "_delta_comp_f",
          "_delta_larg_f",
      ]
      df = df.groupby(cols_agrupar, as_index=False, dropna=False)[
          "Quantidade"
      ].sum()
      deltas_por_idx = {
          idx: (float(row["_delta_comp_f"]), float(row["_delta_larg_f"]))
          for idx, row in df.iterrows()
          if (row["_delta_comp_f"] or row["_delta_larg_f"])
      }
      df = df[colunas]

  df.attrs["deltas_fundo"] = deltas_por_idx
  deltas_fundo, deltas_cf = calcular_deltas_ajuste_df(df)

  linhas = []
  for idx, row in df.iterrows():
    registro = {}
    for col in colunas:
      val = row[col]
      if pd.isna(val):
        registro[col] = ""
      elif hasattr(val, "item"):
        registro[col] = val.item()
      else:
        registro[col] = val
    df_f = deltas_fundo.get(idx, (0.0, 0.0))
    df_cf = deltas_cf.get(idx, (0.0, 0.0))
    linhas.append({
        "id": int(idx),
        "valores": registro,
        "delta_fundo": [float(df_f[0]), float(df_f[1])],
        "delta_cf": [float(df_cf[0]), float(df_cf[1])],
    })

  fornecedores_compativeis = (
      list(FORNECEDORES_FORMATO_TMK)
      if fornecedor_alvo == "TMKPlanilha"
      else list(FORNECEDORES_FORMATO_PADRAO)
  )

  return {
      "cliente": nome_cliente,
      "ambiente": nome_ambiente,
      "fornecedor_inicial": fornecedor_alvo,
      "fornecedores_compativeis": fornecedores_compativeis,
      "colunas": colunas,
      "dicas_colunas": {c: DICAS_COLUNAS.get(c, "") for c in colunas},
      "linhas": linhas,
      "limites": {
          "comprimento": LIMITE_MAX_COMPRIMENTO,
          "largura": LIMITE_MAX_LARGURA,
      },
  }


def limpar_nome_arquivo(texto: str) -> str:
  return re.sub(r'[\\/*?:"<>|]', "", (texto or "")).strip().replace(" ", "_") or "Projeto"


def gerar_excel_bytes(
    colunas: list[str], linhas_valores: list[dict], fornecedor: str
) -> bytes:
  """Gera o arquivo .xlsx em memória exatamente no formato esperado pela fábrica."""
  buf = io.BytesIO()
  if fornecedor == "TMKPlanilha":
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PREENCHA AQUI"
    ws.append(list(colunas))
    for linha in linhas_valores:
      ws.append([linha.get(col, "") for col in colunas])
    wb.save(buf)
  else:
    df = pd.DataFrame(linhas_valores, columns=colunas)
    df.to_excel(buf, index=False)
  return buf.getvalue()


def gerar_pacote_exportacao(
    colunas: list[str],
    linhas_valores: list[dict],
    cliente: str,
    ambiente: str,
    fornecedores: list[str],
) -> tuple[bytes, str, str]:
  """Retorna (bytes, filename, media_type) de um .xlsx ou .zip com vários .xlsx."""
  if not fornecedores:
    raise ValueError("Selecione ao menos um fornecedor para exportar.")
  if not linhas_valores:
    raise ValueError("Não há peças para exportar.")

  cli_limpo = limpar_nome_arquivo(cliente)
  amb_limpo = limpar_nome_arquivo(ambiente)

  if len(fornecedores) == 1:
    forn = fornecedores[0]
    xlsx_bytes = gerar_excel_bytes(colunas, linhas_valores, forn)
    filename = f"{cli_limpo}_{amb_limpo}_{limpar_nome_arquivo(forn)}.xlsx"
    return (
        xlsx_bytes,
        filename,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

  zip_buf = io.BytesIO()
  with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
    for forn in fornecedores:
      xlsx_bytes = gerar_excel_bytes(colunas, linhas_valores, forn)
      nome_xlsx = f"{cli_limpo}_{amb_limpo}_{limpar_nome_arquivo(forn)}.xlsx"
      zf.writestr(nome_xlsx, xlsx_bytes)

  filename = f"{cli_limpo}_{amb_limpo}_PlanosDeCorte.zip"
  return zip_buf.getvalue(), filename, "application/zip"


def calcular_total_pecas(colunas: list[str], linhas_valores: list[dict]) -> int:
  col_qtd = "QUANT" if "QUANT" in colunas else "Quantidade"
  total = 0
  for linha in linhas_valores:
    try:
      total += int(float(linha.get(col_qtd, 0) or 0))
    except (ValueError, TypeError):
      pass
  return total


def gerar_tsv_cortecloud(colunas: list[str], linhas_valores: list[dict]) -> str:
  """Gera texto separado por TAB (sem cabeçalho) pronto para colar no Cortecloud.

  Ordem de colunas padrão do Cortecloud:
  Quantidade | Comprimento | Largura | Função | Fita C1 | Fita C2 | Fita L1 | Fita L2 | Material | Complemento | Girar
  """
  if not linhas_valores:
    raise ValueError("Não há peças para enviar ao Cortecloud.")

  eh_tmk = "COMP\n2750" in colunas or "QUANT" in colunas
  linhas_tsv = []

  def _limpar(val) -> str:
    if val is None:
      return ""
    s = str(val).replace("\t", " ").replace("\r", " ").replace("\n", " ").strip()
    return s

  for row in linhas_valores:
    if eh_tmk:
      cor = _limpar(row.get("COR MDF", ""))
      esp = _limpar(row.get("ESP MDF", ""))
      mat = f"{cor} {esp}".strip()
      esp_fita = _limpar(row.get("ESP FITA", ""))
      fita_lbl = f"Fita {esp_fita}".strip() if esp_fita else "x"
      campos = [
          _limpar(row.get("QUANT", "1")),
          _limpar(row.get("COMP\n2750", "0")),
          _limpar(row.get("LARG\n1840", "0")),
          _limpar(row.get("NOME DA PEÇA", "")),
          fita_lbl if _limpar(row.get("FITA \n1ª COMP ", "")) else "",
          fita_lbl if _limpar(row.get("FITA \n2ª COMP ", "")) else "",
          fita_lbl if _limpar(row.get("FITA \n1ª LARG", "")) else "",
          fita_lbl if _limpar(row.get("FITA \n2ª LARG", "")) else "",
          mat,
          _limpar(row.get("OBS 1", "")),
          "NÃO",
      ]
    else:
      campos = [_limpar(row.get(col, "")) for col in COLUNAS_PADRAO]
    linhas_tsv.append("\t".join(campos))

  return "\n".join(linhas_tsv)

