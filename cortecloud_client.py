"""Cliente oficial da API Pública do Cortecloud (esquema SB1-HMAC-SHA256).

Implementa exatamente a especificação de autenticação HMAC-SHA256 da Serrabits
e o envio direto de serviços via `POST /services`.
"""
import hashlib
import hmac
import json
import urllib.error
import urllib.parse
import urllib.request

CORTECLOUD_URLS = {
    "producao": "https://apis.cortecloud.com.br",
    "homologacao": "https://apis.ccstg.com.br",
}


def encode_component(value) -> str:
  """Reproduz o encodeURIComponent do JavaScript."""
  return urllib.parse.quote(str(value), safe="!*'()")


def canonical_query_string(query_pairs: list[tuple[str, str]]) -> str:
  return "&".join(
      f"{encode_component(k)}={encode_component(v)}"
      for k, v in sorted(query_pairs, key=lambda kv: (kv[0], kv[1]))
  )


def build_canonical_request(
    method: str,
    path: str,
    query_pairs: list[tuple[str, str]],
    host: str,
    body: bytes = b"",
) -> str:
  payload_hash = hashlib.sha256(body).hexdigest()
  return "\n".join([
      method.upper(),
      path or "/",
      canonical_query_string(query_pairs),
      f"host:{host}\n",
      "host",
      payload_hash,
  ])


def calcular_assinatura_hmac(
    secret_key: str,
    method: str,
    path: str,
    query_pairs: list[tuple[str, str]],
    host: str,
    body: bytes = b"",
) -> str:
  canonical = build_canonical_request(method, path, query_pairs, host, body=body)
  return hmac.new(
      secret_key.encode("utf-8"), canonical.encode("utf-8"), hashlib.sha256
  ).hexdigest()


def gerar_header_authorization(
    api_key: str,
    secret_key: str,
    method: str,
    url: str,
    body: bytes = b"",
) -> str:
  parsed = urllib.parse.urlsplit(url)
  path = parsed.path or "/"
  query_pairs = urllib.parse.parse_qsl(parsed.query, keep_blank_values=True)
  host = parsed.netloc
  signature = calcular_assinatura_hmac(
      secret_key=secret_key,
      method=method,
      path=path,
      query_pairs=query_pairs,
      host=host,
      body=body,
  )
  return (
      f'SB1-HMAC-SHA256 api-key="{api_key}", '
      f'signed-headers="host", signature="{signature}"'
  )


def _limpar_texto(val, max_len: int = 255) -> str:
  if val is None:
    return ""
  return str(val).strip()[:max_len]


def _resolver_codigo_material(valor: str, mapa_materiais: dict[str, str]) -> str:
  bruto = _limpar_texto(valor)
  if not bruto:
    return ""
  if bruto in mapa_materiais and str(mapa_materiais[bruto]).strip():
    return _limpar_texto(mapa_materiais[bruto])
  chave_lower = bruto.lower()
  for k, v in mapa_materiais.items():
    if str(k).strip().lower() == chave_lower and str(v).strip():
      return _limpar_texto(v)
  return bruto


def montar_payload_criar_servico(
    colunas: list[str],
    linhas_valores: list[dict],
    production_internal_code: str,
    carpenter_email: str,
    carpenter_name: str,
    carpenter_internal_code: str,
    cliente: str = "",
    ambiente: str = "",
    service_internal_code: str = "",
    mapa_materiais: dict[str, str] | None = None,
) -> dict:
  """Monta o JSON exato esperado por `POST /services` do Cortecloud."""
  if not linhas_valores:
    raise ValueError("Nenhuma peça informada para enviar ao Cortecloud.")
  if len(linhas_valores) > 500:
    raise ValueError(
        f"O Cortecloud aceita no máximo 500 peças por serviço (enviadas: {len(linhas_valores)})."
    )

  mapa = mapa_materiais or {}
  eh_tmk = "COMP\n2750" in colunas or "QUANT" in colunas
  parts = []

  for i, row in enumerate(linhas_valores, start=1):
    if eh_tmk:
      qtd_raw = row.get("QUANT", 1)
      comp_raw = row.get("COMP\n2750", 0)
      larg_raw = row.get("LARG\n1840", 0)
      funcao = _limpar_texto(row.get("NOME DA PEÇA", "")) or "Peça"
      complemento = _limpar_texto(row.get("OBS 1", ""))
      cor = _limpar_texto(row.get("COR MDF", ""))
      esp = _limpar_texto(row.get("ESP MDF", ""))
      mat_nome = f"{cor} {esp}".strip()
      esp_fita = _limpar_texto(row.get("ESP FITA", ""))
      fita_padrao = f"Fita {esp_fita}".strip() if esp_fita else ""
      c1_raw = fita_padrao if _limpar_texto(row.get("FITA \n1ª COMP ", "")) else ""
      c2_raw = fita_padrao if _limpar_texto(row.get("FITA \n2ª COMP ", "")) else ""
      l1_raw = fita_padrao if _limpar_texto(row.get("FITA \n1ª LARG", "")) else ""
      l2_raw = fita_padrao if _limpar_texto(row.get("FITA \n2ª LARG", "")) else ""
    else:
      qtd_raw = row.get("Quantidade", 1)
      comp_raw = row.get("Comprimento", 0)
      larg_raw = row.get("Largura", 0)
      funcao = _limpar_texto(row.get("Função", "")) or "Peça"
      complemento = _limpar_texto(row.get("Complemento", ""))
      mat_nome = _limpar_texto(row.get("Material", ""))
      c1_raw = _limpar_texto(row.get("Fita C1", ""))
      c2_raw = _limpar_texto(row.get("Fita C2", ""))
      l1_raw = _limpar_texto(row.get("Fita L1", ""))
      l2_raw = _limpar_texto(row.get("Fita L2", ""))

    try:
      qtd = int(float(qtd_raw))
      comp = round(float(comp_raw), 2)
      larg = round(float(larg_raw), 2)
    except (ValueError, TypeError) as exc:
      raise ValueError(f"Linha {i}: quantidade ou medida inválida.") from exc

    if qtd <= 0 or comp <= 0 or larg <= 0:
      raise ValueError(
          f"Linha {i} ({funcao}): quantidade, comprimento e largura devem ser maiores que zero."
      )
    if comp > 9999.99 or larg > 9999.99:
      raise ValueError(
          f"Linha {i} ({funcao}): medidas devem ser no máximo 9999.99 mm."
      )

    mat_code = _resolver_codigo_material(mat_nome, mapa)
    if not mat_code:
      raise ValueError(
          f"Linha {i} ({funcao}): material vazio — o Cortecloud exige um código de material."
      )

    def _fita_obj(raw_val: str):
      code = _resolver_codigo_material(raw_val, mapa)
      return {"internalCode": code} if code else None

    peca = {
        "quantity": qtd,
        "c": comp,
        "l": larg,
        "function": funcao,
        "complement": complemento,
        "material": {"internalCode": mat_code},
        "c1": _fita_obj(c1_raw),
        "c2": _fita_obj(c2_raw),
        "l1": _fita_obj(l1_raw),
        "l2": _fita_obj(l2_raw),
    }
    if cliente.strip():
      peca["client"] = _limpar_texto(cliente)
    if ambiente.strip():
      peca["furniture"] = _limpar_texto(ambiente)

    parts.append(peca)

  payload = {
      "productionInternalCode": _limpar_texto(production_internal_code),
      "carpenterEmail": _limpar_texto(carpenter_email),
      "carpenterName": _limpar_texto(carpenter_name),
      "carpenterInternalCode": _limpar_texto(carpenter_internal_code),
      "parts": parts,
  }
  if service_internal_code.strip():
    payload["serviceInternalCode"] = _limpar_texto(service_internal_code)

  return payload


def gerar_json_importacao_cortecloud(
    colunas: list[str], linhas_valores: list[dict]
) -> dict:
  """Gera o objeto JSON oficial de Importação de Peças do Cortecloud (`{"parts": [...]}`).

  Funciona para qualquer marcenaria sem credenciais HMAC: basta carregar o `.json`
  em Novo Serviço Completo -> Importar peças -> Carregar arquivo Cortecloud.
  """
  if not linhas_valores:
    raise ValueError("Nenhuma peça informada para gerar o JSON do Cortecloud.")

  eh_tmk = "COMP\n2750" in colunas or "QUANT" in colunas
  parts = []

  for row in linhas_valores:
    if eh_tmk:
      qtd_raw = row.get("QUANT", 1)
      comp_raw = row.get("COMP\n2750", 0)
      larg_raw = row.get("LARG\n1840", 0)
      funcao = _limpar_texto(row.get("NOME DA PEÇA", "")) or "Peça"
      complemento = _limpar_texto(row.get("OBS 1", ""))
      cor = _limpar_texto(row.get("COR MDF", ""))
      esp = _limpar_texto(row.get("ESP MDF", ""))
      material = f"{cor} {esp}".strip()
      esp_fita = _limpar_texto(row.get("ESP FITA", ""))
      fita_padrao = f"Fita {esp_fita}".strip() if esp_fita else "Fita"
      c1 = fita_padrao if _limpar_texto(row.get("FITA \n1ª COMP ", "")) else None
      c2 = fita_padrao if _limpar_texto(row.get("FITA \n2ª COMP ", "")) else None
      l1 = fita_padrao if _limpar_texto(row.get("FITA \n1ª LARG", "")) else None
      l2 = fita_padrao if _limpar_texto(row.get("FITA \n2ª LARG", "")) else None
    else:
      qtd_raw = row.get("Quantidade", 1)
      comp_raw = row.get("Comprimento", 0)
      larg_raw = row.get("Largura", 0)
      funcao = _limpar_texto(row.get("Função", "")) or "Peça"
      complemento = _limpar_texto(row.get("Complemento", ""))
      material = _limpar_texto(row.get("Material", ""))
      c1 = _limpar_texto(row.get("Fita C1", "")) or None
      c2 = _limpar_texto(row.get("Fita C2", "")) or None
      l1 = _limpar_texto(row.get("Fita L1", "")) or None
      l2 = _limpar_texto(row.get("Fita L2", "")) or None

    try:
      qtd = int(float(qtd_raw))
      comp = round(float(comp_raw), 2)
      larg = round(float(larg_raw), 2)
    except (ValueError, TypeError):
      continue
    if qtd <= 0 or comp <= 0 or larg <= 0:
      continue

    parts.append({
        "quantity": qtd,
        "c": comp,
        "l": larg,
        "function": funcao,
        "complement": complemento,
        "c1": c1,
        "c2": c2,
        "l1": l1,
        "l2": l2,
        "material": material,
        "machining": None,
    })

  if not parts:
    raise ValueError("Nenhuma peça com quantidade e medidas válidas para exportar.")

  return {"parts": parts}


def _executar_requisicao(
    base_url: str,
    api_key: str,
    secret_key: str,
    company_internal_code: str,
    method: str,
    path_com_query: str,
    payload: dict | None = None,
    timeout: int = 25,
) -> tuple[int, dict]:
  url = base_url.rstrip("/") + path_com_query
  body_bytes = b""
  headers = {
      "x-company-internal-code": company_internal_code.strip(),
      "Accept": "application/json",
  }
  if payload is not None:
    body_bytes = json.dumps(
        payload, ensure_ascii=False, separators=(",", ":")
    ).encode("utf-8")
    headers["Content-Type"] = "application/json"

  headers["Authorization"] = gerar_header_authorization(
      api_key=api_key.strip(),
      secret_key=secret_key.strip(),
      method=method,
      url=url,
      body=body_bytes,
  )

  req = urllib.request.Request(
      url=url,
      data=body_bytes if payload is not None else None,
      headers=headers,
      method=method.upper(),
  )
  try:
    with urllib.request.urlopen(req, timeout=timeout) as resp:
      raw = resp.read().decode("utf-8", errors="replace")
      try:
        dados = json.loads(raw) if raw.strip() else {}
      except json.JSONDecodeError:
        dados = {"raw": raw}
      return resp.status, dados
  except urllib.error.HTTPError as exc:
    raw = exc.read().decode("utf-8", errors="replace")
    try:
      dados = json.loads(raw) if raw.strip() else {}
    except json.JSONDecodeError:
      dados = {"detail": raw or str(exc)}
    return exc.code, dados
  except urllib.error.URLError as exc:
    raise RuntimeError(
        f"Não foi possível conectar à API do Cortecloud: {exc.reason}"
    ) from exc


def criar_servico_cortecloud(
    ambiente: str,
    api_key: str,
    secret_key: str,
    company_internal_code: str,
    payload: dict,
) -> tuple[int, dict]:
  base_url = CORTECLOUD_URLS.get(ambiente, CORTECLOUD_URLS["producao"])
  return _executar_requisicao(
      base_url=base_url,
      api_key=api_key,
      secret_key=secret_key,
      company_internal_code=company_internal_code,
      method="POST",
      path_com_query="/services",
      payload=payload,
  )


def testar_conexao_cortecloud(
    ambiente: str,
    api_key: str,
    secret_key: str,
    company_internal_code: str,
) -> tuple[int, dict]:
  base_url = CORTECLOUD_URLS.get(ambiente, CORTECLOUD_URLS["producao"])
  return _executar_requisicao(
      base_url=base_url,
      api_key=api_key,
      secret_key=secret_key,
      company_internal_code=company_internal_code,
      method="GET",
      path_com_query="/materials/boards?limit=1",
      payload=None,
  )
