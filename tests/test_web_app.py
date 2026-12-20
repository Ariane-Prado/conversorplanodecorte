"""Testes automatizados da versão web online (FastAPI + Auth + Banco + Exportação)."""
import io
import json
import os
import sys
import tempfile
import unittest
from unittest import mock
import zipfile
from fastapi.testclient import TestClient
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import atualizador  # noqa: E402
import auth  # noqa: E402
import cortecloud_client  # noqa: E402
import database  # noqa: E402
import web_app  # noqa: E402

XML_TESTE = b"""<?xml version="1.0" encoding="utf-8"?>
<LISTING>
  <CUSTOMERSDATA>
    <DATA ID="NOMECLIENTE" VALUE="Maria Oliveira" />
  </CUSTOMERSDATA>
  <AMBIENTS>
    <AMBIENT DESCRIPTION="Cozinha Planejada">
      <ITEM DESCRIPTION="Mod. Inferior Canto L" STRUCTURE="Y" WIDTH="900" DEPTH="900">
        <ITEM DESCRIPTION="Base Inf" STRUCTURE="N" FAMILY="COZ" WIDTH="860" DEPTH="550" HEIGHT="15" QUANTITY="1" PLATECUTTINGROTATE="NONE">
          <REFERENCES>
            <MATERIAL REFERENCE="Branco Tx" />
            <MODEL REFERENCE="Branco Tx" />
            <BC1 REFERENCE="Fita 0.45mm Branco" />
          </REFERENCES>
        </ITEM>
        <ITEM DESCRIPTION="Fundo Mod Inf" STRUCTURE="N" FAMILY="COZ" WIDTH="870" DEPTH="700" HEIGHT="6" QUANTITY="1" PLATECUTTINGROTATE="NONE">
          <REFERENCES>
            <MATERIAL REFERENCE="Branco Tx" />
            <MODEL REFERENCE="Branco Tx" />
          </REFERENCES>
        </ITEM>
      </ITEM>
      <ITEM DESCRIPTION="Gaveteiro" STRUCTURE="Y" WIDTH="600" DEPTH="500">
        <ITEM DESCRIPTION="Contra Frente" STRUCTURE="N" FAMILY="COZ" WIDTH="540" DEPTH="120" HEIGHT="15" QUANTITY="2" PLATECUTTINGROTATE="NONE">
          <REFERENCES>
            <MATERIAL REFERENCE="Branco Tx" />
            <MODEL REFERENCE="Branco Tx" />
          </REFERENCES>
        </ITEM>
      </ITEM>
    </AMBIENT>
  </AMBIENTS>
</LISTING>
"""


class TestWebAppOnline(unittest.TestCase):

  def setUp(self):
    self._tmpdir = tempfile.TemporaryDirectory()
    db_path = os.path.join(self._tmpdir.name, "test_online.db")
    self._engine, self._session_local = database.criar_engine_e_sessao(
        f"sqlite:///{db_path}"
    )
    database.init_db(self._engine)
    db = self._session_local()
    try:
      auth.garantir_admin_inicial(db)
    finally:
      db.close()

    def _override_get_db():
      s = self._session_local()
      try:
        yield s
      finally:
        s.close()

    web_app.app.dependency_overrides[database.get_db] = _override_get_db
    self.client = TestClient(web_app.app)

  def tearDown(self):
    self.client.close()
    web_app.app.dependency_overrides.clear()
    self._engine.dispose()
    self._tmpdir.cleanup()

  def _login(self, username="admin", password="admin123"):
    return self.client.post(
        "/api/auth/login", json={"username": username, "password": password}
    )

  def test_rotas_protegidas_exigem_login(self):
    self.assertEqual(self.client.get("/health").status_code, 200)
    self.assertEqual(self.client.get("/api/historico").status_code, 401)
    self.assertEqual(self.client.get("/api/auth/me").status_code, 401)
    self.assertEqual(self.client.get("/api/admin/users").status_code, 401)

  def test_cadastro_aprovacao_empresa_equipe_e_isolamento(self):
    # 1. Empresa A faz auto-cadastro -> login é o e-mail, entra como pendente
    reg_a = self.client.post(
        "/api/auth/register",
        json={
            "empresa_nome": "Marcenaria Alfa",
            "cnpj": "11.111.111/0001-11",
            "email_contato": "carlos@alfa.com.br",
            "telefone": "(11) 99999-0001",
            "nome_responsavel": "Carlos Alfa",
            "password": "senha1234",
        },
    )
    self.assertEqual(reg_a.status_code, 201)
    emp_a_id = reg_a.json()["empresa"]["id"]
    self.assertEqual(reg_a.json()["empresa"]["status"], "pendente")

    # Senha com menos de 8 caracteres deve ser rejeitada (422)
    reg_curta = self.client.post(
        "/api/auth/register",
        json={
            "empresa_nome": "Teste Curta",
            "email_contato": "curta@teste.com",
            "nome_responsavel": "Teste",
            "password": "1234567",
        },
    )
    self.assertEqual(reg_curta.status_code, 422)

    # Tentativa de login antes da aprovação deve falhar (403)
    self.assertEqual(self._login("carlos@alfa.com.br", "senha1234").status_code, 403)

    # 2. Superadmin vê empresa pendente e aprova
    self.assertEqual(self._login("admin", "admin123").status_code, 200)
    lista_emp = self.client.get("/api/admin/empresas").json()
    self.assertEqual(lista_emp["pendentes"], 1)
    self.assertEqual(
        self.client.patch(
            f"/api/admin/empresas/{emp_a_id}", json={"status": "aprovada"}
        ).status_code,
        200,
    )
    self.client.post("/api/auth/logout")

    # 3. Gestor da Empresa A agora loga com o e-mail e cria colaborador na própria empresa
    login_a = self._login("carlos@alfa.com.br", "senha1234")
    self.assertEqual(login_a.status_code, 200)
    self.assertTrue(login_a.json()["usuario"]["is_empresa_admin"])
    self.assertEqual(self.client.get("/api/admin/empresas").status_code, 403)

    cria_colab = self.client.post(
        "/api/empresa/users",
        json={
            "username": "joao@alfa.com.br",
            "nome": "João Colaborador",
            "password": "segredo123",
            "is_admin": False,
        },
    )
    self.assertEqual(cria_colab.status_code, 201)
    colab_id = cria_colab.json()["usuario"]["id"]
    self.assertEqual(cria_colab.json()["usuario"]["empresa_id"], emp_a_id)

    # Colaborador loga, não pode gerir usuários, mas exporta projeto para a Empresa A
    self.client.post("/api/auth/logout")
    self.assertEqual(self._login("joao@alfa.com.br", "segredo123").status_code, 200)
    self.assertEqual(self.client.get("/api/empresa/users").status_code, 403)

    proc = self.client.post(
        "/api/xml/processar",
        files={"arquivo": ("cozinha.xml", XML_TESTE, "application/xml")},
        data={"cliente": "Cliente Alfa", "ambiente": "Cozinha", "fornecedor": "Teletintas"},
    ).json()
    exp = self.client.post(
        "/api/exportar",
        json={
            "cliente": "Cliente Alfa",
            "ambiente": "Cozinha",
            "nome_xml": "cozinha.xml",
            "fornecedores": ["Teletintas"],
            "colunas": proc["colunas"],
            "linhas": [l["valores"] for l in proc["linhas"]],
        },
    )
    self.assertEqual(exp.status_code, 200)
    proj_alfa_id = self.client.get("/api/historico").json()["projetos"][0]["id"]
    self.client.post("/api/auth/logout")

    # 4. Empresa B se cadastra e é aprovada -> NÃO pode ver nada da Empresa A
    reg_b = self.client.post(
        "/api/auth/register",
        json={
            "empresa_nome": "Marcenaria Beta",
            "email_contato": "maria@beta.com.br",
            "nome_responsavel": "Maria Beta",
            "password": "senha1234",
        },
    )
    emp_b_id = reg_b.json()["empresa"]["id"]
    self._login("admin", "admin123")
    self.client.patch(f"/api/admin/empresas/{emp_b_id}", json={"status": "aprovada"})
    self.client.post("/api/auth/logout")

    self.assertEqual(self._login("maria@beta.com.br", "senha1234").status_code, 200)
    # Histórico da Empresa B deve vir vazio (isolado da Empresa A, mesmo passando empresa_id)
    self.assertEqual(len(self.client.get("/api/historico").json()["projetos"]), 0)
    self.assertEqual(
        len(self.client.get(f"/api/historico?empresa_id={emp_a_id}").json()["projetos"]),
        0,
    )
    # Tentativa de baixar ou excluir projeto da Empresa A -> 403
    self.assertEqual(
        self.client.get(f"/api/historico/{proj_alfa_id}/download").status_code, 403
    )
    self.assertEqual(
        self.client.delete(f"/api/historico/{proj_alfa_id}").status_code, 403
    )
    # Tentativa de mexer em usuário da Empresa A -> 403
    self.assertEqual(
        self.client.patch(f"/api/empresa/users/{colab_id}", json={"ativo": False}).status_code,
        403,
    )
    self.client.post("/api/auth/logout")

    # 5. Superadmin consegue filtrar histórico por empresa e suspender Empresa A
    self._login("admin", "admin123")
    hist_emp_a = self.client.get(f"/api/historico?empresa_id={emp_a_id}").json()["projetos"]
    self.assertEqual(len(hist_emp_a), 1)
    self.assertEqual(hist_emp_a[0]["empresa_nome"], "Marcenaria Alfa")
    hist_emp_b = self.client.get(f"/api/historico?empresa_id={emp_b_id}").json()["projetos"]
    self.assertEqual(len(hist_emp_b), 0)

    self.client.patch(f"/api/admin/empresas/{emp_a_id}", json={"status": "suspensa"})
    self.client.post("/api/auth/logout")
    self.assertEqual(self._login("carlos@alfa.com.br", "senha1234").status_code, 403)

  def test_fluxo_completo_xml_canto_l_exportacao_e_historico(self):
    self.assertEqual(self._login().status_code, 200)

    # 1. Analisar XML -> detecta cliente, ambiente e Canto L
    resp_analise = self.client.post(
        "/api/xml/analisar",
        files={"arquivo": ("cozinha.xml", XML_TESTE, "application/xml")},
    )
    self.assertEqual(resp_analise.status_code, 200)
    info = resp_analise.json()
    self.assertEqual(info["cliente"], "Maria Oliveira")
    self.assertEqual(info["ambiente"], "Cozinha Planejada")
    self.assertEqual(len(info["modulos_canto_l"]), 1)
    self.assertEqual(info["modulos_canto_l"][0]["nome"], "Mod. Inferior Canto L")

    # 2. Processar XML com margem +50mm no Canto L
    resp_proc = self.client.post(
        "/api/xml/processar",
        files={"arquivo": ("cozinha.xml", XML_TESTE, "application/xml")},
        data={
            "cliente": "Maria Oliveira",
            "ambiente": "Cozinha Planejada",
            "fornecedor": "Teletintas",
            "agrupar": "false",
            "modulos_terceirizados": json.dumps({"Mod. Inferior Canto L": 50}),
        },
    )
    self.assertEqual(resp_proc.status_code, 200)
    dados = resp_proc.json()
    self.assertEqual(len(dados["linhas"]), 3)

    # Base do Canto L deve ter +50mm (860 -> 910, 550 -> 600)
    linha_base = next(
        l for l in dados["linhas"] if l["valores"]["Função"] == "Base"
    )
    self.assertEqual(linha_base["valores"]["Comprimento"], 910.0)
    self.assertEqual(linha_base["valores"]["Largura"], 600.0)

    # Contra Frente deve trazer delta_cf = [0.0, -3.0] na menor medida (120)
    linha_cf = next(
        l
        for l in dados["linhas"]
        if l["valores"]["Função"] == "Contra Frente / Contra Fundo de Gaveta"
    )
    self.assertEqual(linha_cf["delta_cf"], [0.0, -3.0])

    # 3. Exportar para 1 fornecedor -> .xlsx válido + salvo no histórico
    resp_exp = self.client.post(
        "/api/exportar",
        json={
            "cliente": dados["cliente"],
            "ambiente": dados["ambiente"],
            "nome_xml": "cozinha.xml",
            "fornecedores": ["Teletintas"],
            "colunas": dados["colunas"],
            "linhas": [l["valores"] for l in dados["linhas"]],
        },
    )
    self.assertEqual(resp_exp.status_code, 200)
    self.assertIn("spreadsheetml", resp_exp.headers["content-type"])
    wb = openpyxl.load_workbook(io.BytesIO(resp_exp.content))
    ws = wb.active
    self.assertEqual(ws.max_row, 4)  # cabeçalho + 3 peças

    # 4. Exportar para 2 fornecedores -> .zip com 2 arquivos .xlsx
    resp_zip = self.client.post(
        "/api/exportar",
        json={
            "cliente": dados["cliente"],
            "ambiente": dados["ambiente"],
            "nome_xml": "cozinha.xml",
            "fornecedores": ["Teletintas", "Madefer"],
            "colunas": dados["colunas"],
            "linhas": [l["valores"] for l in dados["linhas"]],
        },
    )
    self.assertEqual(resp_zip.status_code, 200)
    self.assertIn("zip", resp_zip.headers["content-type"])
    with zipfile.ZipFile(io.BytesIO(resp_zip.content)) as zf:
      self.assertEqual(len(zf.namelist()), 2)

    # 5. Consultar histórico e baixar novamente direto do servidor
    hist = self.client.get("/api/historico").json()["projetos"]
    self.assertEqual(len(hist), 2)
    proj_id = hist[0]["id"]

    dl = self.client.get(f"/api/historico/{proj_id}/download")
    self.assertEqual(dl.status_code, 200)
    self.assertGreater(len(dl.content), 100)

    # 5b. Preparar TSV direto para Cortecloud (novo e do histórico)
    cc_novo = self.client.post(
        "/api/cortecloud/preparar",
        json={
            "cliente": dados["cliente"],
            "ambiente": dados["ambiente"],
            "nome_xml": "cozinha.xml",
            "fornecedores": ["Teletintas"],
            "colunas": dados["colunas"],
            "linhas": [l["valores"] for l in dados["linhas"]],
        },
    )
    self.assertEqual(cc_novo.status_code, 200)
    self.assertEqual(len(cc_novo.json()["tsv"].splitlines()), 3)
    self.assertIn("\t", cc_novo.json()["tsv"])

    cc_hist = self.client.get(f"/api/historico/{proj_id}/cortecloud")
    self.assertEqual(cc_hist.status_code, 200)
    self.assertEqual(len(cc_hist.json()["tsv"].splitlines()), 3)

    # 6. Excluir do histórico
    self.assertEqual(
        self.client.delete(f"/api/historico/{proj_id}").status_code, 200
    )
    self.assertEqual(len(self.client.get("/api/historico").json()["projetos"]), 2)

  def test_obter_url_online_remota_usa_manifesto_e_fallback(self):
    manifesto = json.dumps({
        "versao": "2.0.0",
        "url_online": "https://meu-conversor.exemplo.com",
    }).encode("utf-8")

    fake_resp = mock.MagicMock()
    fake_resp.read.return_value = manifesto
    fake_resp.__enter__.return_value = fake_resp

    with mock.patch("atualizador.urllib.request.urlopen", return_value=fake_resp):
      self.assertEqual(
          atualizador.obter_url_online_remota(),
          "https://meu-conversor.exemplo.com",
      )

    with mock.patch(
        "atualizador.urllib.request.urlopen", side_effect=OSError("sem rede")
    ):
      self.assertTrue(atualizador.obter_url_online_remota().startswith("https://"))

  def test_cortecloud_hmac_vetores_oficiais_e_envio_direto_e_json(self):
    # Vetores oficiais da documentação Serrabits / Cortecloud (sb_sk_exemplo)
    sig_get = cortecloud_client.calcular_assinatura_hmac(
        secret_key="sb_sk_exemplo",
        method="GET",
        path="/materials/boards",
        query_pairs=[("limit", "10")],
        host="api.example.com",
        body=b"",
    )
    self.assertEqual(
        sig_get,
        "e2a240cea084ff4950cc78e1d48d6da563aae9f7935a8dfaa28c3672598ef344",
    )

    sig_post = cortecloud_client.calcular_assinatura_hmac(
        secret_key="sb_sk_exemplo",
        method="POST",
        path="/services/123/production",
        query_pairs=[],
        host="api.example.com",
        body=b'{"sellerEmail":"vendedor@example.com"}',
    )
    self.assertEqual(
        sig_post,
        "8ac32656f8233168640afaff2f7c6213e42dd0fb9cdbd3f81b2ae666cab94e2b",
    )

    # Configura Cortecloud e testa envio direto + JSON oficial
    self.assertEqual(self._login("admin", "admin123").status_code, 200)
    put_cfg = self.client.put(
        "/api/cortecloud/config",
        json={
            "ambiente": "homologacao",
            "api_key": "sb_ak_teste",
            "secret_key": "sb_sk_exemplo",
            "company_internal_code": "CENTRAL-1",
            "production_internal_code": "LINHA-1",
            "default_carpenter_email": "marceneiro@example.com",
            "default_carpenter_name": "Fulano Marceneiro",
            "default_carpenter_code": "CLI-9",
            "mapa_materiais": {
                "Branco Tx 15mm": "MDF15BR",
                "Fita 0.45mm Branco": "FT04BR",
            },
        },
    )
    self.assertEqual(put_cfg.status_code, 200)
    cfg_resp = self.client.get("/api/cortecloud/config").json()["config"]
    self.assertTrue(cfg_resp["configurado"])
    self.assertTrue(cfg_resp["tem_secret_key"])
    self.assertNotIn("secret_key", cfg_resp)

    colunas = [
        "Quantidade", "Comprimento", "Largura", "Função",
        "Fita C1", "Fita C2", "Fita L1", "Fita L2",
        "Material", "Complemento", "Girar",
    ]
    linhas = [{
        "Quantidade": 2,
        "Comprimento": 800,
        "Largura": 500,
        "Função": "Base",
        "Fita C1": "Fita 0.45mm Branco",
        "Fita C2": "",
        "Fita L1": "",
        "Fita L2": "",
        "Material": "Branco Tx 15mm",
        "Complemento": "Balcão A",
        "Girar": "NÃO",
    }]

    # Envio direto via POST /services (mockando a chamada HTTP externa)
    with mock.patch(
        "web_app.criar_servico_cortecloud", return_value=(202, {"id": 98765})
    ) as mock_criar:
      envio = self.client.post(
          "/api/cortecloud/enviar-servico",
          json={
              "cliente": "Ana",
              "ambiente": "Cozinha",
              "nome_xml": "cozinha.xml",
              "colunas": colunas,
              "linhas": linhas,
              "service_internal_code": "PED-123",
          },
      )
    self.assertEqual(envio.status_code, 200)
    self.assertEqual(envio.json()["cortecloud_service_id"], 98765)
    payload_enviado = mock_criar.call_args.kwargs["payload"]
    self.assertEqual(payload_enviado["parts"][0]["material"], {"internalCode": "MDF15BR"})
    self.assertEqual(payload_enviado["parts"][0]["c1"], {"internalCode": "FT04BR"})
    self.assertIsNone(payload_enviado["parts"][0]["c2"])

    # Exportação de arquivo JSON oficial de importação do Cortecloud
    exp_json = self.client.post(
        "/api/cortecloud/exportar-json",
        json={
            "cliente": "Ana",
            "ambiente": "Cozinha",
            "nome_xml": "cozinha.xml",
            "fornecedores": ["Cortecloud JSON"],
            "colunas": colunas,
            "linhas": linhas,
        },
    )
    self.assertEqual(exp_json.status_code, 200)
    body_json = exp_json.json()
    self.assertEqual(len(body_json["parts"]), 1)
    self.assertEqual(body_json["parts"][0]["material"], "Branco Tx 15mm")
    self.assertEqual(body_json["parts"][0]["c1"], "Fita 0.45mm Branco")
    self.assertIsNone(body_json["parts"][0]["machining"])


if __name__ == "__main__":
  unittest.main()
