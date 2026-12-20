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

  def test_login_admin_e_gerenciamento_de_usuarios(self):
    resp = self._login("admin", "senha_errada")
    self.assertEqual(resp.status_code, 401)

    resp = self._login("admin", "admin123")
    self.assertEqual(resp.status_code, 200)
    self.assertTrue(resp.json()["usuario"]["is_admin"])

    # Admin cria usuário comum
    cria = self.client.post(
        "/api/admin/users",
        json={
            "username": "joao",
            "nome": "João Marceneiro",
            "password": "segredo123",
            "is_admin": False,
        },
    )
    self.assertEqual(cria.status_code, 201)
    joao_id = cria.json()["usuario"]["id"]

    # Desativa usuário e garante bloqueio no login
    patch = self.client.patch(f"/api/admin/users/{joao_id}", json={"ativo": False})
    self.assertEqual(patch.status_code, 200)

    self.client.post("/api/auth/logout")
    resp_joao = self._login("joao", "segredo123")
    self.assertEqual(resp_joao.status_code, 403)

    # Reativa como admin e loga como joao
    self._login("admin", "admin123")
    self.client.patch(f"/api/admin/users/{joao_id}", json={"ativo": True})
    self.client.post("/api/auth/logout")
    resp_joao = self._login("joao", "segredo123")
    self.assertEqual(resp_joao.status_code, 200)
    # Usuário comum não acessa painel admin
    self.assertEqual(self.client.get("/api/admin/users").status_code, 403)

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

    # 6. Excluir do histórico
    self.assertEqual(
        self.client.delete(f"/api/historico/{proj_id}").status_code, 200
    )
    self.assertEqual(len(self.client.get("/api/historico").json()["projetos"]), 1)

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


if __name__ == "__main__":
  unittest.main()
