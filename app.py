"""Ponto de entrada do executável legado (app.exe) — Migração para Versão Online.

A partir da v2.0.0 o sistema não funciona mais offline pelo `app.exe`.
Esta última versão do executável é entregue via auto-updater para bloquear o
uso offline e direcionar o usuário diretamente para o sistema web online.

O servidor web principal fica em `web_app.py` (FastAPI).
"""
import datetime
import json
import os
import threading
from tkinter import messagebox
import urllib.request
import webbrowser
import customtkinter as ctk

from atualizador import (  # noqa: F401
    _versao_para_tupla,
    aplicar_atualizacao_e_reiniciar,
    baixar_atualizacao,
    carregar_config,
    limpar_residuos_atualizacao,
    obter_caminho_base,
    obter_url_online_remota,
    salvar_config,
    verificar_nova_versao,
)
from constantes import (  # noqa: F401
    _PADRAO_ESPESSURA_MM,
    _PADRAO_MODULO_CANTO_L,
    _TOKENS_ARMARIO_BASE_CHAPEU,
    _TOKENS_BALCAO_INFERIOR,
    AJUSTE_CONTRA_FRENTE_ALTURA_DELTA,
    AJUSTE_FUNDO_8MM_DELTA,
    AVANCO_PADRAO_TOTAL_MM,
    COR_BORDA_INPUT,
    COR_FOCO_INPUT,
    COR_FUNDO_INPUT,
    COR_TEXTO_SECUNDARIO,
    COR_TITULO,
    COR_VERDE_PRIMARIO,
    COR_VERDE_PRIMARIO_HOVER,
    DICAS_COLUNAS,
    FAMILIAS_IGNORADAS,
    FORNECEDORES_DISPONIVEIS,
    FORNECEDORES_FORMATO_PADRAO,
    FORNECEDORES_FORMATO_TMK,
    FUNCAO_CONTRA_FRENTE_FUNDO,
    FUNCAO_FUNDO,
    FUNCOES_AFETADAS_TERCEIRIZACAO,
    LIMITE_MAX_COMPRIMENTO,
    LIMITE_MAX_LARGURA,
    OPCOES_MARGEM_TERCEIRIZACAO_MM,
    URL_SISTEMA_ONLINE,
    URL_VERSAO_REMOTA,
    VERSAO_ATUAL,
)
from regras_marcenaria import (  # noqa: F401
    _eh_espessura_6mm_texto,
    _eh_item_gaveta_xml,
    _encontrar_item_ancestral,
    _normalizar_texto,
    _tokens_normalizados,
    aplicar_ajustes_medidas_df,
    calcular_delta_contra_frente,
    calcular_delta_fundo_xml,
    calcular_deltas_ajuste_df,
    deve_ignorar_item,
    eh_fundo_6mm,
    eh_modulo_canto_l,
    escolher_eixo_largura_fundo,
    extrair_cliente_ambiente_xml,
    extrair_espessura_fita,
    extrair_fabricantes_do_xml,
    extrair_modulo_pai,
    extrair_referencias,
    extrair_servicos_adicionais,
    formatar_material_com_espessura,
    formatar_medida_mm,
    listar_modulos_canto_l,
    mapear_contexto_modulos_xml,
    renomear_funcao,
)

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class ConversorXmlExcelApp(ctk.CTk):
  """Janela de descontinuação do modo offline: redireciona para o sistema online."""

  def __init__(self):
    super().__init__()
    limpar_residuos_atualizacao()

    self.url_online = os.getenv("URL_SISTEMA_ONLINE", URL_SISTEMA_ONLINE)
    self.title("Conversor XML Promob — Agora 100% Online")
    self.geometry("560x390")
    self.resizable(False, False)

    card = ctk.CTkFrame(self, corner_radius=12)
    card.pack(fill="both", expand=True, padx=24, pady=24)

    ctk.CTkLabel(
        card,
        text="🌐 O sistema agora funciona somente online",
        font=ctk.CTkFont(size=20, weight="bold"),
        text_color=COR_TITULO,
    ).pack(pady=(24, 10), padx=20)

    ctk.CTkLabel(
        card,
        text=(
            "A versão offline (app.exe) foi descontinuada.\n\n"
            "Para converter arquivos XML e acessar seu histórico de projetos,\n"
            "utilize a nova versão web diretamente no navegador com seu login e senha."
        ),
        font=ctk.CTkFont(size=13),
        text_color=COR_TEXTO_SECUNDARIO,
        justify="center",
    ).pack(pady=(0, 16), padx=20)

    self.ent_url = ctk.CTkEntry(
        card,
        height=36,
        justify="center",
        font=ctk.CTkFont(size=13, weight="bold"),
    )
    self.ent_url.pack(fill="x", padx=28, pady=(0, 18))
    self._atualizar_campo_url(self.url_online)

    ctk.CTkButton(
        card,
        text="🌐 Abrir Sistema Online no Navegador",
        height=44,
        font=ctk.CTkFont(size=14, weight="bold"),
        fg_color=COR_VERDE_PRIMARIO,
        hover_color=COR_VERDE_PRIMARIO_HOVER,
        command=self.abrir_sistema_online,
    ).pack(fill="x", padx=28, pady=(0, 10))

    botoes_sec = ctk.CTkFrame(card, fg_color="transparent")
    botoes_sec.pack(fill="x", padx=28, pady=(0, 14))

    ctk.CTkButton(
        botoes_sec,
        text="📋 Copiar Link",
        height=34,
        fg_color="transparent",
        border_width=1,
        border_color=COR_BORDA_INPUT,
        text_color=COR_TEXTO_SECUNDARIO,
        hover_color="#333333",
        command=self.copiar_link,
    ).pack(side="left", expand=True, fill="x", padx=(0, 6))

    ctk.CTkButton(
        botoes_sec,
        text="Fechar",
        height=34,
        fg_color="transparent",
        border_width=1,
        border_color=COR_BORDA_INPUT,
        text_color=COR_TEXTO_SECUNDARIO,
        hover_color="#333333",
        command=self.destroy,
    ).pack(side="left", expand=True, fill="x", padx=(6, 0))

    ctk.CTkLabel(
        card,
        text=f"Desenvolvido por Ariane Prado · v{VERSAO_ATUAL}",
        font=ctk.CTkFont(size=11),
        text_color=COR_TEXTO_SECUNDARIO,
    ).pack(side="bottom", pady=(0, 10))

    # Busca link atualizado no versao.json em segundo plano
    threading.Thread(target=self._sincronizar_url_remota, daemon=True).start()

  def _atualizar_campo_url(self, url: str):
    self.url_online = url
    self.ent_url.configure(state="normal")
    self.ent_url.delete(0, "end")
    self.ent_url.insert(0, url)
    self.ent_url.configure(state="readonly")

  def _sincronizar_url_remota(self):
    url = obter_url_online_remota()
    if url and url != self.url_online:
      self.after(0, lambda: self._atualizar_campo_url(url))

  def abrir_sistema_online(self):
    webbrowser.open(self.url_online)

  def copiar_link(self):
    self.clipboard_clear()
    self.clipboard_append(self.url_online)
    messagebox.showinfo(
        "Link copiado",
        f"Endereço copiado para a área de transferência:\n\n{self.url_online}",
    )

  # --- Helpers legados mantidos para compatibilidade de testes unitários ---

  @staticmethod
  def _normalizar_caminho_historico(caminho: str) -> str:
    if not caminho:
      return ""
    return os.path.normcase(os.path.normpath(str(caminho)))

  @classmethod
  def _chave_item_historico(cls, item: dict) -> tuple[str, str]:
    return (
        cls._normalizar_caminho_historico(item.get("caminho_xml", "")),
        cls._normalizar_caminho_historico(item.get("caminho_excel", "")),
    )

  @staticmethod
  def _timestamp_item_historico(item: dict) -> float:
    data_str = item.get("data_hora", "")
    if data_str:
      try:
        dt = datetime.datetime.strptime(data_str, "%d/%m/%Y %H:%M")
        return dt.timestamp()
      except ValueError:
        pass
    return 0.0

  def _caminhos_arquivos_historico(self) -> list[str]:
    caminhos = []
    for attr in ("arquivo_historico", "arquivo_historico_usuario"):
      caminho = getattr(self, attr, None)
      if caminho:
        norm = self._normalizar_caminho_historico(os.path.abspath(caminho))
        if all(
            self._normalizar_caminho_historico(os.path.abspath(c)) != norm
            for c in caminhos
        ):
          caminhos.append(caminho)
    return caminhos

  def carregar_historico(self):
    itens_por_chave = {}
    ordem_insercao = []
    for caminho in self._caminhos_arquivos_historico():
      if not os.path.exists(caminho):
        continue
      try:
        with open(caminho, "r", encoding="utf-8") as f:
          dados = json.load(f)
        if not isinstance(dados, list):
          continue
      except Exception:
        continue

      for item in dados:
        if not isinstance(item, dict):
          continue
        chave = self._chave_item_historico(item)
        if chave not in itens_por_chave:
          itens_por_chave[chave] = item
          ordem_insercao.append(chave)
        else:
          if self._timestamp_item_historico(item) > self._timestamp_item_historico(
              itens_por_chave[chave]
          ):
            itens_por_chave[chave] = item

    chaves_ordenadas = sorted(
        range(len(ordem_insercao)),
        key=lambda i: (
            -self._timestamp_item_historico(itens_por_chave[ordem_insercao[i]]),
            i,
        ),
    )
    return [itens_por_chave[ordem_insercao[i]] for i in chaves_ordenadas][:50]

  def salvar_historico(self):
    dados = self.historico[:50]
    for caminho in self._caminhos_arquivos_historico():
      try:
        with open(caminho, "w", encoding="utf-8") as f:
          json.dump(dados, f, ensure_ascii=False, indent=2)
      except Exception as e:
        print(f"Erro ao salvar histórico em {caminho}: {e}")

  def adicionar_ao_historico(self, caminho_xml, caminho_excel, fornecedor):
    self.historico = self.carregar_historico()
    novo_registro = {
        "nome_xml": os.path.basename(caminho_xml),
        "caminho_xml": caminho_xml,
        "caminho_excel": caminho_excel,
        "cliente": self.cliente_nome,
        "ambiente": self.ambiente_nome,
        "fornecedor": fornecedor,
        "data_hora": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
    }
    chave_nova = self._chave_item_historico(novo_registro)
    self.historico = [
        item
        for item in self.historico
        if self._chave_item_historico(item) != chave_nova
    ]
    self.historico.insert(0, novo_registro)
    self.historico = self.historico[:50]
    self.salvar_historico()

    if hasattr(self, "frames") and "TelaInicio" in self.frames:
      self.frames["TelaInicio"].atualizar_interface_historico()


if __name__ == "__main__":
  app = ConversorXmlExcelApp()
  app.mainloop()
