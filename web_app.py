"""Servidor Web FastAPI do Conversor XML Promob / Start KNR (Versão 100% Online)."""
from contextlib import asynccontextmanager
import io
import json
import os
from urllib.parse import quote
from fastapi import Depends, FastAPI, File, Form, HTTPException, Response, UploadFile, status
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from sqlalchemy.orm import Session

from auth import (
    definir_cookie_sessao,
    garantir_admin_inicial,
    get_current_user,
    hash_password,
    limpar_cookie_sessao,
    require_admin,
    verify_password,
)
from constantes import (
    FORNECEDORES_DISPONIVEIS,
    LIMITE_MAX_COMPRIMENTO,
    LIMITE_MAX_LARGURA,
    OPCOES_MARGEM_TERCEIRIZACAO_MM,
    VERSAO_ATUAL,
)
from conversor_core import (
    analisar_xml_bytes,
    calcular_total_pecas,
    gerar_pacote_exportacao,
    processar_xml_bytes,
)
from database import ProjetoHistorico, SessionLocal, User, get_db, init_db

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")


@asynccontextmanager
async def lifespan(_app: FastAPI):
  init_db()
  db = SessionLocal()
  try:
    garantir_admin_inicial(db)
  finally:
    db.close()
  yield


app = FastAPI(
    title="Conversor XML Promob / Start KNR — Online",
    version=VERSAO_ATUAL,
    lifespan=lifespan,
)

if os.path.isdir(STATIC_DIR):
  app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


# --- Schemas Pydantic -----------------------------------------------------


class LoginRequest(BaseModel):
  username: str = Field(..., min_length=1, max_length=80)
  password: str = Field(..., min_length=1, max_length=200)


class ChangePasswordRequest(BaseModel):
  senha_atual: str = Field(..., min_length=1)
  nova_senha: str = Field(..., min_length=4, max_length=200)


class CreateUserRequest(BaseModel):
  username: str = Field(..., min_length=2, max_length=80)
  nome: str = Field(..., min_length=2, max_length=120)
  password: str = Field(..., min_length=4, max_length=200)
  is_admin: bool = False


class UpdateUserRequest(BaseModel):
  nome: str | None = None
  password: str | None = None
  is_admin: bool | None = None
  ativo: bool | None = None


class ExportarRequest(BaseModel):
  cliente: str = Field(..., min_length=1)
  ambiente: str = Field(..., min_length=1)
  nome_xml: str = "projeto.xml"
  fornecedores: list[str] = Field(..., min_length=1)
  colunas: list[str] = Field(..., min_length=1)
  linhas: list[dict] = Field(..., min_length=1)


def _serializar_usuario(user: User) -> dict:
  return {
      "id": user.id,
      "username": user.username,
      "nome": user.nome,
      "is_admin": bool(user.is_admin),
      "ativo": bool(user.ativo),
      "created_at": user.created_at.isoformat() if user.created_at else None,
  }


def _serializar_projeto(proj: ProjetoHistorico) -> dict:
  try:
    fornecedores = json.loads(proj.fornecedores_json)
  except Exception:
    fornecedores = [proj.fornecedores_json]
  return {
      "id": proj.id,
      "user_id": proj.user_id,
      "usuario_nome": proj.usuario.nome if proj.usuario else "",
      "usuario_username": proj.usuario.username if proj.usuario else "",
      "nome_xml": proj.nome_xml,
      "cliente": proj.cliente,
      "ambiente": proj.ambiente,
      "fornecedores": fornecedores,
      "total_linhas": proj.total_linhas,
      "total_pecas": proj.total_pecas,
      "created_at": proj.created_at.isoformat() if proj.created_at else None,
  }


def _streaming_download(data: bytes, filename: str, media_type: str) -> StreamingResponse:
  ascii_name = filename.encode("ascii", "ignore").decode("ascii") or "plano_de_corte.xlsx"
  utf8_name = quote(filename)
  headers = {
      "Content-Disposition": (
          f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{utf8_name}"
      ),
      "X-Filename": utf8_name,
  }
  return StreamingResponse(io.BytesIO(data), media_type=media_type, headers=headers)


# --- Rotas Públicas e Frontend --------------------------------------------


@app.get("/health")
def health():
  return {"status": "ok", "versao": VERSAO_ATUAL}


@app.get("/")
def index():
  index_path = os.path.join(STATIC_DIR, "index.html")
  if not os.path.exists(index_path):
    raise HTTPException(status_code=404, detail="Interface web não encontrada.")
  return FileResponse(index_path)


@app.get("/api/meta")
def obter_meta():
  return {
      "versao": VERSAO_ATUAL,
      "fornecedores": FORNECEDORES_DISPONIVEIS,
      "opcoes_margem_canto_l": OPCOES_MARGEM_TERCEIRIZACAO_MM,
      "limites": {
          "comprimento": LIMITE_MAX_COMPRIMENTO,
          "largura": LIMITE_MAX_LARGURA,
      },
  }


# --- Autenticação ---------------------------------------------------------


@app.post("/api/auth/login")
def login(payload: LoginRequest, response: Response, db: Session = Depends(get_db)):
  username = payload.username.strip().lower()
  user = db.query(User).filter(User.username == username).first()
  if not user or not verify_password(payload.password, user.password_hash):
    raise HTTPException(
        status_code=status.HTTP_401_UNAUTHORIZED,
        detail="Usuário ou senha incorretos.",
    )
  if not user.ativo:
    raise HTTPException(
        status_code=status.HTTP_403_FORBIDDEN,
        detail="Esta conta está desativada. Fale com o administrador.",
    )
  definir_cookie_sessao(response, user.id)
  return {"usuario": _serializar_usuario(user)}


@app.post("/api/auth/logout")
def logout(response: Response):
  limpar_cookie_sessao(response)
  return {"ok": True}


@app.get("/api/auth/me")
def me(user: User = Depends(get_current_user)):
  return {"usuario": _serializar_usuario(user)}


@app.post("/api/auth/change-password")
def alterar_senha(
    payload: ChangePasswordRequest,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  if not verify_password(payload.senha_atual, user.password_hash):
    raise HTTPException(
        status_code=status.HTTP_400_BAD_REQUEST,
        detail="Senha atual incorreta.",
    )
  user.password_hash = hash_password(payload.nova_senha)
  db.commit()
  return {"ok": True}


# --- Administração de Usuários --------------------------------------------


@app.get("/api/admin/users")
def listar_usuarios(
    _admin: User = Depends(require_admin), db: Session = Depends(get_db)
):
  users = db.query(User).order_by(User.id.asc()).all()
  return {"usuarios": [_serializar_usuario(u) for u in users]}


@app.post("/api/admin/users", status_code=status.HTTP_201_CREATED)
def criar_usuario(
    payload: CreateUserRequest,
    _admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
  username = payload.username.strip().lower()
  if db.query(User).filter(User.username == username).first():
    raise HTTPException(
        status_code=status.HTTP_409_CONFLICT,
        detail=f"Já existe um usuário com login '{username}'.",
    )
  novo = User(
      username=username,
      nome=payload.nome.strip(),
      password_hash=hash_password(payload.password),
      is_admin=payload.is_admin,
      ativo=True,
  )
  db.add(novo)
  db.commit()
  db.refresh(novo)
  return {"usuario": _serializar_usuario(novo)}


@app.patch("/api/admin/users/{user_id}")
def atualizar_usuario(
    user_id: int,
    payload: UpdateUserRequest,
    admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
  alvo = db.query(User).filter(User.id == user_id).first()
  if not alvo:
    raise HTTPException(status_code=404, detail="Usuário não encontrado.")
  if alvo.id == admin.id and payload.ativo is False:
    raise HTTPException(
        status_code=400, detail="Você não pode desativar sua própria conta."
    )
  if payload.nome is not None and payload.nome.strip():
    alvo.nome = payload.nome.strip()
  if payload.password is not None and payload.password.strip():
    alvo.password_hash = hash_password(payload.password.strip())
  if payload.is_admin is not None:
    if alvo.id == admin.id and not payload.is_admin:
      raise HTTPException(
          status_code=400, detail="Você não pode remover seu próprio perfil de admin."
      )
    alvo.is_admin = payload.is_admin
  if payload.ativo is not None:
    alvo.ativo = payload.ativo
  db.commit()
  db.refresh(alvo)
  return {"usuario": _serializar_usuario(alvo)}


@app.delete("/api/admin/users/{user_id}")
def excluir_usuario(
    user_id: int,
    admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
  if user_id == admin.id:
    raise HTTPException(
        status_code=400, detail="Você não pode excluir sua própria conta."
    )
  alvo = db.query(User).filter(User.id == user_id).first()
  if not alvo:
    raise HTTPException(status_code=404, detail="Usuário não encontrado.")
  db.delete(alvo)
  db.commit()
  return {"ok": True}


# --- Conversão XML & Exportação -------------------------------------------


@app.post("/api/xml/analisar")
async def analisar_xml(
    arquivo: UploadFile = File(...),
    _user: User = Depends(get_current_user),
):
  xml_bytes = await arquivo.read()
  try:
    info = analisar_xml_bytes(xml_bytes)
  except ValueError as exc:
    raise HTTPException(status_code=400, detail=str(exc)) from exc
  info["nome_xml"] = arquivo.filename or "projeto.xml"
  return info


@app.post("/api/xml/processar")
async def processar_xml(
    arquivo: UploadFile = File(...),
    cliente: str = Form(""),
    ambiente: str = Form(""),
    fornecedor: str = Form("Teletintas"),
    agrupar: bool = Form(False),
    modulos_terceirizados: str = Form("{}"),
    _user: User = Depends(get_current_user),
):
  xml_bytes = await arquivo.read()
  try:
    mod_dict = json.loads(modulos_terceirizados) if modulos_terceirizados else {}
    if not isinstance(mod_dict, dict):
      mod_dict = {}
  except json.JSONDecodeError:
    mod_dict = {}

  try:
    resultado = processar_xml_bytes(
        xml_bytes=xml_bytes,
        cliente=cliente,
        ambiente=ambiente,
        fornecedor_alvo=fornecedor,
        modulos_terceirizados=mod_dict,
        agrupar=agrupar,
    )
  except ValueError as exc:
    raise HTTPException(status_code=400, detail=str(exc)) from exc

  if not resultado["linhas"]:
    raise HTTPException(
        status_code=422,
        detail="Nenhuma peça válida de MDF foi encontrada no XML selecionado.",
    )

  resultado["nome_xml"] = arquivo.filename or "projeto.xml"
  return resultado


@app.post("/api/exportar")
def exportar_excel(
    payload: ExportarRequest,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  try:
    data, filename, media_type = gerar_pacote_exportacao(
        colunas=payload.colunas,
        linhas_valores=payload.linhas,
        cliente=payload.cliente,
        ambiente=payload.ambiente,
        fornecedores=payload.fornecedores,
    )
  except ValueError as exc:
    raise HTTPException(status_code=400, detail=str(exc)) from exc

  total_pecas = calcular_total_pecas(payload.colunas, payload.linhas)
  projeto = ProjetoHistorico(
      user_id=user.id,
      nome_xml=payload.nome_xml,
      cliente=payload.cliente.strip(),
      ambiente=payload.ambiente.strip(),
      fornecedores_json=json.dumps(payload.fornecedores, ensure_ascii=False),
      total_linhas=len(payload.linhas),
      total_pecas=total_pecas,
      colunas_json=json.dumps(payload.colunas, ensure_ascii=False),
      linhas_json=json.dumps(payload.linhas, ensure_ascii=False),
  )
  db.add(projeto)
  db.commit()

  return _streaming_download(data, filename, media_type)


# --- Histórico no Servidor ------------------------------------------------


@app.get("/api/historico")
def listar_historico(
    escopo: str = "todos",
    busca: str = "",
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  query = db.query(ProjetoHistorico)
  if escopo == "meus":
    query = query.filter(ProjetoHistorico.user_id == user.id)
  if busca.strip():
    termo = f"%{busca.strip()}%"
    query = query.filter(
        ProjetoHistorico.cliente.ilike(termo)
        | ProjetoHistorico.ambiente.ilike(termo)
        | ProjetoHistorico.nome_xml.ilike(termo)
    )
  projetos = query.order_by(ProjetoHistorico.created_at.desc()).limit(100).all()
  return {"projetos": [_serializar_projeto(p) for p in projetos]}


@app.get("/api/historico/{projeto_id}/download")
def baixar_do_historico(
    projeto_id: int,
    _user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  proj = db.query(ProjetoHistorico).filter(ProjetoHistorico.id == projeto_id).first()
  if not proj:
    raise HTTPException(status_code=404, detail="Projeto não encontrado.")
  colunas = json.loads(proj.colunas_json)
  linhas = json.loads(proj.linhas_json)
  fornecedores = json.loads(proj.fornecedores_json)
  data, filename, media_type = gerar_pacote_exportacao(
      colunas=colunas,
      linhas_valores=linhas,
      cliente=proj.cliente,
      ambiente=proj.ambiente,
      fornecedores=fornecedores,
  )
  return _streaming_download(data, filename, media_type)


@app.delete("/api/historico/{projeto_id}")
def excluir_do_historico(
    projeto_id: int,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  proj = db.query(ProjetoHistorico).filter(ProjetoHistorico.id == projeto_id).first()
  if not proj:
    raise HTTPException(status_code=404, detail="Projeto não encontrado.")
  if proj.user_id != user.id and not user.is_admin:
    raise HTTPException(
        status_code=403,
        detail="Você só pode excluir projetos criados por você.",
    )
  db.delete(proj)
  db.commit()
  return {"ok": True}
