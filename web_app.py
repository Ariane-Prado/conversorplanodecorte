"""Servidor Web FastAPI Multi-Empresa do Conversor XML Promob / Start KNR."""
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
    eh_admin_empresa,
    eh_superadmin,
    garantir_admin_inicial,
    get_current_user,
    hash_password,
    limpar_cookie_sessao,
    require_gestor_empresa,
    require_superadmin,
    verificar_status_empresa,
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
    gerar_tsv_cortecloud,
    limpar_nome_arquivo,
    processar_xml_bytes,
)
from cortecloud_client import (
    criar_servico_cortecloud,
    gerar_json_importacao_cortecloud,
    montar_payload_criar_servico,
    testar_conexao_cortecloud,
)
from database import (
    EMPRESA_APROVADA,
    EMPRESA_PENDENTE,
    EMPRESA_REJEITADA,
    EMPRESA_SUSPENSA,
    ROLE_EMPRESA_ADMIN,
    ROLE_SUPERADMIN,
    ROLE_USUARIO,
    CortecloudConfig,
    Empresa,
    ProjetoHistorico,
    SessionLocal,
    User,
    get_db,
    init_db,
)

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
  username: str = Field(..., min_length=1, max_length=160)
  password: str = Field(..., min_length=1, max_length=200)


class RegisterEmpresaRequest(BaseModel):
  empresa_nome: str = Field(..., min_length=2, max_length=160)
  cnpj: str = Field("", max_length=30)
  email_contato: str = Field(..., min_length=5, max_length=160)
  telefone: str = Field("", max_length=40)
  nome_responsavel: str = Field(..., min_length=2, max_length=120)
  username: str = Field("", max_length=160)
  password: str = Field(..., min_length=8, max_length=200)


class ChangePasswordRequest(BaseModel):
  senha_atual: str = Field(..., min_length=1)
  nova_senha: str = Field(..., min_length=8, max_length=200)


class CreateUserRequest(BaseModel):
  username: str = Field(..., min_length=5, max_length=160)
  nome: str = Field(..., min_length=2, max_length=120)
  password: str = Field(..., min_length=8, max_length=200)
  is_admin: bool = False
  role: str | None = None
  empresa_id: int | None = None


class UpdateUserRequest(BaseModel):
  nome: str | None = None
  password: str | None = None
  is_admin: bool | None = None
  role: str | None = None
  ativo: bool | None = None


class UpdateEmpresaRequest(BaseModel):
  status: str | None = None
  nome: str | None = None
  cnpj: str | None = None
  email_contato: str | None = None
  telefone: str | None = None


class ExportarRequest(BaseModel):
  cliente: str = Field(..., min_length=1)
  ambiente: str = Field(..., min_length=1)
  nome_xml: str = "projeto.xml"
  fornecedores: list[str] = Field(..., min_length=1)
  colunas: list[str] = Field(..., min_length=1)
  linhas: list[dict] = Field(..., min_length=1)


class CortecloudConfigRequest(BaseModel):
  ambiente: str = "producao"
  api_key: str = ""
  secret_key: str = ""
  company_internal_code: str = ""
  production_internal_code: str = ""
  default_carpenter_email: str = ""
  default_carpenter_name: str = ""
  default_carpenter_code: str = ""
  mapa_materiais: dict[str, str] = Field(default_factory=dict)


class CortecloudEnviarServicoRequest(BaseModel):
  cliente: str = Field(..., min_length=1)
  ambiente: str = Field(..., min_length=1)
  nome_xml: str = "projeto.xml"
  colunas: list[str] = Field(..., min_length=1)
  linhas: list[dict] = Field(..., min_length=1)
  service_internal_code: str = ""
  carpenter_email: str = ""
  carpenter_name: str = ""
  carpenter_internal_code: str = ""
  production_internal_code: str = ""


def _serializar_usuario(user: User) -> dict:
  super_flag = eh_superadmin(user)
  emp_admin_flag = eh_admin_empresa(user)
  return {
      "id": user.id,
      "username": user.username,
      "nome": user.nome,
      "role": ROLE_SUPERADMIN if super_flag else (user.role or ROLE_USUARIO),
      "is_superadmin": super_flag,
      "is_empresa_admin": emp_admin_flag,
      "is_admin": super_flag,
      "empresa_id": user.empresa_id,
      "empresa_nome": user.empresa.nome if user.empresa else None,
      "empresa_status": user.empresa.status if user.empresa else None,
      "ativo": bool(user.ativo),
      "created_at": user.created_at.isoformat() if user.created_at else None,
  }


def _serializar_empresa(emp: Empresa) -> dict:
  responsavel = next(
      (u for u in emp.usuarios if u.role == ROLE_EMPRESA_ADMIN),
      emp.usuarios[0] if emp.usuarios else None,
  )
  return {
      "id": emp.id,
      "nome": emp.nome,
      "cnpj": emp.cnpj or "",
      "email_contato": emp.email_contato or "",
      "telefone": emp.telefone or "",
      "status": emp.status,
      "total_usuarios": len(emp.usuarios),
      "total_projetos": len(emp.projetos),
      "responsavel_nome": responsavel.nome if responsavel else "",
      "responsavel_username": responsavel.username if responsavel else "",
      "created_at": emp.created_at.isoformat() if emp.created_at else None,
  }


def _serializar_projeto(proj: ProjetoHistorico) -> dict:
  try:
    fornecedores = json.loads(proj.fornecedores_json)
  except Exception:
    fornecedores = [proj.fornecedores_json]
  return {
      "id": proj.id,
      "empresa_id": proj.empresa_id,
      "empresa_nome": proj.empresa.nome if proj.empresa else "Admin Geral",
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
  return FileResponse(
      index_path,
      headers={"Cache-Control": "no-cache, no-store, must-revalidate"},
  )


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


# --- Autenticação & Cadastro Público de Empresas --------------------------


@app.post("/api/auth/register", status_code=status.HTTP_201_CREATED)
def cadastrar_empresa(payload: RegisterEmpresaRequest, db: Session = Depends(get_db)):
  email = payload.email_contato.strip().lower()
  if not email or "@" not in email or "." not in email.split("@")[-1] or " " in email:
    raise HTTPException(
        status_code=status.HTTP_400_BAD_REQUEST,
        detail="Informe um endereço de e-mail válido (ele será seu login).",
    )
  if len(payload.password) < 8:
    raise HTTPException(
        status_code=status.HTTP_400_BAD_REQUEST,
        detail="A senha deve ter no mínimo 8 caracteres.",
    )
  username = email
  if db.query(User).filter(User.username == username).first():
    raise HTTPException(
        status_code=status.HTTP_409_CONFLICT,
        detail=f"O e-mail '{email}' já está cadastrado. Use outro e-mail ou faça login.",
    )

  empresa = Empresa(
      nome=payload.empresa_nome.strip(),
      cnpj=payload.cnpj.strip(),
      email_contato=email,
      telefone=payload.telefone.strip(),
      status=EMPRESA_PENDENTE,
  )
  db.add(empresa)
  db.flush()

  gestor = User(
      empresa_id=empresa.id,
      username=username,
      nome=payload.nome_responsavel.strip(),
      password_hash=hash_password(payload.password),
      role=ROLE_EMPRESA_ADMIN,
      is_admin=False,
      ativo=True,
  )
  db.add(gestor)
  db.commit()
  db.refresh(empresa)

  return {
      "ok": True,
      "mensagem": (
          "Cadastro enviado com sucesso! Aguarde a aprovação do administrador"
          " para entrar com seu e-mail e senha."
      ),
      "empresa": _serializar_empresa(empresa),
  }


@app.post("/api/auth/login")
def login(payload: LoginRequest, response: Response, db: Session = Depends(get_db)):
  username = payload.username.strip().lower()
  user = db.query(User).filter(User.username == username).first()
  if not user or not verify_password(payload.password, user.password_hash):
    raise HTTPException(
        status_code=status.HTTP_401_UNAUTHORIZED,
        detail="E-mail ou senha incorretos.",
    )
  if not user.ativo:
    raise HTTPException(
        status_code=status.HTTP_403_FORBIDDEN,
        detail="Esta conta está desativada. Fale com o administrador da sua empresa.",
    )
  verificar_status_empresa(user)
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


# --- Painel do Superadmin: Aprovação e Gestão de Empresas -----------------


@app.get("/api/admin/empresas")
def listar_empresas(
    status_filtro: str = "",
    _admin: User = Depends(require_superadmin),
    db: Session = Depends(get_db),
):
  query = db.query(Empresa)
  if status_filtro.strip():
    query = query.filter(Empresa.status == status_filtro.strip())
  empresas = query.order_by(Empresa.created_at.desc()).all()
  pendentes = (
      db.query(Empresa).filter(Empresa.status == EMPRESA_PENDENTE).count()
  )
  return {
      "empresas": [_serializar_empresa(e) for e in empresas],
      "pendentes": pendentes,
  }


@app.patch("/api/admin/empresas/{empresa_id}")
def atualizar_empresa(
    empresa_id: int,
    payload: UpdateEmpresaRequest,
    _admin: User = Depends(require_superadmin),
    db: Session = Depends(get_db),
):
  emp = db.query(Empresa).filter(Empresa.id == empresa_id).first()
  if not emp:
    raise HTTPException(status_code=404, detail="Empresa não encontrada.")

  status_validos = {
      EMPRESA_PENDENTE,
      EMPRESA_APROVADA,
      EMPRESA_REJEITADA,
      EMPRESA_SUSPENSA,
  }
  if payload.status is not None:
    if payload.status not in status_validos:
      raise HTTPException(status_code=400, detail="Status de empresa inválido.")
    emp.status = payload.status
  if payload.nome is not None and payload.nome.strip():
    emp.nome = payload.nome.strip()
  if payload.cnpj is not None:
    emp.cnpj = payload.cnpj.strip()
  if payload.email_contato is not None:
    emp.email_contato = payload.email_contato.strip()
  if payload.telefone is not None:
    emp.telefone = payload.telefone.strip()

  db.commit()
  db.refresh(emp)
  return {"empresa": _serializar_empresa(emp)}


@app.delete("/api/admin/empresas/{empresa_id}")
def excluir_empresa(
    empresa_id: int,
    _admin: User = Depends(require_superadmin),
    db: Session = Depends(get_db),
):
  emp = db.query(Empresa).filter(Empresa.id == empresa_id).first()
  if not emp:
    raise HTTPException(status_code=404, detail="Empresa não encontrada.")
  db.delete(emp)
  db.commit()
  return {"ok": True}


# --- Gestão de Usuários da Empresa (Empresa Admin + Superadmin) -----------


@app.get("/api/empresa/users")
def listar_usuarios_empresa(
    empresa_id: int | None = None,
    gestor: User = Depends(require_gestor_empresa),
    db: Session = Depends(get_db),
):
  query = db.query(User)
  if eh_superadmin(gestor):
    if empresa_id is not None:
      query = query.filter(User.empresa_id == empresa_id)
  else:
    query = query.filter(User.empresa_id == gestor.empresa_id)
  users = query.order_by(User.id.asc()).all()
  return {"usuarios": [_serializar_usuario(u) for u in users]}


@app.post("/api/empresa/users", status_code=status.HTTP_201_CREATED)
def criar_usuario_empresa(
    payload: CreateUserRequest,
    gestor: User = Depends(require_gestor_empresa),
    db: Session = Depends(get_db),
):
  username = payload.username.strip().lower()
  if "@" not in username or "." not in username.split("@")[-1] or " " in username:
    raise HTTPException(
        status_code=400, detail="Informe um e-mail válido para o login do usuário."
    )
  if len(payload.password) < 8:
    raise HTTPException(
        status_code=400, detail="A senha deve ter no mínimo 8 caracteres."
    )
  if db.query(User).filter(User.username == username).first():
    raise HTTPException(
        status_code=status.HTTP_409_CONFLICT,
        detail=f"Já existe um usuário cadastrado com o e-mail '{username}'.",
    )

  if eh_superadmin(gestor):
    alvo_empresa_id = payload.empresa_id
    if alvo_empresa_id is not None:
      emp = db.query(Empresa).filter(Empresa.id == alvo_empresa_id).first()
      if not emp:
        raise HTTPException(status_code=404, detail="Empresa não encontrada.")
    if payload.role in (ROLE_SUPERADMIN, ROLE_EMPRESA_ADMIN, ROLE_USUARIO):
      role = payload.role
    else:
      role = ROLE_SUPERADMIN if (payload.is_admin and alvo_empresa_id is None) else (
          ROLE_EMPRESA_ADMIN if payload.is_admin else ROLE_USUARIO
      )
    if role == ROLE_SUPERADMIN:
      alvo_empresa_id = None
  else:
    # Admin de empresa só cria usuários dentro da própria empresa
    alvo_empresa_id = gestor.empresa_id
    role = (
        ROLE_EMPRESA_ADMIN
        if (payload.role == ROLE_EMPRESA_ADMIN or payload.is_admin)
        else ROLE_USUARIO
    )

  novo = User(
      empresa_id=alvo_empresa_id,
      username=username,
      nome=payload.nome.strip(),
      password_hash=hash_password(payload.password),
      role=role,
      is_admin=(role == ROLE_SUPERADMIN),
      ativo=True,
  )
  db.add(novo)
  db.commit()
  db.refresh(novo)
  return {"usuario": _serializar_usuario(novo)}


@app.patch("/api/empresa/users/{user_id}")
def atualizar_usuario_empresa(
    user_id: int,
    payload: UpdateUserRequest,
    gestor: User = Depends(require_gestor_empresa),
    db: Session = Depends(get_db),
):
  alvo = db.query(User).filter(User.id == user_id).first()
  if not alvo:
    raise HTTPException(status_code=404, detail="Usuário não encontrado.")

  if not eh_superadmin(gestor):
    if alvo.empresa_id != gestor.empresa_id or eh_superadmin(alvo):
      raise HTTPException(
          status_code=403,
          detail="Você só pode gerenciar usuários da sua própria empresa.",
      )

  if alvo.id == gestor.id and payload.ativo is False:
    raise HTTPException(
        status_code=400, detail="Você não pode desativar sua própria conta."
    )
  if payload.nome is not None and payload.nome.strip():
    alvo.nome = payload.nome.strip()
  if payload.password is not None and payload.password.strip():
    if len(payload.password.strip()) < 8:
      raise HTTPException(
          status_code=400, detail="A senha deve ter no mínimo 8 caracteres."
      )
    alvo.password_hash = hash_password(payload.password.strip())
  if payload.ativo is not None:
    alvo.ativo = payload.ativo

  if payload.role is not None or payload.is_admin is not None:
    if eh_superadmin(gestor):
      novo_role = payload.role or (
          ROLE_SUPERADMIN if (payload.is_admin and alvo.empresa_id is None) else (
              ROLE_EMPRESA_ADMIN if payload.is_admin else ROLE_USUARIO
          )
      )
      if alvo.id == gestor.id and novo_role != ROLE_SUPERADMIN:
        raise HTTPException(
            status_code=400, detail="Você não pode remover seu perfil de superadmin."
        )
      if novo_role in (ROLE_SUPERADMIN, ROLE_EMPRESA_ADMIN, ROLE_USUARIO):
        alvo.role = novo_role
        alvo.is_admin = (novo_role == ROLE_SUPERADMIN)
    else:
      novo_role = (
          ROLE_EMPRESA_ADMIN
          if (payload.role == ROLE_EMPRESA_ADMIN or payload.is_admin)
          else ROLE_USUARIO
      )
      if alvo.id == gestor.id and novo_role != ROLE_EMPRESA_ADMIN:
        raise HTTPException(
            status_code=400,
            detail="Você não pode remover seu próprio perfil de administrador da empresa.",
        )
      alvo.role = novo_role

  db.commit()
  db.refresh(alvo)
  return {"usuario": _serializar_usuario(alvo)}


@app.delete("/api/empresa/users/{user_id}")
def excluir_usuario_empresa(
    user_id: int,
    gestor: User = Depends(require_gestor_empresa),
    db: Session = Depends(get_db),
):
  if user_id == gestor.id:
    raise HTTPException(
        status_code=400, detail="Você não pode excluir sua própria conta."
    )
  alvo = db.query(User).filter(User.id == user_id).first()
  if not alvo:
    raise HTTPException(status_code=404, detail="Usuário não encontrado.")
  if not eh_superadmin(gestor) and (
      alvo.empresa_id != gestor.empresa_id or eh_superadmin(alvo)
  ):
    raise HTTPException(
        status_code=403,
        detail="Você só pode excluir usuários da sua própria empresa.",
    )
  db.delete(alvo)
  db.commit()
  return {"ok": True}


# --- Rotas legadas /api/admin/users (compatibilidade com superadmin) ------


@app.get("/api/admin/users")
def listar_usuarios_admin(
    admin: User = Depends(require_superadmin), db: Session = Depends(get_db)
):
  return listar_usuarios_empresa(empresa_id=None, gestor=admin, db=db)


@app.post("/api/admin/users", status_code=status.HTTP_201_CREATED)
def criar_usuario_admin(
    payload: CreateUserRequest,
    admin: User = Depends(require_superadmin),
    db: Session = Depends(get_db),
):
  return criar_usuario_empresa(payload=payload, gestor=admin, db=db)


@app.patch("/api/admin/users/{user_id}")
def atualizar_usuario_admin(
    user_id: int,
    payload: UpdateUserRequest,
    admin: User = Depends(require_superadmin),
    db: Session = Depends(get_db),
):
  return atualizar_usuario_empresa(
      user_id=user_id, payload=payload, gestor=admin, db=db
  )


@app.delete("/api/admin/users/{user_id}")
def excluir_usuario_admin(
    user_id: int,
    admin: User = Depends(require_superadmin),
    db: Session = Depends(get_db),
):
  return excluir_usuario_empresa(user_id=user_id, gestor=admin, db=db)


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
      empresa_id=user.empresa_id,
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


@app.post("/api/cortecloud/preparar")
def preparar_cortecloud(
    payload: ExportarRequest,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  try:
    tsv = gerar_tsv_cortecloud(payload.colunas, payload.linhas)
  except ValueError as exc:
    raise HTTPException(status_code=400, detail=str(exc)) from exc

  total_pecas = calcular_total_pecas(payload.colunas, payload.linhas)
  fornecedores = payload.fornecedores or ["Cortecloud"]
  projeto = ProjetoHistorico(
      empresa_id=user.empresa_id,
      user_id=user.id,
      nome_xml=payload.nome_xml,
      cliente=payload.cliente.strip(),
      ambiente=payload.ambiente.strip(),
      fornecedores_json=json.dumps(fornecedores, ensure_ascii=False),
      total_linhas=len(payload.linhas),
      total_pecas=total_pecas,
      colunas_json=json.dumps(payload.colunas, ensure_ascii=False),
      linhas_json=json.dumps(payload.linhas, ensure_ascii=False),
  )
  db.add(projeto)
  db.commit()
  db.refresh(projeto)

  return {
      "ok": True,
      "projeto_id": projeto.id,
      "total_linhas": len(payload.linhas),
      "total_pecas": total_pecas,
      "tsv": tsv,
      "url_cortecloud": "https://cortecloud.com.br",
  }


@app.get("/api/historico/{projeto_id}/cortecloud")
def obter_tsv_historico_cortecloud(
    projeto_id: int,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  proj = db.query(ProjetoHistorico).filter(ProjetoHistorico.id == projeto_id).first()
  if not proj:
    raise HTTPException(status_code=404, detail="Projeto não encontrado.")
  if not eh_superadmin(user) and proj.empresa_id != user.empresa_id:
    raise HTTPException(
        status_code=403, detail="Você não tem acesso a projetos de outra empresa."
    )
  colunas = json.loads(proj.colunas_json)
  linhas = json.loads(proj.linhas_json)
  tsv = gerar_tsv_cortecloud(colunas, linhas)
  return {
      "ok": True,
      "projeto_id": proj.id,
      "cliente": proj.cliente,
      "ambiente": proj.ambiente,
      "total_linhas": proj.total_linhas,
      "total_pecas": proj.total_pecas,
      "tsv": tsv,
      "url_cortecloud": "https://cortecloud.com.br",
  }


# --- Integração Direta API Cortecloud (SB1-HMAC-SHA256 / POST /services) --


def _buscar_config_cortecloud(db: Session, empresa_id: int | None) -> CortecloudConfig | None:
  if empresa_id is None:
    return (
        db.query(CortecloudConfig)
        .filter(CortecloudConfig.empresa_id == None)  # noqa: E711
        .first()
    )
  return (
      db.query(CortecloudConfig)
      .filter(CortecloudConfig.empresa_id == empresa_id)
      .first()
  )


def _serializar_config_cortecloud(cfg: CortecloudConfig | None, detalhado: bool = False) -> dict:
  if not cfg:
    base = {
        "configurado": False,
        "ambiente": "producao",
        "tem_secret_key": False,
        "production_internal_code": "",
        "default_carpenter_email": "",
        "default_carpenter_name": "",
        "default_carpenter_code": "",
    }
    if detalhado:
      base.update({
          "api_key": "",
          "company_internal_code": "",
          "mapa_materiais": {},
      })
    return base

  configurado = bool(
      cfg.api_key and cfg.secret_key and cfg.company_internal_code and cfg.production_internal_code
  )
  base = {
      "configurado": configurado,
      "ambiente": cfg.ambiente or "producao",
      "tem_secret_key": bool(cfg.secret_key),
      "production_internal_code": cfg.production_internal_code or "",
      "default_carpenter_email": cfg.default_carpenter_email or "",
      "default_carpenter_name": cfg.default_carpenter_name or "",
      "default_carpenter_code": cfg.default_carpenter_code or "",
  }
  if detalhado:
    try:
      mapa = json.loads(cfg.mapa_materiais_json or "{}")
      if not isinstance(mapa, dict):
        mapa = {}
    except Exception:
      mapa = {}
    base.update({
        "api_key": cfg.api_key or "",
        "company_internal_code": cfg.company_internal_code or "",
        "mapa_materiais": mapa,
    })
  return base


@app.get("/api/cortecloud/config")
def obter_config_cortecloud(
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  cfg = _buscar_config_cortecloud(db, user.empresa_id)
  detalhado = eh_superadmin(user) or eh_admin_empresa(user)
  return {"config": _serializar_config_cortecloud(cfg, detalhado=detalhado)}


@app.put("/api/cortecloud/config")
def salvar_config_cortecloud(
    payload: CortecloudConfigRequest,
    gestor: User = Depends(require_gestor_empresa),
    db: Session = Depends(get_db),
):
  ambiente = payload.ambiente if payload.ambiente in ("producao", "homologacao") else "producao"
  cfg = _buscar_config_cortecloud(db, gestor.empresa_id)
  if not cfg:
    cfg = CortecloudConfig(empresa_id=gestor.empresa_id)
    db.add(cfg)

  cfg.ambiente = ambiente
  cfg.api_key = payload.api_key.strip()
  if payload.secret_key.strip():
    cfg.secret_key = payload.secret_key.strip()
  cfg.company_internal_code = payload.company_internal_code.strip()
  cfg.production_internal_code = payload.production_internal_code.strip()
  cfg.default_carpenter_email = payload.default_carpenter_email.strip()
  cfg.default_carpenter_name = payload.default_carpenter_name.strip()
  cfg.default_carpenter_code = payload.default_carpenter_code.strip()
  mapa_limpo = {
      str(k).strip(): str(v).strip()
      for k, v in (payload.mapa_materiais or {}).items()
      if str(k).strip() and str(v).strip()
  }
  cfg.mapa_materiais_json = json.dumps(mapa_limpo, ensure_ascii=False)

  db.commit()
  db.refresh(cfg)
  return {"ok": True, "config": _serializar_config_cortecloud(cfg, detalhado=True)}


@app.post("/api/cortecloud/testar")
def testar_api_cortecloud(
    gestor: User = Depends(require_gestor_empresa),
    db: Session = Depends(get_db),
):
  cfg = _buscar_config_cortecloud(db, gestor.empresa_id)
  if not cfg or not cfg.api_key or not cfg.secret_key or not cfg.company_internal_code:
    raise HTTPException(
        status_code=400,
        detail="Preencha e salve API Key, Secret Key e Código da Central antes de testar.",
    )
  try:
    status_code, resposta = testar_conexao_cortecloud(
        ambiente=cfg.ambiente,
        api_key=cfg.api_key,
        secret_key=cfg.secret_key,
        company_internal_code=cfg.company_internal_code,
    )
  except RuntimeError as exc:
    raise HTTPException(status_code=502, detail=str(exc)) from exc

  if 200 <= status_code < 300:
    return {
        "ok": True,
        "status_code": status_code,
        "mensagem": "Conexão HMAC autenticada com sucesso na API do Cortecloud!",
    }
  raise HTTPException(
      status_code=502,
      detail=f"Cortecloud retornou HTTP {status_code}: {json.dumps(resposta, ensure_ascii=False)}",
  )


@app.post("/api/cortecloud/enviar-servico")
def enviar_servico_direto_cortecloud(
    payload: CortecloudEnviarServicoRequest,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  cfg = _buscar_config_cortecloud(db, user.empresa_id)
  if not cfg or not cfg.api_key or not cfg.secret_key or not cfg.company_internal_code:
    raise HTTPException(
        status_code=400,
        detail="Integração direta com a API do Cortecloud ainda não foi configurada para sua empresa (aba ⚙️ Cortecloud).",
    )

  prod_code = payload.production_internal_code.strip() or cfg.production_internal_code
  carp_email = payload.carpenter_email.strip() or cfg.default_carpenter_email
  carp_name = payload.carpenter_name.strip() or cfg.default_carpenter_name
  carp_code = payload.carpenter_internal_code.strip() or cfg.default_carpenter_code

  if not prod_code or not carp_email or not carp_name or not carp_code:
    raise HTTPException(
        status_code=400,
        detail="Informe Código da Linha de Produção, E-mail, Nome e Código Interno do Marceneiro.",
    )

  try:
    mapa = json.loads(cfg.mapa_materiais_json or "{}")
    if not isinstance(mapa, dict):
      mapa = {}
  except Exception:
    mapa = {}

  try:
    corpo_api = montar_payload_criar_servico(
        colunas=payload.colunas,
        linhas_valores=payload.linhas,
        production_internal_code=prod_code,
        carpenter_email=carp_email,
        carpenter_name=carp_name,
        carpenter_internal_code=carp_code,
        cliente=payload.cliente,
        ambiente=payload.ambiente,
        service_internal_code=payload.service_internal_code,
        mapa_materiais=mapa,
    )
  except ValueError as exc:
    raise HTTPException(status_code=400, detail=str(exc)) from exc

  try:
    status_code, resposta = criar_servico_cortecloud(
        ambiente=cfg.ambiente,
        api_key=cfg.api_key,
        secret_key=cfg.secret_key,
        company_internal_code=cfg.company_internal_code,
        payload=corpo_api,
    )
  except RuntimeError as exc:
    raise HTTPException(status_code=502, detail=str(exc)) from exc

  if status_code not in (200, 201, 202):
    raise HTTPException(
        status_code=502,
        detail=f"Cortecloud recusou o serviço (HTTP {status_code}): {json.dumps(resposta, ensure_ascii=False)}",
    )

  service_id = resposta.get("id")
  total_pecas = calcular_total_pecas(payload.colunas, payload.linhas)
  rotulo_forn = f"Cortecloud API (#{service_id})" if service_id else "Cortecloud API"
  projeto = ProjetoHistorico(
      empresa_id=user.empresa_id,
      user_id=user.id,
      nome_xml=payload.nome_xml,
      cliente=payload.cliente.strip(),
      ambiente=payload.ambiente.strip(),
      fornecedores_json=json.dumps([rotulo_forn], ensure_ascii=False),
      total_linhas=len(payload.linhas),
      total_pecas=total_pecas,
      colunas_json=json.dumps(payload.colunas, ensure_ascii=False),
      linhas_json=json.dumps(payload.linhas, ensure_ascii=False),
  )
  db.add(projeto)
  db.commit()
  db.refresh(projeto)

  return {
      "ok": True,
      "status_code": status_code,
      "cortecloud_service_id": service_id,
      "projeto_id": projeto.id,
      "resposta": resposta,
  }


@app.post("/api/cortecloud/exportar-json")
def exportar_json_cortecloud(
    payload: ExportarRequest,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  try:
    dados_json = gerar_json_importacao_cortecloud(payload.colunas, payload.linhas)
  except ValueError as exc:
    raise HTTPException(status_code=400, detail=str(exc)) from exc

  total_pecas = calcular_total_pecas(payload.colunas, payload.linhas)
  projeto = ProjetoHistorico(
      empresa_id=user.empresa_id,
      user_id=user.id,
      nome_xml=payload.nome_xml,
      cliente=payload.cliente.strip(),
      ambiente=payload.ambiente.strip(),
      fornecedores_json=json.dumps(["Cortecloud JSON"], ensure_ascii=False),
      total_linhas=len(payload.linhas),
      total_pecas=total_pecas,
      colunas_json=json.dumps(payload.colunas, ensure_ascii=False),
      linhas_json=json.dumps(payload.linhas, ensure_ascii=False),
  )
  db.add(projeto)
  db.commit()

  conteudo = json.dumps(dados_json, ensure_ascii=False, indent=2).encode("utf-8")
  filename = (
      f"{limpar_nome_arquivo(payload.cliente)}_"
      f"{limpar_nome_arquivo(payload.ambiente)}_Cortecloud.json"
  )
  return _streaming_download(conteudo, filename, "application/json")


@app.get("/api/historico/{projeto_id}/cortecloud-json")
def baixar_json_historico_cortecloud(
    projeto_id: int,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  proj = db.query(ProjetoHistorico).filter(ProjetoHistorico.id == projeto_id).first()
  if not proj:
    raise HTTPException(status_code=404, detail="Projeto não encontrado.")
  if not eh_superadmin(user) and proj.empresa_id != user.empresa_id:
    raise HTTPException(
        status_code=403, detail="Você não tem acesso a projetos de outra empresa."
    )
  colunas = json.loads(proj.colunas_json)
  linhas = json.loads(proj.linhas_json)
  dados_json = gerar_json_importacao_cortecloud(colunas, linhas)
  conteudo = json.dumps(dados_json, ensure_ascii=False, indent=2).encode("utf-8")
  filename = (
      f"{limpar_nome_arquivo(proj.cliente)}_"
      f"{limpar_nome_arquivo(proj.ambiente)}_Cortecloud.json"
  )
  return _streaming_download(conteudo, filename, "application/json")


# --- Histórico Isolado por Empresa ----------------------------------------


@app.get("/api/historico")
def listar_historico(
    escopo: str = "todos",
    busca: str = "",
    empresa_id: int | None = None,
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  query = db.query(ProjetoHistorico)
  # Isolamento por empresa: usuários de empresa só enxergam projetos da própria empresa
  if not eh_superadmin(user):
    query = query.filter(ProjetoHistorico.empresa_id == user.empresa_id)
  elif empresa_id is not None:
    if empresa_id == 0:
      query = query.filter(ProjetoHistorico.empresa_id == None)  # noqa: E711
    else:
      query = query.filter(ProjetoHistorico.empresa_id == empresa_id)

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
    user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
  proj = db.query(ProjetoHistorico).filter(ProjetoHistorico.id == projeto_id).first()
  if not proj:
    raise HTTPException(status_code=404, detail="Projeto não encontrado.")
  if not eh_superadmin(user) and proj.empresa_id != user.empresa_id:
    raise HTTPException(
        status_code=403, detail="Você não tem acesso a projetos de outra empresa."
    )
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
  pode_excluir = (
      eh_superadmin(user)
      or proj.user_id == user.id
      or (eh_admin_empresa(user) and proj.empresa_id == user.empresa_id)
  )
  if not pode_excluir:
    raise HTTPException(
        status_code=403,
        detail="Você não tem permissão para excluir este projeto.",
    )
  db.delete(proj)
  db.commit()
  return {"ok": True}
