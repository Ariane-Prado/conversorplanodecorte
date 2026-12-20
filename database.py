"""Camada de persistência multi-empresa (SQLite local ou PostgreSQL via DATABASE_URL)."""
import datetime
import os
from sqlalchemy import (
    Boolean,
    Column,
    DateTime,
    ForeignKey,
    Integer,
    String,
    Text,
    create_engine,
    inspect,
    text,
)
from sqlalchemy.orm import declarative_base, relationship, sessionmaker

Base = declarative_base()

ROLE_SUPERADMIN = "superadmin"
ROLE_EMPRESA_ADMIN = "empresa_admin"
ROLE_USUARIO = "usuario"

EMPRESA_PENDENTE = "pendente"
EMPRESA_APROVADA = "aprovada"
EMPRESA_REJEITADA = "rejeitada"
EMPRESA_SUSPENSA = "suspensa"


def _normalizar_database_url(url: str) -> str:
  url = (url or "").strip()
  if not url:
    return "sqlite:///./conversor_online.db"
  if url.startswith("postgres://"):
    return "postgresql://" + url[len("postgres://") :]
  return url


def criar_engine_e_sessao(database_url: str | None = None):
  url = _normalizar_database_url(
      database_url if database_url is not None else os.getenv("DATABASE_URL", "")
  )
  connect_args = {"check_same_thread": False} if url.startswith("sqlite") else {}
  engine = create_engine(url, connect_args=connect_args, pool_pre_ping=True)
  session_factory = sessionmaker(autocommit=False, autoflush=False, bind=engine)
  return engine, session_factory


DATABASE_URL = _normalizar_database_url(os.getenv("DATABASE_URL", ""))
engine, SessionLocal = criar_engine_e_sessao(DATABASE_URL)


class Empresa(Base):
  __tablename__ = "empresas"

  id = Column(Integer, primary_key=True, index=True)
  nome = Column(String(160), nullable=False, index=True)
  cnpj = Column(String(30), default="", nullable=False)
  email_contato = Column(String(160), default="", nullable=False)
  telefone = Column(String(40), default="", nullable=False)
  status = Column(String(20), default=EMPRESA_PENDENTE, nullable=False, index=True)
  created_at = Column(
      DateTime, default=lambda: datetime.datetime.now(datetime.timezone.utc), nullable=False
  )

  usuarios = relationship(
      "User", back_populates="empresa", cascade="all, delete-orphan"
  )
  projetos = relationship(
      "ProjetoHistorico", back_populates="empresa", cascade="all, delete-orphan"
  )


class User(Base):
  __tablename__ = "users"

  id = Column(Integer, primary_key=True, index=True)
  empresa_id = Column(Integer, ForeignKey("empresas.id"), nullable=True, index=True)
  username = Column(String(160), unique=True, nullable=False, index=True)
  nome = Column(String(120), nullable=False)
  password_hash = Column(String(256), nullable=False)
  role = Column(String(30), default=ROLE_USUARIO, nullable=False)
  is_admin = Column(Boolean, default=False, nullable=False)
  ativo = Column(Boolean, default=True, nullable=False)
  created_at = Column(
      DateTime, default=lambda: datetime.datetime.now(datetime.timezone.utc), nullable=False
  )

  empresa = relationship("Empresa", back_populates="usuarios")
  projetos = relationship(
      "ProjetoHistorico", back_populates="usuario", cascade="all, delete-orphan"
  )


class ProjetoHistorico(Base):
  __tablename__ = "projetos_historico"

  id = Column(Integer, primary_key=True, index=True)
  empresa_id = Column(Integer, ForeignKey("empresas.id"), nullable=True, index=True)
  user_id = Column(Integer, ForeignKey("users.id"), nullable=False, index=True)
  nome_xml = Column(String(255), nullable=False)
  cliente = Column(String(200), nullable=False)
  ambiente = Column(String(200), nullable=False)
  fornecedores_json = Column(Text, nullable=False)
  total_linhas = Column(Integer, default=0, nullable=False)
  total_pecas = Column(Integer, default=0, nullable=False)
  colunas_json = Column(Text, nullable=False)
  linhas_json = Column(Text, nullable=False)
  created_at = Column(
      DateTime, default=lambda: datetime.datetime.now(datetime.timezone.utc), nullable=False
  )

  empresa = relationship("Empresa", back_populates="projetos")
  usuario = relationship("User", back_populates="projetos")


class CortecloudConfig(Base):
  __tablename__ = "cortecloud_configs"

  id = Column(Integer, primary_key=True, index=True)
  empresa_id = Column(Integer, ForeignKey("empresas.id"), nullable=True, unique=True, index=True)
  ambiente = Column(String(20), default="producao", nullable=False)
  api_key = Column(String(255), default="", nullable=False)
  secret_key = Column(String(255), default="", nullable=False)
  company_internal_code = Column(String(120), default="", nullable=False)
  production_internal_code = Column(String(120), default="", nullable=False)
  default_carpenter_email = Column(String(160), default="", nullable=False)
  default_carpenter_name = Column(String(160), default="", nullable=False)
  default_carpenter_code = Column(String(120), default="", nullable=False)
  mapa_materiais_json = Column(Text, default="{}", nullable=False)
  updated_at = Column(
      DateTime,
      default=lambda: datetime.datetime.now(datetime.timezone.utc),
      onupdate=lambda: datetime.datetime.now(datetime.timezone.utc),
      nullable=False,
  )


def _migrar_schema_existente(target_engine) -> None:
  """Adiciona colunas multi-empresa em bancos já existentes (SQLite ou PostgreSQL)."""
  insp = inspect(target_engine)
  tabelas = set(insp.get_table_names())

  with target_engine.begin() as conn:
    if "users" in tabelas:
      cols_users = {c["name"] for c in insp.get_columns("users")}
      if "empresa_id" not in cols_users:
        conn.execute(text("ALTER TABLE users ADD COLUMN empresa_id INTEGER"))
      if "role" not in cols_users:
        conn.execute(
            text("ALTER TABLE users ADD COLUMN role VARCHAR(30) DEFAULT 'usuario' NOT NULL")
        )
        # Promove administradores existentes para superadmin
        conn.execute(
            text("UPDATE users SET role = 'superadmin' WHERE is_admin = TRUE")
            if target_engine.dialect.name == "postgresql"
            else text("UPDATE users SET role = 'superadmin' WHERE is_admin = 1")
        )

    if "projetos_historico" in tabelas:
      cols_proj = {c["name"] for c in insp.get_columns("projetos_historico")}
      if "empresa_id" not in cols_proj:
        conn.execute(
            text("ALTER TABLE projetos_historico ADD COLUMN empresa_id INTEGER")
        )


def init_db(target_engine=None) -> None:
  eng = target_engine or engine
  Base.metadata.create_all(bind=eng)
  _migrar_schema_existente(eng)


def get_db():
  db = SessionLocal()
  try:
    yield db
  finally:
    db.close()
