"""Camada de persistência (SQLite local por padrão ou PostgreSQL via DATABASE_URL)."""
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
)
from sqlalchemy.orm import declarative_base, relationship, sessionmaker

Base = declarative_base()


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


class User(Base):
  __tablename__ = "users"

  id = Column(Integer, primary_key=True, index=True)
  username = Column(String(80), unique=True, nullable=False, index=True)
  nome = Column(String(120), nullable=False)
  password_hash = Column(String(256), nullable=False)
  is_admin = Column(Boolean, default=False, nullable=False)
  ativo = Column(Boolean, default=True, nullable=False)
  created_at = Column(
      DateTime, default=lambda: datetime.datetime.now(datetime.timezone.utc), nullable=False
  )

  projetos = relationship(
      "ProjetoHistorico", back_populates="usuario", cascade="all, delete-orphan"
  )


class ProjetoHistorico(Base):
  __tablename__ = "projetos_historico"

  id = Column(Integer, primary_key=True, index=True)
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

  usuario = relationship("User", back_populates="projetos")


def init_db(target_engine=None) -> None:
  Base.metadata.create_all(bind=target_engine or engine)


def get_db():
  db = SessionLocal()
  try:
    yield db
  finally:
    db.close()
