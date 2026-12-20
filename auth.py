"""Autenticação por sessão (cookie assinado HttpOnly) e hashing PBKDF2-SHA256."""
import hashlib
import hmac
import os
import secrets
from fastapi import Depends, HTTPException, Request, Response, status
from itsdangerous import BadSignature, SignatureExpired, URLSafeTimedSerializer
from sqlalchemy.orm import Session

from database import User, get_db

SESSION_COOKIE_NAME = "conversor_session"
SESSION_MAX_AGE_SECONDS = 60 * 60 * 24 * 7  # 7 dias
_PBKDF2_ITERATIONS = 310_000


def _obter_secret_key() -> str:
  secret = os.getenv("SECRET_KEY", "").strip()
  if secret:
    return secret
  # Em ambiente local de desenvolvimento, gera chave efêmera determinística por processo
  # (em produção no Render/Railway, defina SECRET_KEY nas variáveis de ambiente).
  global _FALLBACK_SECRET
  if not _FALLBACK_SECRET:
    _FALLBACK_SECRET = secrets.token_hex(32)
  return _FALLBACK_SECRET


_FALLBACK_SECRET = ""


def _serializer() -> URLSafeTimedSerializer:
  return URLSafeTimedSerializer(_obter_secret_key(), salt="conversor-online-auth")


def hash_password(password: str) -> str:
  if not password or len(password) < 4:
    raise ValueError("A senha deve ter pelo menos 4 caracteres.")
  salt = secrets.token_hex(16)
  dk = hashlib.pbkdf2_hmac(
      "sha256", password.encode("utf-8"), salt.encode("utf-8"), _PBKDF2_ITERATIONS
  )
  return f"pbkdf2_sha256${_PBKDF2_ITERATIONS}${salt}${dk.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
  try:
    algo, iter_str, salt, hex_digest = stored_hash.split("$", 3)
    if algo != "pbkdf2_sha256":
      return False
    iterations = int(iter_str)
    dk = hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt.encode("utf-8"), iterations
    )
    return hmac.compare_digest(dk.hex(), hex_digest)
  except (ValueError, TypeError):
    return False


def criar_token_sessao(user_id: int) -> str:
  return _serializer().dumps({"uid": user_id})


def validar_token_sessao(token: str) -> int | None:
  if not token:
    return None
  try:
    data = _serializer().loads(token, max_age=SESSION_MAX_AGE_SECONDS)
    uid = data.get("uid")
    return int(uid) if uid is not None else None
  except (BadSignature, SignatureExpired, ValueError, TypeError):
    return None


def definir_cookie_sessao(response: Response, user_id: int) -> None:
  secure_cookie = os.getenv("COOKIE_SECURE", "").strip().lower() in (
      "1",
      "true",
      "yes",
  )
  response.set_cookie(
      key=SESSION_COOKIE_NAME,
      value=criar_token_sessao(user_id),
      max_age=SESSION_MAX_AGE_SECONDS,
      httponly=True,
      samesite="lax",
      secure=secure_cookie,
      path="/",
  )


def limpar_cookie_sessao(response: Response) -> None:
  response.delete_cookie(key=SESSION_COOKIE_NAME, path="/")


def get_current_user(request: Request, db: Session = Depends(get_db)) -> User:
  token = request.cookies.get(SESSION_COOKIE_NAME, "")
  user_id = validar_token_sessao(token)
  if user_id is None:
    raise HTTPException(
        status_code=status.HTTP_401_UNAUTHORIZED,
        detail="Sessão expirada ou não autenticada. Faça login para continuar.",
    )
  user = db.query(User).filter(User.id == user_id).first()
  if not user or not user.ativo:
    raise HTTPException(
        status_code=status.HTTP_401_UNAUTHORIZED,
        detail="Usuário inválido ou desativado.",
    )
  return user


def require_admin(user: User = Depends(get_current_user)) -> User:
  if not user.is_admin:
    raise HTTPException(
        status_code=status.HTTP_403_FORBIDDEN,
        detail="Acesso restrito a administradores.",
    )
  return user


def garantir_admin_inicial(db: Session) -> None:
  """Cria o usuário administrador inicial caso o banco ainda esteja vazio."""
  if db.query(User).count() > 0:
    return
  admin_user = os.getenv("ADMIN_USER", "admin").strip().lower() or "admin"
  admin_pass = os.getenv("ADMIN_PASSWORD", "admin123").strip() or "admin123"
  admin_name = os.getenv("ADMIN_NAME", "Administrador").strip() or "Administrador"
  novo = User(
      username=admin_user,
      nome=admin_name,
      password_hash=hash_password(admin_pass),
      is_admin=True,
      ativo=True,
  )
  db.add(novo)
  db.commit()
