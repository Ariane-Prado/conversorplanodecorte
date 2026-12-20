# Conversor XML Promob / Start KNR — Online (v2.0.0)

Sistema web para conversão de arquivos XML do Promob / Start KNR em planilhas Excel de plano de corte prontas para fábrica (`Teletintas`, `Madefer`, `Tobias`, `TMKCloud` e `TMKPlanilha`).

A partir da versão **2.0.0**, o sistema funciona **exclusivamente online** (com login por usuário e histórico salvo no servidor). O executável legado `app.exe` exibe apenas o aviso de migração e abre o endereço do sistema web no navegador.

## Rodar localmente

```bash
pip install -r requirements.txt
uvicorn web_app:app --reload --port 8000
```

Acesse `http://localhost:8000`.
- Login inicial padrão (caso `ADMIN_USER` / `ADMIN_PASSWORD` não estejam definidos): `admin` / `admin123`.
- Troque a senha imediatamente ou configure `ADMIN_PASSWORD` nas variáveis de ambiente.

## Publicar online (Render, Railway ou VPS)

### Opção 1 — Render (recomendado, via `render.yaml`)
1. No painel do [Render](https://render.com), clique em **New → Blueprint** e conecte este repositório.
2. O arquivo `render.yaml` cria automaticamente o serviço web Python + banco PostgreSQL.
3. Defina a variável `ADMIN_PASSWORD` quando solicitado.
4. Após o deploy, copie a URL gerada (ex: `https://conversorplanodecorte.onrender.com`).

### Opção 2 — Railway ou Docker / VPS
O repositório inclui `Dockerfile` e `Procfile`. Configure as variáveis descritas em `.env.example` (`DATABASE_URL`, `SECRET_KEY`, `COOKIE_SECURE=true`, `ADMIN_USER`, `ADMIN_PASSWORD`).

## Atualizar quem ainda tem o `app.exe` offline

1. Atualize `"url_online"` em `versao.json` e `URL_SISTEMA_ONLINE` em `constantes.py` com a URL final do seu deploy.
2. Faça commit/push e crie a tag `v2.0.0`:
   ```bash
   git tag v2.0.0
   git push origin main --tags
   ```
3. O GitHub Actions gera automaticamente o `app.exe` de migração na Release. Quem abrir o `app.exe` antigo receberá o aviso de atualização e, ao atualizar, verá somente a tela de redirecionamento para o sistema online.

## Testes automatizados

```bash
python -m unittest discover -s tests -v
```
