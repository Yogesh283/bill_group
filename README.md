# bill_group

Paymk.live bill grouping app — upload billing Excel, build exact-sum groups, download formatted results.

```bash
pip install -r requirements.txt
streamlit run app.py
```

### Render

**Important:** Do not use **Elixir** runtime (logs show `Erlang/Elixir` → `python: command not found`).

**Recommended — Docker**

1. Dashboard → **Settings → Runtime** → **Docker**
2. Dockerfile path: `./Dockerfile`
3. Deploy latest commit

**Or — Python 3**

- Runtime: **Python 3** (not Elixir)
- Build: `pip install -r requirements.txt`
- Start: `python -m streamlit run app.py --server.port=$PORT --server.address=0.0.0.0 --server.headless=true`
- Env: `PYTHON_VERSION=3.12.8`

Blueprint: repo root `render.yaml` (Docker).