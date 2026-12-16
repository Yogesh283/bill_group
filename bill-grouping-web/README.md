# ₹ Bill Grouping Engine (Client-Side)

Runs entirely in the browser — no Python, no server timeouts.

## Local

Open `index.html` in a browser, or:

```bash
npx serve .
```

## Docker / Render

```bash
cd bill-grouping-web
docker build -t bill-grouping .
docker run -p 8080:80 bill-grouping
```

Deploy on Render using `bill-grouping-web/Dockerfile` and `render.yaml` (set repo root or adjust paths).