# BBMG — Docker

## Estrutura

```
BBMG/
├── docker-compose.yml
├── backend/
│   ├── Dockerfile
│   ├── requirements.txt
│   └── app.py          ← API Flask (porta 8000, interna)
└── frontend/
    ├── Dockerfile
    ├── nginx.conf
    └── index.html      ← SPA servida pelo nginx (porta 80→5000)
```

## Subir

```bash
docker compose up --build -d
```

Acesse: **http://localhost:5000**

## Parar

```bash
docker compose down
```

## Dados

O banco SQLite fica no volume Docker `BBMG-data`.
Para fazer backup:

```bash
docker compose cp backend:/app/data/gastos.db ./gastos_backup.db
```

Para restaurar:

```bash
docker compose cp ./gastos_backup.db backend:/app/data/gastos.db
docker compose restart backend
```

## Logs

```bash
docker compose logs -f backend
docker compose logs -f frontend
```

## Rebuild após mudanças

```bash
docker compose up --build -d
```
