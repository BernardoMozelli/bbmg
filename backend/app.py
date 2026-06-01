import sqlite3, os, io
from datetime import date, datetime
from collections import defaultdict
from flask import Flask, jsonify, request, send_file
from flask_cors import CORS
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

DB  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "gastos.db")
app = Flask(__name__)
CORS(app)

DEFAULT_CATS = {
    "Alimentação":"#f97316","Transporte":"#6366f1","Moradia":"#14b8a6",
    "Saúde":"#8b5cf6","Lazer":"#f59e0b","Educação":"#3b82f6",
    "Vestuário":"#ec4899","Assinatura":"#10b981","Outros":"#9ca3af",
}

# ── DB ────────────────────────────────────────────────────────────────────────
def db():
    os.makedirs(os.path.dirname(DB), exist_ok=True)
    con = sqlite3.connect(DB, timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")   # permite leituras simultâneas
    con.execute("PRAGMA foreign_keys=ON")
    con.execute("PRAGMA busy_timeout=10000") # espera até 10s antes de erro de lock
    return con

def init_db():
    con = db()
    con.executescript("""
        CREATE TABLE IF NOT EXISTS categorias (
            id   INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL UNIQUE,
            cor  TEXT NOT NULL DEFAULT '#9ca3af'
        );
        CREATE TABLE IF NOT EXISTS subcategorias (
            id     INTEGER PRIMARY KEY AUTOINCREMENT,
            cat_id INTEGER NOT NULL REFERENCES categorias(id) ON DELETE CASCADE,
            nome   TEXT NOT NULL, UNIQUE(cat_id, nome)
        );
        CREATE TABLE IF NOT EXISTS contas (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            nome       TEXT    NOT NULL UNIQUE,
            vencimento INTEGER NOT NULL DEFAULT 1,
            limite     REAL    NOT NULL DEFAULT 0,
            cor        TEXT    NOT NULL DEFAULT '#9ca3af'
        );
        CREATE TABLE IF NOT EXISTS faturas (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            conta_id        INTEGER NOT NULL REFERENCES contas(id) ON DELETE CASCADE,
            mes_referencia  TEXT    NOT NULL,
            data_vencimento TEXT,
            status          TEXT    NOT NULL DEFAULT 'aberta',
            UNIQUE(conta_id, mes_referencia)
        );
        CREATE TABLE IF NOT EXISTS transacoes (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            descricao  TEXT    NOT NULL,
            valor      REAL    NOT NULL,
            categoria  TEXT    NOT NULL,
            tipo       TEXT    NOT NULL,
            data       TEXT    NOT NULL,
            fatura_id  INTEGER REFERENCES faturas(id) ON DELETE SET NULL
        );
        CREATE TABLE IF NOT EXISTS configuracoes (
            chave TEXT PRIMARY KEY, valor TEXT NOT NULL
        );
    """)
    for nome, cor in DEFAULT_CATS.items():
        con.execute("INSERT OR IGNORE INTO categorias (nome,cor) VALUES (?,?)", (nome, cor))
    con.commit(); con.close()

def _get_cores(con):
    return {r["nome"]:r["cor"] for r in con.execute("SELECT nome,cor FROM categorias").fetchall()}

def _get_cats(con):
    return [r["nome"] for r in con.execute("SELECT nome FROM categorias ORDER BY nome").fetchall()]

def seed_demo():
    con = db()
    if con.execute("SELECT COUNT(*) FROM contas").fetchone()[0] > 0:
        con.close(); return
    mes = date.today().strftime("%Y-%m")
    ano, m = int(mes[:4]), int(mes[5:])
    prox_m = f"{ano}-{m+1:02d}" if m < 12 else f"{ano+1}-01"

    for nome,venc,lim,cor in [
        ("Nubank",10,5000,"#6366f1"),
        ("Itaú Visa",15,8000,"#f97316"),
        ("Conta de Luz",5,0,"#f59e0b"),
        ("Internet",20,0,"#10b981"),
    ]:
        con.execute("INSERT INTO contas (nome,vencimento,limite,cor) VALUES (?,?,?,?)",(nome,venc,lim,cor))
    con.commit()

    ids = {r["nome"]:r["id"] for r in con.execute("SELECT id,nome FROM contas").fetchall()}

    # Faturas mês atual
    for conta_nome, venc_dia, status in [
        ("Nubank", 10, "aberta"),
        ("Itaú Visa", 15, "fechada"),
        ("Conta de Luz", 5, "paga"),
        ("Internet", 20, "paga"),
    ]:
        cid = ids[conta_nome]
        venc_date = f"{ano}-{m+1:02d}-{venc_dia:02d}" if m < 12 else f"{ano+1}-01-{venc_dia:02d}"
        con.execute("INSERT OR IGNORE INTO faturas (conta_id,mes_referencia,data_vencimento,status) VALUES (?,?,?,?)",
                    (cid, mes, venc_date, status))

    fat_ids = {r["conta_id"]:r["id"] for r in con.execute("SELECT id,conta_id FROM faturas WHERE mes_referencia=?",(mes,)).fetchall()}

    # Transações vinculadas ao Nubank
    for desc,val,cat,dt in [
        ("iFood",320,"Alimentação",f"{mes}-05"),
        ("Netflix",45,"Assinatura",f"{mes}-01"),
        ("Spotify",22,"Assinatura",f"{mes}-01"),
        ("Farmácia",63,"Saúde",f"{mes}-08"),
        ("Posto Shell",280,"Transporte",f"{mes}-12"),
        ("Zara",420,"Vestuário",f"{mes}-14"),
        ("Cinema",90,"Lazer",f"{mes}-18"),
        ("Udemy",210,"Educação",f"{mes}-03"),
    ]:
        con.execute("INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,?)",
                    (desc, val, cat, "despesa", dt, fat_ids[ids["Nubank"]]))

    # Transações vinculadas ao Itaú
    for desc,val,cat,dt in [
        ("Supermercado Extra",890,"Alimentação",f"{mes}-03"),
        ("Aluguel",1200,"Moradia",f"{mes}-05"),
        ("Gympass",130,"Saúde",f"{mes}-01"),
        ("Rappi",400,"Alimentação",f"{mes}-20"),
    ]:
        con.execute("INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,?)",
                    (desc, val, cat, "despesa", dt, fat_ids[ids["Itaú Visa"]]))

    # Conta de Luz e Internet (transação única = valor do boleto)
    con.execute("INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,?)",
                ("Conta de Luz", 185, "Moradia", "despesa", f"{mes}-05", fat_ids[ids["Conta de Luz"]]))
    con.execute("INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,?)",
                ("Internet Fibra", 99, "Assinatura", "despesa", f"{mes}-20", fat_ids[ids["Internet"]]))

    # Transações diretas (sem fatura)
    for desc,val,cat,tipo,dt in [
        ("Salário",4800,"Outros","receita",f"{mes}-05"),
        ("Freelance",900,"Outros","receita",f"{mes}-12"),
        ("Mercado (dinheiro)",150,"Alimentação","despesa",f"{mes}-10"),
        ("Transporte público",80,"Transporte","despesa",f"{mes}-15"),
    ]:
        con.execute("INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,NULL)",
                    (desc, val, cat, tipo, dt))

    # Fatura próximo mês (Nubank) — já lançada p/ demonstrar previsão
    venc_prox = f"{ano}-{m+2:02d}-10" if m < 11 else f"{ano+1}-01-10"
    con.execute("INSERT OR IGNORE INTO faturas (conta_id,mes_referencia,data_vencimento,status) VALUES (?,?,?,?)",
                (ids["Nubank"], prox_m, venc_prox, "aberta"))
    fid_prox = con.execute("SELECT id FROM faturas WHERE conta_id=? AND mes_referencia=?",
                           (ids["Nubank"], prox_m)).fetchone()["id"]
    con.execute("INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,?)",
                ("Assinatura Adobe", 180, "Assinatura", "despesa", f"{prox_m}-01", fid_prox))

    con.commit(); con.close()

# ── Helpers ───────────────────────────────────────────────────────────────────
def _faturas_do_mes(con, mes):
    """Retorna faturas com seus totais para um mes_referencia."""
    cores = _get_cores(con)
    faturas = con.execute("""
        SELECT f.id, f.mes_referencia, f.data_vencimento, f.status,
               c.id conta_id, c.nome, c.vencimento, c.cor, c.limite
        FROM faturas f JOIN contas c ON f.conta_id=c.id
        WHERE f.mes_referencia=? ORDER BY f.data_vencimento, c.nome
    """, (mes,)).fetchall()

    result = []
    for f in faturas:
        txs = con.execute(
            "SELECT id,descricao,valor,categoria,data FROM transacoes WHERE fatura_id=? ORDER BY data",
            (f["id"],)).fetchall()
        total = sum(t["valor"] for t in txs)
        result.append({
            "id": f["id"], "nome": f["nome"], "conta_id": f["conta_id"],
            "mes_referencia": f["mes_referencia"],
            "data_vencimento": f["data_vencimento"],
            "vencimento_dia": f["vencimento"],
            "status": f["status"], "total": total, "limite": f["limite"],
            "cor": f["cor"],
            "transacoes": [{"id":t["id"],"desc":t["descricao"],"val":t["valor"],
                            "cat":t["categoria"],"dt":t["data"],
                            "cor":cores.get(t["categoria"],"#9ca3af")} for t in txs],
        })
    return result

# ── Health ────────────────────────────────────────────────────────────────────
@app.route("/api/health")
def health(): return jsonify({"status":"ok"})

# ── Dashboard ─────────────────────────────────────────────────────────────────
@app.route("/api/dashboard")
def api_dashboard():
    mes = request.args.get("mes", date.today().strftime("%Y-%m"))
    con = db()
    cores = _get_cores(con)
    renda_r = con.execute("SELECT valor FROM configuracoes WHERE chave='renda'").fetchone()
    renda   = float(renda_r["valor"]) if renda_r else 0

    # Transações diretas (sem fatura) do mês
    txs_dir = con.execute(
        "SELECT * FROM transacoes WHERE data LIKE ? AND fatura_id IS NULL ORDER BY data DESC",
        (f"{mes}%",)).fetchall()
    receitas = sum(r["valor"] for r in txs_dir if r["tipo"]=="receita")
    desp_dir = sum(r["valor"] for r in txs_dir if r["tipo"]=="despesa")

    # Faturas com competência neste mês
    faturas = _faturas_do_mes(con, mes)
    desp_fat = sum(f["total"] for f in faturas)

    despesas = desp_dir + desp_fat

    # Categorias consolidadas
    cat_map = defaultdict(float)
    for r in txs_dir:
        if r["tipo"]=="despesa": cat_map[r["categoria"]] += r["valor"]
    for f in faturas:
        for t in f["transacoes"]: cat_map[t["cat"]] += t["val"]

    # Evolução (últimos 6 meses — transações diretas + faturas por competência)
    resumo_raw = con.execute("""
        SELECT substr(data,1,7) m,
               SUM(CASE WHEN tipo='receita' AND fatura_id IS NULL THEN valor ELSE 0 END) rec,
               SUM(CASE WHEN tipo='despesa' AND fatura_id IS NULL THEN valor ELSE 0 END) desp
        FROM transacoes GROUP BY 1 ORDER BY 1 DESC LIMIT 6
    """).fetchall()
    fat_por_mes = {}
    for r in con.execute("""
        SELECT f.mes_referencia m, SUM(t.valor) total
        FROM transacoes t JOIN faturas f ON t.fatura_id=f.id
        GROUP BY f.mes_referencia ORDER BY 1 DESC LIMIT 6
    """).fetchall():
        fat_por_mes[r["m"]] = r["total"]
    all_m = sorted(set([r["m"] for r in resumo_raw]+list(fat_por_mes.keys())), reverse=True)[:6]
    resumo_map = {r["m"]:{"rec": r["rec"] or 0, "desp": r["desp"] or 0} for r in resumo_raw}
    resumo = [{"mes":m,
               "rec":  resumo_map.get(m,{}).get("rec",0),
               "desp": resumo_map.get(m,{}).get("desp",0) + fat_por_mes.get(m,0)}
              for m in reversed(all_m)]

    # Últimos lançamentos (diretos + vinculados)
    ultimas_all = con.execute("""
        SELECT t.descricao, t.valor, t.categoria, t.tipo, t.data,
               c.nome conta_nome
        FROM transacoes t
        LEFT JOIN faturas f ON t.fatura_id=f.id
        LEFT JOIN contas c ON f.conta_id=c.id
        WHERE (t.data LIKE ? AND t.fatura_id IS NULL)
           OR (f.mes_referencia=? AND t.tipo='despesa')
        ORDER BY t.data DESC LIMIT 8
    """, (f"{mes}%", mes)).fetchall()

    con.close()
    return jsonify({
        "receitas":receitas,"despesas":despesas,"saldo":receitas-despesas,"renda":renda,
        "desp_dir":desp_dir,"desp_fat":desp_fat,
        "cat_desp":[{"cat":k,"val":v,"cor":cores.get(k,"#9ca3af")}
                    for k,v in sorted(cat_map.items(),key=lambda x:x[1],reverse=True)],
        "resumo":resumo,
        "faturas":faturas,
        "ultimas":[{"desc":r["descricao"],"val":r["valor"],"cat":r["categoria"],
                    "tipo":r["tipo"],"dt":r["data"],"origem":r["conta_nome"] or "direto",
                    "cor":cores.get(r["categoria"],"#9ca3af")} for r in ultimas_all],
    })

@app.route("/api/renda", methods=["POST"])
def api_renda():
    v=request.json.get("valor",0); con=db()
    con.execute("INSERT OR REPLACE INTO configuracoes (chave,valor) VALUES ('renda',?)",(str(v),))
    con.commit(); con.close(); return jsonify({"ok":True})

# ── Lançamentos ───────────────────────────────────────────────────────────────
@app.route("/api/lancamentos")
def api_lancamentos():
    mes = request.args.get("mes", date.today().strftime("%Y-%m"))
    con = db()
    cores = _get_cores(con)
    cats  = _get_cats(con)
    contas= [{"id":r["id"],"nome":r["nome"],"cor":r["cor"],"vencimento":r["vencimento"]}
             for r in con.execute("SELECT * FROM contas ORDER BY nome").fetchall()]

    # Transações diretas do mês
    txs_dir = con.execute(
        "SELECT * FROM transacoes WHERE data LIKE ? AND fatura_id IS NULL ORDER BY data DESC",
        (f"{mes}%",)).fetchall()

    # Faturas com competência neste mês
    faturas = _faturas_do_mes(con, mes)

    # Contas sem fatura neste mês
    fat_conta_ids = {f["conta_id"] for f in faturas}
    sem_fatura = [c for c in contas if c["id"] not in fat_conta_ids]

    con.close()
    return jsonify({
        "transacoes": [{"id":r["id"],"desc":r["descricao"],"val":r["valor"],"cat":r["categoria"],
                        "tipo":r["tipo"],"dt":r["data"],"cor":cores.get(r["categoria"],"#9ca3af")} for r in txs_dir],
        "faturas":    faturas,
        "sem_fatura": sem_fatura,
        "categorias": cats,
        "contas":     contas,
    })

# CRUD transações
@app.route("/api/transacoes", methods=["POST"])
def add_transacao():
    d=request.json; con=db()
    fatura_id = d.get("fatura_id") or None
    con.execute("INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,?)",
                (d["desc"],d["valor"],d["cat"],d["tipo"],d["data"],fatura_id))
    con.commit(); con.close(); return jsonify({"ok":True})

@app.route("/api/transacoes/<int:tid>", methods=["DELETE"])
def del_transacao(tid):
    con=db(); con.execute("DELETE FROM transacoes WHERE id=?",(tid,)); con.commit(); con.close()
    return jsonify({"ok":True})

@app.route("/api/transacoes/<int:tid>", methods=["PUT"])
def upd_transacao(tid):
    d=request.json; con=db()
    fatura_id = d.get("fatura_id") or None
    con.execute("UPDATE transacoes SET descricao=?,valor=?,categoria=?,tipo=?,data=?,fatura_id=? WHERE id=?",
                (d["desc"],d["valor"],d["cat"],d["tipo"],d["data"],fatura_id,tid))
    con.commit(); con.close(); return jsonify({"ok":True})

# CRUD faturas
@app.route("/api/faturas", methods=["POST"])
def criar_fatura():
    d=request.json; con=db()
    mes = d["mes_referencia"]
    data_venc = d.get("data_vencimento")
    if not data_venc:
        conta = con.execute("SELECT vencimento FROM contas WHERE id=?", (d["conta_id"],)).fetchone()
        if conta:
            ano, m = int(mes[:4]), int(mes[5:])
            vm = m+1 if m < 12 else 1
            vy = ano if m < 12 else ano+1
            data_venc = f"{vy}-{vm:02d}-{conta['vencimento']:02d}"
    # UPSERT — garante idempotência mesmo com múltiplos workers
    con.execute("""
        INSERT INTO faturas (conta_id,mes_referencia,data_vencimento,status)
        VALUES (?,?,?,?)
        ON CONFLICT(conta_id,mes_referencia) DO NOTHING
    """, (d["conta_id"], mes, data_venc, d.get("status","aberta")))
    con.commit()
    row = con.execute("SELECT id FROM faturas WHERE conta_id=? AND mes_referencia=?",
                      (d["conta_id"], mes)).fetchone()
    con.close()
    if not row:
        return jsonify({"ok":False,"err":"Erro ao criar fatura"}), 500
    return jsonify({"ok":True,"fatura_id":row["id"]})

@app.route("/api/faturas/<int:fid>", methods=["PATCH"])
def upd_fatura(fid):
    d=request.json; con=db()
    fields, vals = [], []
    if "status" in d:        fields.append("status=?");        vals.append(d["status"])
    if "data_vencimento" in d: fields.append("data_vencimento=?"); vals.append(d["data_vencimento"])
    if fields:
        vals.append(fid)
        con.execute(f"UPDATE faturas SET {','.join(fields)} WHERE id=?", vals)
        con.commit()
    con.close(); return jsonify({"ok":True})

@app.route("/api/faturas/<int:fid>", methods=["DELETE"])
def del_fatura(fid):
    con=db(); con.execute("DELETE FROM faturas WHERE id=?",(fid,)); con.commit(); con.close()
    return jsonify({"ok":True})

# ── Previsão ──────────────────────────────────────────────────────────────────
@app.route("/api/previsao")
def api_previsao():
    mes = request.args.get("mes", date.today().strftime("%Y-%m"))
    con = db()
    cores = _get_cores(con)

    # Meses futuros com transações diretas
    meses_tx = {r[0] for r in con.execute(
        "SELECT DISTINCT substr(data,1,7) FROM transacoes WHERE substr(data,1,7)>? AND fatura_id IS NULL",
        (mes,)).fetchall()}

    # Meses futuros com faturas
    meses_fat = {r[0] for r in con.execute(
        "SELECT DISTINCT mes_referencia FROM faturas WHERE mes_referencia>?", (mes,)).fetchall()}

    todos_meses = sorted(meses_tx | meses_fat)

    resultado = []
    for m in todos_meses:
        txs_dir = con.execute(
            "SELECT valor, tipo FROM transacoes WHERE data LIKE ? AND fatura_id IS NULL", (f"{m}%",)).fetchall()
        receitas = sum(r["valor"] for r in txs_dir if r["tipo"]=="receita")
        desp_dir = sum(r["valor"] for r in txs_dir if r["tipo"]=="despesa")

        faturas = _faturas_do_mes(con, m)
        desp_fat = sum(f["total"] for f in faturas)

        # Ordenar faturas por data_vencimento
        faturas_sorted = sorted(
            [f for f in faturas if f["total"] > 0 or f["status"]],
            key=lambda f: f["data_vencimento"] or "9999-99-99"
        )

        resultado.append({
            "mes":            m,
            "receitas":       receitas,
            "desp_dir":       desp_dir,
            "desp_fat":       desp_fat,
            "total_desp":     desp_dir + desp_fat,
            "saldo_previsto": receitas - desp_dir - desp_fat,
            "faturas": [{
                "nome":           f["nome"],
                "cor":            f["cor"],
                "status":         f["status"],
                "total":          f["total"],
                "data_vencimento":f["data_vencimento"],
                "n_itens":        len(f["transacoes"]),
            } for f in faturas_sorted],
        })

    con.close()
    return jsonify(resultado)

# ── Relatório ─────────────────────────────────────────────────────────────────
@app.route("/api/relatorio")
def api_relatorio():
    mes = request.args.get("mes", date.today().strftime("%Y-%m"))
    con = db()
    cores  = _get_cores(con)
    renda_r= con.execute("SELECT valor FROM configuracoes WHERE chave='renda'").fetchone()
    renda  = float(renda_r["valor"]) if renda_r else 0

    txs_dir = con.execute(
        "SELECT * FROM transacoes WHERE data LIKE ? AND fatura_id IS NULL ORDER BY data DESC",
        (f"{mes}%",)).fetchall()
    receitas = sum(r["valor"] for r in txs_dir if r["tipo"]=="receita")
    desp_dir = sum(r["valor"] for r in txs_dir if r["tipo"]=="despesa")

    cat_dir = defaultdict(float)
    for r in txs_dir:
        if r["tipo"]=="despesa": cat_dir[r["categoria"]] += r["valor"]

    faturas  = _faturas_do_mes(con, mes)
    desp_fat = sum(f["total"] for f in faturas)
    cat_fat  = defaultdict(float)
    for f in faturas:
        for t in f["transacoes"]: cat_fat[t["cat"]] += t["val"]

    con.close()
    return jsonify({
        "mes":mes,"receitas":receitas,"despesas":desp_dir+desp_fat,
        "saldo":receitas-desp_dir-desp_fat,"renda":renda,"n_txs":len(txs_dir),
        "desp_dir":desp_dir,"desp_fat":desp_fat,
        "txs_despesas":[{"id":r["id"],"desc":r["descricao"],"val":r["valor"],"cat":r["categoria"],"dt":r["data"],"cor":cores.get(r["categoria"],"#9ca3af")} for r in txs_dir if r["tipo"]=="despesa"],
        "txs_receitas": [{"id":r["id"],"desc":r["descricao"],"val":r["valor"],"cat":r["categoria"],"dt":r["data"],"cor":cores.get(r["categoria"],"#9ca3af")} for r in txs_dir if r["tipo"]=="receita"],
        "cat_dir":[{"cat":k,"val":v,"cor":cores.get(k,"#9ca3af")} for k,v in sorted(cat_dir.items(),key=lambda x:x[1],reverse=True)],
        "faturas":faturas,
        "cat_fat":[{"cat":k,"val":v,"cor":cores.get(k,"#9ca3af")} for k,v in sorted(cat_fat.items(),key=lambda x:x[1],reverse=True)],
    })

@app.route("/api/relatorio/excel")
def export_excel():
    mes = request.args.get("mes", date.today().strftime("%Y-%m"))
    con = db()
    cores  = _get_cores(con)
    renda_r= con.execute("SELECT valor FROM configuracoes WHERE chave='renda'").fetchone()
    renda  = float(renda_r["valor"]) if renda_r else 0
    txs_dir= con.execute("SELECT * FROM transacoes WHERE data LIKE ? AND fatura_id IS NULL ORDER BY data",(f"{mes}%",)).fetchall()
    faturas= _faturas_do_mes(con, mes)
    con.close()

    receitas = sum(r["valor"] for r in txs_dir if r["tipo"]=="receita")
    desp_dir = sum(r["valor"] for r in txs_dir if r["tipo"]=="despesa")
    desp_fat = sum(f["total"] for f in faturas)
    cat_dir  = defaultdict(float)
    cat_fat  = defaultdict(float)
    for r in txs_dir:
        if r["tipo"]=="despesa": cat_dir[r["categoria"]] += r["valor"]
    for f in faturas:
        for t in f["transacoes"]: cat_fat[t["cat"]] += t["val"]

    wb=openpyxl.Workbook()
    hf =Font(bold=True,color="FFFFFF",size=11)
    hfl=PatternFill("solid",fgColor="4F46E5")
    thin=Side(style="thin",color="E4E7EC")
    brd=Border(left=thin,right=thin,top=thin,bottom=thin)
    ctr=Alignment(horizontal="center",vertical="center")
    rt =Alignment(horizontal="right",vertical="center")
    mfmt='R$ #.##0,00'
    def head(ws,hs):
        ws.append(hs)
        for i in range(1,len(hs)+1):
            c=ws.cell(1,i);c.font=hf;c.fill=hfl;c.border=brd;c.alignment=ctr
        ws.row_dimensions[1].height=22
    def mr(ws,r,c): ws.cell(r,c).number_format=mfmt; ws.cell(r,c).alignment=rt

    ws=wb.active;ws.title="Resumo";ws.sheet_view.showGridLines=False
    head(ws,["Métrica","Valor"])
    for k,v in [("Período",mes),("Renda",renda),("Receitas",receitas),
                ("Gastos diretos",desp_dir),("Faturas/boletos",desp_fat),
                ("Total despesas",desp_dir+desp_fat),("Saldo",receitas-desp_dir-desp_fat),
                ("Comprometimento",f"{(desp_dir+desp_fat)/renda*100:.1f}%" if renda else "N/A")]:
        ws.append([k,v if isinstance(v,str) else None]);r=ws.max_row;ws.cell(r,1).border=brd
        if not isinstance(v,str): ws.cell(r,2).value=v;mr(ws,r,2)
        else: ws.cell(r,2).value=v;ws.cell(r,2).border=brd
    ws.column_dimensions["A"].width=26;ws.column_dimensions["B"].width=20

    wg=wb.create_sheet("Gastos Diretos");wg.sheet_view.showGridLines=False
    head(wg,["Data","Descrição","Categoria","Tipo","Valor"])
    for r in txs_dir:
        wg.append([r["data"],r["descricao"],r["categoria"],r["tipo"].capitalize(),r["valor"]]);rn=wg.max_row
        for c in range(1,6):wg.cell(rn,c).border=brd
        mr(wg,rn,5)
    for l,w in zip("ABCDE",[12,30,16,12,16]):wg.column_dimensions[l].width=w

    wf=wb.create_sheet("Faturas");wf.sheet_view.showGridLines=False
    head(wf,["Conta","Vencimento","Descrição","Categoria","Data","Valor"])
    for f in faturas:
        for t in f["transacoes"]:
            wf.append([f["nome"],f["data_vencimento"] or "",t["desc"],t["cat"],t["dt"],t["val"]]);rn=wf.max_row
            for c in range(1,7):wf.cell(rn,c).border=brd
            mr(wf,rn,6)
    for l,w in zip("ABCDEF",[22,14,28,16,12,16]):wf.column_dimensions[l].width=w

    wc=wb.create_sheet("Por Categoria");wc.sheet_view.showGridLines=False
    head(wc,["Categoria","Direto","Fatura","Total"])
    for cat in sorted(set(list(cat_dir.keys())+list(cat_fat.keys()))):
        d_=cat_dir.get(cat,0);f_=cat_fat.get(cat,0)
        wc.append([cat,d_,f_,d_+f_]);rn=wc.max_row
        for c in range(1,5):wc.cell(rn,c).border=brd
        for c in [2,3,4]:mr(wc,rn,c)
    for l,w in zip("ABCD",[20,18,18,18]):wc.column_dimensions[l].width=w

    buf=io.BytesIO();wb.save(buf);buf.seek(0)
    return send_file(buf,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True,download_name=f"bbmg_{mes}.xlsx")

# ── Categorias + Contas ───────────────────────────────────────────────────────
@app.route("/api/categorias")
def api_categorias():
    con=db()
    cats=con.execute("SELECT id,nome,cor FROM categorias ORDER BY nome").fetchall()
    result=[]
    for c in cats:
        subs=con.execute("SELECT id,nome FROM subcategorias WHERE cat_id=? ORDER BY nome",(c["id"],)).fetchall()
        result.append({"id":c["id"],"nome":c["nome"],"cor":c["cor"],"subs":[{"id":s["id"],"nome":s["nome"]} for s in subs]})
    con.close();return jsonify(result)

@app.route("/api/categorias",methods=["POST"])
def add_categoria():
    d=request.json;con=db()
    try:con.execute("INSERT INTO categorias (nome,cor) VALUES (?,?)",(d["nome"],d["cor"]));con.commit()
    except:con.close();return jsonify({"ok":False,"err":"Já existe"}),400
    con.close();return jsonify({"ok":True})

@app.route("/api/categorias/<int:cid>",methods=["PUT"])
def upd_categoria(cid):
    d=request.json;con=db()
    try:con.execute("UPDATE categorias SET nome=?,cor=? WHERE id=?",(d["nome"],d["cor"],cid));con.commit()
    except:con.close();return jsonify({"ok":False,"err":"Nome duplicado"}),400
    con.close();return jsonify({"ok":True})

@app.route("/api/categorias/<int:cid>",methods=["DELETE"])
def del_categoria(cid):
    con=db();con.execute("DELETE FROM categorias WHERE id=?",(cid,));con.commit();con.close()
    return jsonify({"ok":True})

@app.route("/api/subcategorias",methods=["POST"])
def add_sub():
    d=request.json;con=db()
    try:con.execute("INSERT INTO subcategorias (cat_id,nome) VALUES (?,?)",(d["cat_id"],d["nome"]));con.commit()
    except:con.close();return jsonify({"ok":False,"err":"Já existe"}),400
    con.close();return jsonify({"ok":True})

@app.route("/api/subcategorias/<int:sid>",methods=["PUT"])
def upd_sub(sid):
    d=request.json;con=db();con.execute("UPDATE subcategorias SET nome=? WHERE id=?",(d["nome"],sid));con.commit();con.close()
    return jsonify({"ok":True})

@app.route("/api/subcategorias/<int:sid>",methods=["DELETE"])
def del_sub(sid):
    con=db();con.execute("DELETE FROM subcategorias WHERE id=?",(sid,));con.commit();con.close()
    return jsonify({"ok":True})

@app.route("/api/contas")
def api_contas():
    con=db();rows=con.execute("SELECT * FROM contas ORDER BY nome").fetchall();con.close()
    return jsonify([{"id":r["id"],"nome":r["nome"],"vencimento":r["vencimento"],"limite":r["limite"],"cor":r["cor"]} for r in rows])

@app.route("/api/contas",methods=["POST"])
def add_conta():
    d=request.json;con=db()
    try:con.execute("INSERT INTO contas (nome,vencimento,limite,cor) VALUES (?,?,?,?)",(d["nome"],d["vencimento"],d["limite"],d["cor"]));con.commit()
    except:con.close();return jsonify({"ok":False,"err":"Já existe"}),400
    con.close();return jsonify({"ok":True})

@app.route("/api/contas/<int:cid>",methods=["PUT"])
def upd_conta(cid):
    d=request.json;con=db()
    try:con.execute("UPDATE contas SET nome=?,vencimento=?,limite=?,cor=? WHERE id=?",(d["nome"],d["vencimento"],d["limite"],d["cor"],cid));con.commit()
    except:con.close();return jsonify({"ok":False,"err":"Nome duplicado"}),400
    con.close();return jsonify({"ok":True})

@app.route("/api/contas/<int:cid>",methods=["DELETE"])
def del_conta(cid):
    con=db();con.execute("DELETE FROM contas WHERE id=?",(cid,));con.commit();con.close()
    return jsonify({"ok":True})

if __name__ == "__main__":
    from migrate import migrate
    migrate()
    init_db();seed_demo()
    app.run(host="0.0.0.0",port=8000,debug=False)
