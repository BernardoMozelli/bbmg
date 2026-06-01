"""
Migração do banco antigo para o novo modelo.
Executa automaticamente no startup se necessário.
"""
import sqlite3, os

DB = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "gastos.db")

def migrate():
    if not os.path.exists(DB):
        return  # banco novo, init_db já cria tudo certo

    con = sqlite3.connect(DB)
    con.execute("PRAGMA foreign_keys=OFF")

    # Checar quais colunas existem
    def cols(table):
        return {r[1] for r in con.execute(f"PRAGMA table_info({table})").fetchall()}

    changed = False

    # ── transacoes: adicionar fatura_id ──────────────────────────────────────
    if "fatura_id" not in cols("transacoes"):
        con.execute("ALTER TABLE transacoes ADD COLUMN fatura_id INTEGER REFERENCES faturas(id) ON DELETE SET NULL")
        print("[migrate] transacoes.fatura_id adicionado")
        changed = True

    # ── faturas: checar se tem o modelo antigo (coluna 'mes' e 'valor') ──────
    fat_cols = cols("faturas")

    if "mes_referencia" not in fat_cols:
        # Adicionar novas colunas
        con.execute("ALTER TABLE faturas ADD COLUMN mes_referencia TEXT")
        con.execute("ALTER TABLE faturas ADD COLUMN data_vencimento TEXT")
        print("[migrate] faturas.mes_referencia e data_vencimento adicionados")

        # Migrar dados: copiar 'mes' → 'mes_referencia' se existir
        if "mes" in fat_cols:
            con.execute("UPDATE faturas SET mes_referencia = mes WHERE mes_referencia IS NULL")
            print("[migrate] mes_referencia preenchido a partir de 'mes'")
        changed = True

    # ── itens_fatura: migrar para transacoes vinculadas ───────────────────────
    tables = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
    if "itens_fatura" in tables:
        # Checar se há itens não migrados
        n = con.execute("SELECT COUNT(*) FROM itens_fatura").fetchone()[0]
        if n > 0:
            # Buscar fatura para pegar mes_referencia e criar data
            itens = con.execute("SELECT * FROM itens_fatura").fetchall()
            cols_itens = [r[1] for r in con.execute("PRAGMA table_info(itens_fatura)").fetchall()]
            migrated = 0
            for row in itens:
                item = dict(zip(cols_itens, row))
                fid = item["fatura_id"]
                fat = con.execute("SELECT mes_referencia FROM faturas WHERE id=?", (fid,)).fetchone()
                if not fat:
                    continue
                mes_ref = fat[0] or ""
                dt = f"{mes_ref}-01" if mes_ref else "2024-01-01"
                # Verificar se já foi migrado (evitar duplicata)
                existing = con.execute(
                    "SELECT id FROM transacoes WHERE fatura_id=? AND descricao=? AND valor=?",
                    (fid, item["descricao"], item["valor"])).fetchone()
                if not existing:
                    con.execute(
                        "INSERT INTO transacoes (descricao,valor,categoria,tipo,data,fatura_id) VALUES (?,?,?,?,?,?)",
                        (item["descricao"], item["valor"], item["categoria"], "despesa", dt, fid))
                    migrated += 1
            print(f"[migrate] {migrated} itens_fatura migrados para transacoes")
            changed = True

    if changed:
        con.commit()
        print("[migrate] Banco migrado com sucesso.")
    else:
        print("[migrate] Nenhuma migração necessária.")

    con.execute("PRAGMA foreign_keys=ON")
    con.close()

if __name__ == "__main__":
    migrate()
