#!/usr/bin/env python3
"""Controle de Chips de Dados Móveis - backend (somente biblioteca padrão do Python 3.8+).

Uso:  python servidor.py [porta]      (padrão: 8080)
Acesso inicial: usuário "admin" / senha "admin123"  -> TROQUE NO PRIMEIRO ACESSO.
"""
import csv, hashlib, io, json, os, re, secrets, sqlite3, sys, time, unicodedata, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xesc
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(BASE, "chips.db")
SESSOES = {}          # token -> (usuario, papel, expira)
TTL = 8 * 3600        # sessão de 8h

CAMPOS = ["categoria", "iccid", "numero_linha", "operadora", "plano", "franquia_mb", "uso_mb",
          "status", "dispositivo", "marca", "modelo", "serie", "imei", "id_terminal",
          "latitude", "longitude", "endereco", "cidade", "uf", "cliente", "responsavel", "observacoes"]
TEXTO_FILTRO = ["iccid", "numero_linha", "operadora", "plano", "status", "dispositivo", "marca", "modelo",
                "serie", "imei", "id_terminal", "endereco", "cidade", "uf", "cliente", "responsavel"]
# categoria: CELULAR (chip em aparelho celular) | TERMINAL (chip em terminal de pagamento)


def con():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c


def hash_senha(senha, sal):
    return hashlib.pbkdf2_hmac("sha256", senha.encode(), bytes.fromhex(sal), 200_000).hex()


def iniciar_db():
    c = con()
    c.executescript("""
    CREATE TABLE IF NOT EXISTS usuarios(usuario TEXT PRIMARY KEY, sal TEXT, hash TEXT, papel TEXT);
    CREATE TABLE IF NOT EXISTS chips(id INTEGER PRIMARY KEY AUTOINCREMENT, categoria TEXT NOT NULL,
      iccid TEXT UNIQUE NOT NULL, numero_linha TEXT, operadora TEXT, plano TEXT, franquia_mb REAL DEFAULT 0,
      uso_mb REAL DEFAULT 0, status TEXT DEFAULT 'Ativo', dispositivo TEXT, marca TEXT, modelo TEXT, serie TEXT,
      imei TEXT, id_terminal TEXT, latitude REAL, longitude REAL, endereco TEXT, cidade TEXT, uf TEXT,
      cliente TEXT, responsavel TEXT, observacoes TEXT, atualizado_em TEXT);
    CREATE TABLE IF NOT EXISTS historico(id INTEGER PRIMARY KEY AUTOINCREMENT, chip_id INTEGER, usuario TEXT,
      acao TEXT, quando TEXT);
    """)
    if not c.execute("SELECT 1 FROM usuarios").fetchone():
        sal = secrets.token_hex(16)
        c.execute("INSERT INTO usuarios VALUES(?,?,?,?)", ("admin", sal, hash_senha("admin123", sal), "admin"))
    c.commit(); c.close()


def agora():
    return time.strftime("%Y-%m-%d %H:%M:%S")


def consulta_chips(q):
    """Monta o WHERE a partir dos filtros recebidos (todos combinam com AND)."""
    onde, p = [], []
    g = lambda k: (q.get(k, [""])[0]).strip()
    if g("categoria"): onde.append("categoria=?"); p.append(g("categoria"))
    for k in TEXTO_FILTRO:
        if g(k): onde.append(f"{k} LIKE ?"); p.append(f"%{g(k)}%")
    if g("busca"):
        onde.append("(" + " OR ".join(f"{k} LIKE ?" for k in TEXTO_FILTRO + ["observacoes"]) + ")")
        p += [f"%{g('busca')}%"] * (len(TEXTO_FILTRO) + 1)
    if g("uso_min"):  # % da franquia consumida
        onde.append("franquia_mb>0 AND uso_mb*100.0/franquia_mb>=?"); p.append(float(g("uso_min")))
    if g("sem_local") == "1": onde.append("(latitude IS NULL OR longitude IS NULL)")
    sql = "SELECT * FROM chips" + (" WHERE " + " AND ".join(onde) if onde else "") + " ORDER BY id DESC"
    return sql, p


def limpar(d):
    r = {k: d.get(k) for k in CAMPOS}
    r["categoria"] = "TERMINAL" if str(r["categoria"]).upper().startswith("T") else "CELULAR"
    for k in ("franquia_mb", "uso_mb", "latitude", "longitude"):
        r[k] = float(r[k]) if r[k] not in (None, "") else (0 if "mb" in k else None)
    r["status"] = r["status"] or "Ativo"
    r["dispositivo"] = r["dispositivo"] or ("Terminal de pagamento" if r["categoria"] == "TERMINAL" else "Celular")
    if not r["iccid"]: raise ValueError("ICCID é obrigatório")
    return r


# ------------------------- IMPORTAÇÃO EM LOTE (CSV / EXCEL) -------------------------
LIMITE_BYTES = 10 * 1024 * 1024
LIMITE_LINHAS = 20000
NUMERICOS = ("franquia_mb", "uso_mb", "latitude", "longitude")
STATUS_OK = {"ativo": "Ativo", "suspenso": "Suspenso", "cancelado": "Cancelado", "estoque": "Estoque"}
ALIAS = {k: k for k in CAMPOS}
ALIAS.update({"tipo": "categoria", "tipo_de_uso": "categoria", "linha": "numero_linha", "numero": "numero_linha",
              "telefone": "numero_linha", "n_de_serie": "serie", "no_de_serie": "serie", "numero_de_serie": "serie",
              "n_serie": "serie", "franquia": "franquia_mb", "uso": "uso_mb", "consumo": "uso_mb",
              "id_do_terminal": "id_terminal", "terminal": "id_terminal", "lat": "latitude", "lng": "longitude",
              "long": "longitude", "lon": "longitude", "obs": "observacoes", "observacao": "observacoes"})
IGNORAR_SILENCIO = {"id", "atualizado_em"}   # colunas presentes no CSV exportado


def norm(t):
    t = unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "_", t).strip("_")


def ler_csv(dados):
    for enc in ("utf-8-sig", "cp1252"):
        try: txt = dados.decode(enc); break
        except UnicodeDecodeError: continue
    primeira = next((l for l in txt.splitlines() if l.strip()), "")
    delim = max(";,\t", key=primeira.count)
    return [(n, r) for n, r in enumerate(csv.reader(io.StringIO(txt), delimiter=delim), 1)]


def ler_xlsx(dados):
    M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    z = zipfile.ZipFile(io.BytesIO(dados))
    nomes = z.namelist()
    comp = []
    if "xl/sharedStrings.xml" in nomes:
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(M + "si"):
            comp.append("".join(t.text or "" for t in si.iter(M + "t")))
    alvo = None  # primeira aba, na ordem do arquivo
    try:
        rid = ET.fromstring(z.read("xl/workbook.xml")).find(f"{M}sheets/{M}sheet").get(R)
        for rel in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
            if rel.get("Id") == rid:
                t = rel.get("Target"); alvo = t.lstrip("/") if t.startswith("/") else "xl/" + t
    except Exception:
        pass
    if alvo not in nomes:
        alvo = next((n for n in sorted(nomes) if n.startswith("xl/worksheets/sheet")), None)
    if not alvo: raise ValueError("Não encontrei nenhuma planilha dentro do arquivo Excel")
    linhas = []
    for row in ET.fromstring(z.read(alvo)).iter(M + "row"):
        vals = {}
        for c in row.iter(M + "c"):
            letras = re.match(r"[A-Z]+", c.get("r", "")).group(); col = 0
            for ch in letras: col = col * 26 + ord(ch) - 64
            t, v = c.get("t"), c.find(M + "v")
            if t == "inlineStr": x = "".join(e.text or "" for e in c.iter(M + "t"))
            elif v is None or v.text is None: x = ""
            elif t == "s": x = comp[int(v.text)]
            elif t == "b": x = "1" if v.text == "1" else "0"
            elif t in ("str", "e"): x = v.text
            else:
                x = v.text
                try:
                    f = float(x)
                    if f == int(f) and abs(f) < 1e15: x = str(int(f))
                except ValueError: pass
            vals[col - 1] = x
        n = int(row.get("r", len(linhas) + 1))
        linhas.append((n, [vals.get(i, "") for i in range(max(vals) + 1)] if vals else []))
    return linhas


def num_br(v):
    v = v.strip().replace(" ", "")
    if "," in v: v = v.replace(".", "").replace(",", ".")
    return v


def importar(c, usuario, dados, nome, simular, dup):
    if not dados: raise ValueError("Arquivo vazio")
    if nome.lower().endswith(".xls"):
        raise ValueError("Arquivo .xls (Excel antigo) não é suportado. Salve como .xlsx ou .csv e envie novamente.")
    try:
        linhas = ler_xlsx(dados) if dados[:2] == b"PK" else ler_csv(dados)
    except zipfile.BadZipFile:
        raise ValueError("Não foi possível abrir o arquivo Excel (arquivo corrompido?)")
    except ET.ParseError:
        raise ValueError("Conteúdo da planilha inválido")
    linhas = [(n, r) for n, r in linhas if any(str(x).strip() for x in r)]
    if not linhas: raise ValueError("A planilha não tem dados")
    if len(linhas) - 1 > LIMITE_LINHAS: raise ValueError(f"Limite de {LIMITE_LINHAS} linhas por importação excedido")
    cab = [ALIAS.get(norm(h)) for h in linhas[0][1]]
    if "iccid" not in cab:
        raise ValueError("Coluna ICCID não encontrada. A primeira linha deve conter os nomes das colunas (use o modelo).")
    ign = [str(h).strip() for h, k in zip(linhas[0][1], cab)
           if not k and str(h).strip() and norm(h) not in IGNORAR_SILENCIO]
    presentes = {k for k in cab if k}
    existentes = {r[0] for r in c.execute("SELECT iccid FROM chips")}
    vistos, novos, atual, erros, pulados = {}, [], [], [], 0
    for num, vals in linhas[1:]:
        d = {k: str(vals[i]).strip() for i, k in enumerate(cab) if k and i < len(vals)}
        try:
            ic = d.get("iccid", "")
            if re.fullmatch(r"\d+([.,]\d+)?[eE][+-]?\d+", ic):
                raise ValueError("ICCID em notação científica — formate a coluna como Texto no Excel e digite novamente")
            if d.get("status"):
                if d["status"].lower() not in STATUS_OK: raise ValueError(f"Status inválido: {d['status']} (use Ativo, Suspenso, Cancelado ou Estoque)")
                d["status"] = STATUS_OK[d["status"].lower()]
            for k in NUMERICOS:
                if d.get(k):
                    try: d[k] = float(num_br(d[k]))
                    except ValueError: raise ValueError(f"Valor numérico inválido em {k}: {d[k]}")
            if d.get("latitude") not in (None, "") and not -90 <= d["latitude"] <= 90: raise ValueError("Latitude fora do intervalo (-90 a 90)")
            if d.get("longitude") not in (None, "") and not -180 <= d["longitude"] <= 180: raise ValueError("Longitude fora do intervalo (-180 a 180)")
            r = limpar(d)
            if r["iccid"] in vistos: raise ValueError(f"ICCID repetido na planilha (já na linha {vistos[r['iccid']]})")
            vistos[r["iccid"]] = num
        except ValueError as e:
            erros.append({"linha": num, "iccid": d.get("iccid", ""), "erro": str(e)}); continue
        if r["iccid"] in existentes:
            if dup == "atualizar": atual.append(r)
            else: pulados += 1
        else:
            novos.append(r)
    if not simular:
        quando = agora()
        for r in novos:
            r["atualizado_em"] = quando
            cur = c.execute(f"INSERT INTO chips({','.join(r)}) VALUES({','.join('?'*len(r))})", list(r.values()))
            c.execute("INSERT INTO historico(chip_id,usuario,acao,quando) VALUES(?,?,?,?)",
                      (cur.lastrowid, usuario, "Cadastrado (importação em lote)", quando))
        for r in atual:   # atualiza só as colunas que vieram na planilha
            cols = [k for k in r if k in presentes and k != "iccid"] + ["atualizado_em"]
            r["atualizado_em"] = quando
            c.execute(f"UPDATE chips SET {','.join(k+'=?' for k in cols)} WHERE iccid=?", [r[k] for k in cols] + [r["iccid"]])
            i = c.execute("SELECT id FROM chips WHERE iccid=?", (r["iccid"],)).fetchone()[0]
            c.execute("INSERT INTO historico(chip_id,usuario,acao,quando) VALUES(?,?,?,?)",
                      (i, usuario, "Atualizado (importação em lote)", quando))
        c.commit()
    return {"simulado": simular, "total": len(linhas) - 1, "novos": len(novos), "atualizados": len(atual),
            "ignorados": pulados, "erros": erros[:500], "total_erros": len(erros), "colunas_ignoradas": ign}


def gerar_xlsx(abas):
    """Cria um .xlsx mínimo (texto puro, para o Excel não estragar ICCID). abas = [(nome, [[valores]])]"""
    def col(i):
        s, i = "", i + 1
        while i: i, r = divmod(i - 1, 26); s = chr(65 + r) + s
        return s
    def folha(ls):
        rs = "".join(f'<row r="{n}">' + "".join(
            f'<c r="{col(j)}{n}" t="inlineStr"><is><t xml:space="preserve">{xesc(str(v))}</t></is></c>'
            for j, v in enumerate(l)) + "</row>" for n, l in enumerate(ls, 1))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/'
                f'spreadsheetml/2006/main"><sheetData>{rs}</sheetData></worksheet>')
    H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                             for i in range(1, len(abas) + 1)) + '</Types>')
        z.writestr("_rels/.rels", H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", H + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + "".join(f'<sheet name="{xesc(n)}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _) in enumerate(abas, 1)) + '</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                             for i in range(1, len(abas) + 1)) + '</Relationships>')
        for i, (_, ls) in enumerate(abas, 1): z.writestr(f"xl/worksheets/sheet{i}.xml", folha(ls))
    return out.getvalue()


INSTRUCOES = [["Como preencher (a aba 'Chips' é a que será importada)"],
              ["Apenas ICCID é obrigatório. Deixe em branco o que não souber."],
              ["categoria: CELULAR ou TERMINAL (vazio = CELULAR)"],
              ["status: Ativo, Suspenso, Cancelado ou Estoque (vazio = Ativo)"],
              ["franquia_mb, uso_mb, latitude, longitude: números (aceita vírgula ou ponto decimal)"],
              ["Mantenha ICCID, linha, série e IMEI como TEXTO para o Excel não alterar os números."],
              ["Um ICCID que já existe no sistema é ignorado (ou atualizado, se o administrador escolher essa opção)."]]


class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass

    def enviar(self, cod, corpo, tipo="application/json; charset=utf-8", extra=None):
        b = corpo if isinstance(corpo, bytes) else (json.dumps(corpo, ensure_ascii=False).encode()
                                                    if tipo.startswith("application/json") else corpo.encode())
        self.send_response(cod)
        self.send_header("Content-Type", tipo); self.send_header("Content-Length", str(len(b)))
        for k, v in (extra or {}).items(): self.send_header(k, v)
        self.end_headers(); self.wfile.write(b)

    def sessao(self):
        t = self.headers.get("Authorization", "").replace("Bearer ", "") or parse_qs(urlparse(self.path).query).get("token", [""])[0]
        s = SESSOES.get(t)
        if s and s[2] > time.time(): return s
        return None

    def corpo(self):
        n = int(self.headers.get("Content-Length", 0))
        return json.loads(self.rfile.read(n) or b"{}")

    def bruto(self):
        n = int(self.headers.get("Content-Length", 0))
        if n > LIMITE_BYTES: raise ValueError("Arquivo maior que 10 MB")
        return self.rfile.read(n)

    def tratar(self, metodo):
        u = urlparse(self.path); rota = u.path; q = parse_qs(u.query)
        try:
            if metodo == "GET" and rota in ("/", "/index.html"):
                return self.enviar(200, open(os.path.join(BASE, "index.html"), "rb").read(), "text/html; charset=utf-8")
            if metodo == "POST" and rota == "/api/login":
                d = self.corpo(); c = con()
                r = c.execute("SELECT * FROM usuarios WHERE usuario=?", (d.get("usuario", ""),)).fetchone(); c.close()
                if not r or not secrets.compare_digest(r["hash"], hash_senha(d.get("senha", ""), r["sal"])):
                    return self.enviar(401, {"erro": "Usuário ou senha incorretos"})
                t = secrets.token_urlsafe(32); SESSOES[t] = (r["usuario"], r["papel"], time.time() + TTL)
                return self.enviar(200, {"token": t, "usuario": r["usuario"], "papel": r["papel"]})
            s = self.sessao()
            if not s: return self.enviar(401, {"erro": "Sessão expirada. Entre novamente."})
            usuario, papel = s[0], s[1]
            c = con()
            try:
                if metodo == "GET" and rota == "/api/chips":
                    sql, p = consulta_chips(q)
                    return self.enviar(200, [dict(r) for r in c.execute(sql, p)])
                if metodo == "GET" and rota == "/api/resumo":
                    r = c.execute("""SELECT categoria, COUNT(*) total, SUM(status='Ativo') ativos, SUM(uso_mb) uso,
                        SUM(franquia_mb>0 AND uso_mb>=franquia_mb*0.9) criticos FROM chips GROUP BY categoria""")
                    return self.enviar(200, [dict(x) for x in r])
                if metodo == "GET" and rota == "/api/filtros":
                    f = {k: [x[0] for x in c.execute(f"SELECT DISTINCT {k} FROM chips WHERE {k}<>'' AND {k} IS NOT NULL ORDER BY 1")]
                         for k in ("operadora", "marca", "modelo", "cidade", "uf", "status")}
                    return self.enviar(200, f)
                if metodo == "GET" and rota == "/api/exportar":
                    sql, p = consulta_chips(q); buf = io.StringIO(); w = csv.writer(buf, delimiter=";")
                    w.writerow(["id"] + CAMPOS + ["atualizado_em"])
                    for r in c.execute(sql, p): w.writerow([r["id"]] + [r[k] for k in CAMPOS] + [r["atualizado_em"]])
                    return self.enviar(200, "\ufeff" + buf.getvalue(), "text/csv; charset=utf-8",
                                       {"Content-Disposition": "attachment; filename=chips.csv"})
                if metodo == "GET" and rota.startswith("/api/historico/"):
                    r = c.execute("SELECT * FROM historico WHERE chip_id=? ORDER BY id DESC", (rota.split("/")[-1],))
                    return self.enviar(200, [dict(x) for x in r])
                if metodo == "POST" and rota == "/api/chips":
                    d = limpar(self.corpo()); d["atualizado_em"] = agora()
                    cur = c.execute(f"INSERT INTO chips({','.join(d)}) VALUES({','.join('?'*len(d))})", list(d.values()))
                    c.execute("INSERT INTO historico(chip_id,usuario,acao,quando) VALUES(?,?,?,?)", (cur.lastrowid, usuario, "Cadastrado", agora()))
                    c.commit(); return self.enviar(201, {"id": cur.lastrowid})
                if metodo == "PUT" and rota.startswith("/api/chips/"):
                    i = int(rota.split("/")[-1]); d = limpar(self.corpo()); d["atualizado_em"] = agora()
                    c.execute(f"UPDATE chips SET {','.join(k+'=?' for k in d)} WHERE id=?", list(d.values()) + [i])
                    c.execute("INSERT INTO historico(chip_id,usuario,acao,quando) VALUES(?,?,?,?)", (i, usuario, "Editado", agora()))
                    c.commit(); return self.enviar(200, {"ok": True})
                if metodo == "DELETE" and rota.startswith("/api/chips/"):
                    if papel != "admin": return self.enviar(403, {"erro": "Apenas administradores podem excluir"})
                    i = int(rota.split("/")[-1]); c.execute("DELETE FROM chips WHERE id=?", (i,))
                    c.execute("INSERT INTO historico(chip_id,usuario,acao,quando) VALUES(?,?,?,?)", (i, usuario, "Excluído", agora()))
                    c.commit(); return self.enviar(200, {"ok": True})
                if metodo == "GET" and rota == "/api/modelo":
                    if q.get("formato", ["csv"])[0] == "xlsx":
                        return self.enviar(200, gerar_xlsx([("Chips", [CAMPOS]), ("Instruções", INSTRUCOES)]),
                                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                           {"Content-Disposition": "attachment; filename=modelo_chips.xlsx"})
                    return self.enviar(200, "\ufeff" + ";".join(CAMPOS) + "\r\n", "text/csv; charset=utf-8",
                                       {"Content-Disposition": "attachment; filename=modelo_chips.csv"})
                if metodo == "POST" and rota == "/api/importar":
                    dup = q.get("duplicados", ["pular"])[0]
                    if dup == "atualizar" and papel != "admin":
                        return self.enviar(403, {"erro": "Apenas administradores podem atualizar chips existentes"})
                    res = importar(c, usuario, self.bruto(), q.get("nome", [""])[0], q.get("simular", ["1"])[0] != "0", dup)
                    return self.enviar(200, res)
                if metodo == "POST" and rota == "/api/usuarios":
                    if papel != "admin": return self.enviar(403, {"erro": "Apenas administradores"})
                    d = self.corpo(); sal = secrets.token_hex(16)
                    c.execute("INSERT OR REPLACE INTO usuarios VALUES(?,?,?,?)",
                              (d["usuario"], sal, hash_senha(d["senha"], sal), d.get("papel", "operador")))
                    c.commit(); return self.enviar(200, {"ok": True})
            finally:
                c.close()
            self.enviar(404, {"erro": "Rota não encontrada"})
        except sqlite3.IntegrityError:
            self.enviar(400, {"erro": "ICCID já cadastrado"})
        except (ValueError, KeyError) as e:
            self.enviar(400, {"erro": str(e)})
        except Exception as e:
            self.enviar(500, {"erro": f"Erro interno: {e}"})

    do_GET = lambda s: s.tratar("GET")
    do_POST = lambda s: s.tratar("POST")
    do_PUT = lambda s: s.tratar("PUT")
    do_DELETE = lambda s: s.tratar("DELETE")


if __name__ == "__main__":
    iniciar_db()
    inicial = int(sys.argv[1]) if len(sys.argv) > 1 else 8080
    srv = None
    # Tenta cada porta primeiro abrindo para a rede (0.0.0.0) e, se o Windows/firewall bloquear,
    # abre somente neste computador (127.0.0.1).
    for porta in list(range(inicial, inicial + 20)) + [5000, 8765, 9000, 49200]:
        for host in ("0.0.0.0", "127.0.0.1"):
            try:
                srv = ThreadingHTTPServer((host, porta), H)
                break
            except OSError:
                continue
        if srv:
            break
    if not srv:
        sys.exit("Não foi possível abrir nenhuma porta. Verifique antivírus/firewall ou execute como administrador.")
    print(f"\nControle de Chips rodando. Abra no navegador: http://localhost:{porta}")
    if host == "0.0.0.0":
        print(f"Outros computadores da rede: http://<IP-desta-máquina>:{porta}")
    else:
        print("Atenção: acesso liberado somente neste computador (a rede bloqueou o acesso externo).")
    print("Para encerrar, feche esta janela ou pressione Ctrl+C.")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor encerrado.")
    finally:
        srv.server_close()
