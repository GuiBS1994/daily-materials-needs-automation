import mysql.connector
import win32com.client as win32
from datetime import datetime, timedelta
from collections import defaultdict

conn = mysql.connector.connect(
    host="seu_host",
    port="sua_porta",
    user="seu_user",
    password="sua_senha",
    database="seu_banco"
)

cursor = conn.cursor(dictionary=True)
cursor_mov = conn.cursor(dictionary=True)

agora = datetime.now()
limite = agora + timedelta(hours=104)
h24 = agora - timedelta(hours=24)

DESTINATARIO = "seuemail@email.com.br"
ASSUNTO = f"Necessidade de MP - {agora.strftime('%d/%m/%Y %H:%M')}"

print(f"\nScript rodado em: {agora.strftime('%d/%m/%Y %H:%M')}")
print(f"Janela planejadas: até {limite.strftime('%d/%m/%Y %H:%M')} (+104h)")

# Larguras base (descrição será recalculada globalmente depois)
COL_W = {
    'cod': 140,
    'desc': 340,  # será ajustada globalmente
    'prop': 120,
    'um': 45,
    'tipo': 160,
    'num': 110,
    'aut': 130,
    'imp': 180,
}

def calc_table_w():
    return (
        COL_W['cod'] + COL_W['desc'] + COL_W['prop'] + COL_W['um'] +
        COL_W['tipo'] + COL_W['num'] * 4 + COL_W['aut'] + COL_W['imp']
    )

TABLE_W = calc_table_w()

# ── 1. material em movimento ────────────────────────────────────────────────
print("Calculando material em movimento...")

cursor_mov.execute("""
    SELECT
        se.produto         AS mp_id,
        op.id              AS op_id,
        op.produto         AS prod_id,
        SUM(se.quantidade) AS consumido
    FROM saida_estoque se
    INNER JOIN requisicao_estoque re ON se.referencia     = re.id
    INNER JOIN ordem_producao op     ON re.ordem_producao = op.id
    WHERE se.origem = 'requisicao_op'
      AND op.status IN (1, 2)
    GROUP BY se.produto, op.id, op.produto
""")
ops_ativas_raw = cursor_mov.fetchall()

cursor_mov.execute(f"""
    SELECT
        se.produto         AS mp_id,
        op.id              AS op_id,
        op.produto         AS prod_id,
        SUM(se.quantidade) AS consumido
    FROM saida_estoque se
    INNER JOIN requisicao_estoque re ON se.referencia     = re.id
    INNER JOIN ordem_producao op     ON re.ordem_producao = op.id
    WHERE se.origem       = 'requisicao_op'
      AND op.status       IN (3, 4)
      AND op.last_edit_on >= '{h24.strftime('%Y-%m-%d %H:%M:%S')}'
    GROUP BY se.produto, op.id, op.produto
""")
ops_fin_raw = cursor_mov.fetchall()

op_ids = set()
for r in ops_ativas_raw:
    op_ids.add(r["op_id"])
for r in ops_fin_raw:
    op_ids.add(r["op_id"])

produzido_por_op = {}
if op_ids:
    cursor_mov.execute("""
        SELECT codigo_op, COALESCE(SUM(quantidade),0) AS produzido
        FROM entrada_estoque
        WHERE movimentacao IS NULL
        GROUP BY codigo_op
    """)
    for r in cursor_mov.fetchall():
        produzido_por_op[r["codigo_op"]] = float(r["produzido"] or 0)

par_ids = set()
for r in ops_ativas_raw:
    par_ids.add((r["prod_id"], r["mp_id"]))
for r in ops_fin_raw:
    par_ids.add((r["prod_id"], r["mp_id"]))

bom_cache = {}
for prod_id, mp_id in par_ids:
    cursor_mov.execute(f"""
        SELECT quantidade
        FROM composicao_produto
        WHERE produto = {prod_id} AND composto = {mp_id}
        LIMIT 1
    """)
    bom = cursor_mov.fetchone()
    bom_cache[(prod_id, mp_id)] = float(bom["quantidade"] or 0) if bom else 0.0

movimento_por_mp = defaultdict(float)

for r in ops_ativas_raw:
    mp_id = r["mp_id"]
    consumido = float(r["consumido"] or 0)
    produzido = produzido_por_op.get(r["op_id"], 0.0)
    mp_peca = bom_cache.get((r["prod_id"], mp_id), 0.0)
    movimento_por_mp[mp_id] += consumido - (produzido * mp_peca)

for r in ops_fin_raw:
    mp_id = r["mp_id"]
    consumido = float(r["consumido"] or 0)
    produzido = produzido_por_op.get(r["op_id"], 0.0)
    mp_peca = bom_cache.get((r["prod_id"], mp_id), 0.0)
    sobra = consumido - (produzido * mp_peca)
    if sobra > 0:
        movimento_por_mp[mp_id] += sobra

# ── 2. simulação hora a hora ────────────────────────────────────────────────
print("Carregando OPs para simulação...")

cursor_mov.execute(f"""
    SELECT
        op.id,
        op.numero,
        op.status,
        op.quantidade,
        op.data_inicio,
        op.inicio_real,
        op.data_termino,
        p.codigo                              AS prod_codigo,
        p.nome                                AS prod_nome,
        cp.composto                           AS mp_id,
        CAST(cp.quantidade AS DECIMAL(15,6)) AS bom_qty,
        COALESCE(prod.produzido, 0)           AS produzido
    FROM ordem_producao op
    INNER JOIN produto p             ON p.id       = op.produto
    INNER JOIN composicao_produto cp ON cp.produto = op.produto
    LEFT JOIN (
        SELECT codigo_op, SUM(quantidade) AS produzido
        FROM entrada_estoque
        WHERE movimentacao IS NULL
        GROUP BY codigo_op
    ) prod ON prod.codigo_op = op.id
    WHERE op.status IN (0, 1, 2)
      AND op.data_termino >= '{agora.strftime('%Y-%m-%d %H:%M:%S')}'
    ORDER BY op.data_inicio ASC
""")
ops_simulacao = cursor_mov.fetchall()

ops_por_mp_sim = defaultdict(list)

for r in ops_simulacao:
    mp_id = r["mp_id"]
    status = r["status"]
    bom_qty = float(r["bom_qty"] or 0)
    produzido = float(r["produzido"] or 0)
    qtd = float(r["quantidade"] or 0)
    saldo = max(qtd - produzido, 0)
    termino = r["data_termino"]

    inicio = (r["inicio_real"] or r["data_inicio"]) if status == 2 else r["data_inicio"]

    if not inicio or not termino or termino <= agora:
        continue

    inicio_sim = max(inicio, agora)
    horas_rest = (termino - inicio_sim).total_seconds() / 3600
    horas_tot = (termino - inicio).total_seconds() / 3600
    if horas_tot <= 0 or horas_rest <= 0:
        continue

    taxa_hora = (saldo * bom_qty) / horas_rest

    ops_por_mp_sim[mp_id].append({
        "op_numero": r["numero"],
        "prod_codigo": r["prod_codigo"],
        "prod_nome": r["prod_nome"],
        "inicio_sim": inicio_sim,
        "termino": termino,
        "taxa_hora": taxa_hora,
        "status": status
    })

# ── 3. próxima OP por MP ─────────────────────────────────────────────────────
cursor_mov.execute(f"""
    SELECT
        cp.composto         AS mp_id,
        MIN(op.data_inicio) AS proxima_op
    FROM ordem_producao op
    INNER JOIN composicao_produto cp ON cp.produto = op.produto
    WHERE op.status IN (0, 1, 2)
      AND op.data_inicio >= '{agora.strftime('%Y-%m-%d %H:%M:%S')}'
    GROUP BY cp.composto
""")
proxima_op_por_mp = {}
for r in cursor_mov.fetchall():
    proxima_op_por_mp[r["mp_id"]] = r["proxima_op"]

# ── 4. autonomia ─────────────────────────────────────────────────────────────
def calcular_autonomia_grupo(mp_ids, disponivel_total):
    proximas = [proxima_op_por_mp[mid] for mid in mp_ids if mid in proxima_op_por_mp]
    proxima_op_dt = min(proximas) if proximas else None

    if disponivel_total <= 0:
        ops_agora = []
        for mp_id in mp_ids:
            for op in ops_por_mp_sim.get(mp_id, []):
                if op["inicio_sim"] <= agora <= op["termino"]:
                    ops_agora.append(op["prod_codigo"])
        return 0.0, list(dict.fromkeys(ops_agora)), proxima_op_dt

    all_ops_dict = {}
    for mp_id in mp_ids:
        for op in ops_por_mp_sim.get(mp_id, []):
            k = op["op_numero"]
            if k not in all_ops_dict:
                all_ops_dict[k] = dict(op)
            else:
                all_ops_dict[k]["taxa_hora"] += op["taxa_hora"]

    ops_list = list(all_ops_dict.values())
    if not ops_list:
        return None, [], proxima_op_dt

    estoque_sim = disponivel_total
    ruptura_h = None

    for h in range(104):
        momento = agora + timedelta(hours=h)
        consumo_h = sum(
            op["taxa_hora"]
            for op in ops_list
            if op["inicio_sim"] <= momento <= op["termino"]
        )
        if consumo_h <= 0:
            continue

        estoque_sim -= consumo_h
        if estoque_sim <= 0:
            sobra_antes = estoque_sim + consumo_h
            ruptura_h = h + (sobra_antes / consumo_h if consumo_h > 0 else 0)
            break

    if ruptura_h is None:
        return 104.0, [], proxima_op_dt

    ruptura_dt = agora + timedelta(hours=ruptura_h)
    impactados = []
    for mp_id in mp_ids:
        for op in ops_por_mp_sim.get(mp_id, []):
            if op["inicio_sim"] <= ruptura_dt <= op["termino"]:
                impactados.append(op["prod_codigo"])

    return ruptura_h, list(dict.fromkeys(impactados)), proxima_op_dt

def formatar_autonomia(autonomia_h, proxima_op_dt, impactados):
    imp_str = ", ".join(impactados) if impactados else "-"
    if autonomia_h is None or (isinstance(autonomia_h, float) and autonomia_h >= 104.0):
        return "SAIU OP", "-"
    if isinstance(autonomia_h, float) and autonomia_h <= 0:
        if proxima_op_dt:
            return proxima_op_dt.strftime("%d/%m/%y %H:%M"), imp_str
        return "SEM OP", "-"
    if isinstance(autonomia_h, float):
        return (agora + timedelta(hours=autonomia_h)).strftime("%d/%m/%y %H:%M"), imp_str
    return "SAIU OP", "-"

def deve_exibir_mp(restante_val):
    return restante_val < 0

def get_autonomia_sort_value(aut_str):
    if aut_str == "SAIU OP":
        return 999999999
    if aut_str == "SEM OP":
        return 9999999999
    try:
        return datetime.strptime(aut_str, "%d/%m/%y %H:%M").timestamp()
    except Exception:
        return 99999999999

# ── 5. query principal ───────────────────────────────────────────────────────
print("Carregando necessidades...\n")

cursor.execute("""
    SELECT
        p_mp.id,
        p_mp.codigo,
        p_mp.nome,
        COALESCE(p_mp.agrupador, 0) AS agrupador,
        COALESCE(pp.nome,    'N/A') AS propriedade,
        COALESCE(cf.apelido, '-')   AS cliente,
        COALESCE(um.nome,    '-')   AS unidade_medida,
        COALESCE(tp.nome,    'N/A') AS tipo_produto,
        SUM(
            CAST(cp.quantidade AS DECIMAL(15,6))
            * GREATEST(op.quantidade - COALESCE(prod.produzido, 0), 0)
        ) AS necessidade,
        COALESCE((
            SELECT SUM(e.quantidade)
            FROM estoque e
            WHERE e.produto = p_mp.id
        ), 0) AS estoque
    FROM ordem_producao op
    INNER JOIN composicao_produto cp   ON cp.produto  = op.produto
    INNER JOIN produto p_mp            ON p_mp.id     = cp.composto
    LEFT  JOIN propriedade_produto pp  ON pp.id       = p_mp.propriedade
    LEFT  JOIN tipo_produto tp         ON tp.id       = p_mp.tipo
    LEFT  JOIN unidade_medida um       ON um.id       = p_mp.unidade_medida
    LEFT  JOIN cliente_fornecedor cf   ON cf.id       = p_mp.cliente
    LEFT  JOIN (
        SELECT codigo_op, SUM(quantidade) AS produzido
        FROM entrada_estoque
        WHERE movimentacao IS NULL
        GROUP BY codigo_op
    ) prod ON prod.codigo_op = op.id
    WHERE (
        op.status = 2
        OR (op.status IN (0,1) AND op.data_inicio >= %(agora)s AND op.data_inicio <= %(limite)s)
    )
    GROUP BY
        p_mp.id, p_mp.codigo, p_mp.nome, p_mp.agrupador,
        pp.nome, cf.apelido, um.nome, tp.nome
""", {'agora': agora, 'limite': limite})

resultado = cursor.fetchall()

# ── 5.1 mapa de vínculos do agrupador (produto -> produto_agrupador) ───────
mapa_agrupador = defaultdict(set)
cursor_mov.execute("""
    SELECT produto, produto_agrupador
    FROM produto_agrupador
""")
for r in cursor_mov.fetchall():
    principal = r.get("produto")
    vinculado = r.get("produto_agrupador")
    if principal is not None and vinculado is not None:
        p = int(principal)
        v = int(vinculado)
        if p != v:
            mapa_agrupador[p].add(v)

# ── 5.2 itens base ───────────────────────────────────────────────────────────
itens_resultado = []
ids_resultado = set()

for row in resultado:
    mp_id = int(row['id'])
    necessidade = float(row['necessidade'] or 0)
    estoque = float(row['estoque'] or 0)
    mat_mov = float(movimento_por_mp.get(mp_id, 0))

    item = {
        'mp_id': mp_id,
        'codigo': row['codigo'],
        'nome': row['nome'],
        'prop': row['propriedade'],
        'cliente': row['cliente'],
        'um': row['unidade_medida'],
        'tipo': row['tipo_produto'],
        'agrupador': int(row.get('agrupador') or 0),
        'necessidade': necessidade,
        'estoque': estoque,
        'mat_mov': mat_mov
    }
    itens_resultado.append(item)
    ids_resultado.add(mp_id)

# ── 5.3 carregar linkados faltantes ─────────────────────────────────────────
ids_linkados = set()
for principal_id, vinculados in mapa_agrupador.items():
    if principal_id in ids_resultado:
        ids_linkados.update(vinculados)

ids_faltantes = sorted(ids_linkados - ids_resultado)
extras_por_id = {}

if ids_faltantes:
    placeholders = ",".join(["%s"] * len(ids_faltantes))

    cursor.execute(f"""
        SELECT
            p.id,
            p.codigo,
            p.nome,
            COALESCE(pp.nome, 'N/A') AS propriedade,
            COALESCE(um.nome, '-')   AS unidade_medida,
            COALESCE(tp.nome, 'N/A') AS tipo_produto
        FROM produto p
        LEFT JOIN propriedade_produto pp ON pp.id = p.propriedade
        LEFT JOIN unidade_medida um      ON um.id = p.unidade_medida
        LEFT JOIN tipo_produto tp        ON tp.id = p.tipo
        WHERE p.id IN ({placeholders})
    """, ids_faltantes)
    meta_faltantes = {int(r["id"]): r for r in cursor.fetchall()}

    cursor.execute(f"""
        SELECT produto AS mp_id, COALESCE(SUM(quantidade), 0) AS estoque
        FROM estoque
        WHERE produto IN ({placeholders})
        GROUP BY produto
    """, ids_faltantes)
    estoque_faltantes = {int(r["mp_id"]): float(r["estoque"] or 0) for r in cursor.fetchall()}

    for mid in ids_faltantes:
        m = meta_faltantes.get(mid, {})
        extras_por_id[mid] = {
            'mp_id': mid,
            'codigo': m.get('codigo', ''),
            'nome': m.get('nome', ''),
            'prop': m.get('propriedade', ''),
            'cliente': '-',
            'um': m.get('unidade_medida', ''),
            'tipo': m.get('tipo_produto', ''),
            'agrupador': 0,
            'necessidade': 0.0,
            'estoque': float(estoque_faltantes.get(mid, 0.0)),
            'mat_mov': float(movimento_por_mp.get(mid, 0.0))
        }

# ── 6. estrutura base ────────────────────────────────────────────────────────
ORDEM_TIPO = {
    'Matéria Prima': 0,
    'Materia Prima': 0,
    'Componente': 1,
    'Componentes': 1,
    'Material Indireto': 2,
    'Embalagem': 3,
    'Embalagens': 3,
    'Produto em Processo': 4,
}

def get_tipo_ord(tipo):
    return ORDEM_TIPO.get((tipo or '').strip(), 99)

dados_cliente = defaultdict(list)
for item in itens_resultado:
    dados_cliente[item['cliente']].append(item)

# ── 6.1 largura global da descrição (igual para todos os blocos) ───────────
def calcular_largura_descricao_global():
    maior = len("DESCRIÇÃO")
    for cliente, itens in dados_cliente.items():
        for it in itens:
            n = len(str(it.get('nome', '') or ''))
            if int(it.get('agrupador') or 0) == 1:
                n += len(" (GRUPO)")
                # considera filhos para estimar maior texto possível
                for vid in mapa_agrupador.get(int(it['mp_id']), set()):
                    filho = None
                    for t in itens:
                        if int(t['mp_id']) == int(vid):
                            filho = t
                            break
                    if not filho:
                        filho = extras_por_id.get(int(vid))
                    if filho:
                        nf = len("↳ " + str(filho.get('nome', '') or ''))
                        if nf > maior:
                            maior = nf
            if n > maior:
                maior = n

    # Aproximação conservadora para Outlook
    largura_px = int(maior * 7.2) + 40
    largura_px = max(340, min(largura_px, 760))  # limites para não quebrar layout geral
    return largura_px

COL_W['desc'] = calcular_largura_descricao_global()
TABLE_W = calc_table_w()

# ── 7. montagem/ordenação ────────────────────────────────────────────────────
def montar_linhas(mps_do_cliente):
    linhas = []
    usados = set()
    by_id = {int(i['mp_id']): i for i in mps_do_cliente}

    # grupos
    headers = [i for i in mps_do_cliente if int(i.get('agrupador') or 0) == 1]
    for header in headers:
        h_id = int(header['mp_id'])
        if h_id in usados:
            continue

        ids_vinculados = mapa_agrupador.get(h_id, set())

        membros_linkados = []
        for vid in ids_vinculados:
            if vid in by_id:
                membros_linkados.append(by_id[vid])
            elif vid in extras_por_id:
                membros_linkados.append(extras_por_id[vid])

        if not membros_linkados:
            continue

        usados.add(h_id)
        for m in membros_linkados:
            mid = int(m['mp_id'])
            if mid in by_id:
                usados.add(mid)

        nec_pai = float(header.get('necessidade') or 0)
        est_total = sum(float(m.get('estoque') or 0) for m in membros_linkados)
        mov_total = sum(float(m.get('mat_mov') or 0) for m in membros_linkados)
        restante = est_total + mov_total - nec_pai

        if not deve_exibir_mp(restante):
            continue

        aut_h, imp, prox = calcular_autonomia_grupo([h_id], est_total + mov_total)
        aut_str, imp_str = formatar_autonomia(aut_h, prox, imp)

        tipo_ref = header.get('tipo', '')
        tipo_ord = get_tipo_ord(tipo_ref)

        membros_sorted = sorted(
            membros_linkados,
            key=lambda x: (get_tipo_ord(x.get('tipo', '')), x.get('codigo', ''))
        )

        sub_rows = [{
            'codigo': header.get('codigo', ''),
            'nome': header.get('nome', '') + ' (GRUPO)',
            'prop': header.get('prop', ''),
            'um': header.get('um', ''),
            'tipo': tipo_ref,
            'necessidade': nec_pai,
            'estoque': est_total,
            'mat_mov': mov_total,
            'restante': restante,
            'autonomia': aut_str,
            'impacto': imp_str,
            'is_grupo': True,
            'is_header': True
        }]

        for m in membros_sorted:
            sub_rows.append({
                'codigo': m.get('codigo', ''),
                'nome': '↳ ' + m.get('nome', ''),
                'prop': m.get('prop', ''),
                'um': m.get('um', ''),
                'tipo': m.get('tipo', ''),
                'necessidade': float(m.get('necessidade') or 0),
                'estoque': float(m.get('estoque') or 0),
                'mat_mov': float(m.get('mat_mov') or 0),
                'restante': None,
                'autonomia': '',
                'impacto': '',
                'is_grupo': True,
                'is_header': False
            })

        linhas.append({
            'tipo_ord': tipo_ord,
            'autonomia_sort_val': get_autonomia_sort_value(aut_str),
            'rows': sub_rows
        })

    # itens avulsos
    for item in mps_do_cliente:
        mid = int(item['mp_id'])
        if mid in usados:
            continue

        nec = float(item.get('necessidade') or 0)
        est = float(item.get('estoque') or 0)
        mov = float(item.get('mat_mov') or 0)
        restante = est + mov - nec

        if not deve_exibir_mp(restante):
            continue

        aut_h, imp, prox = calcular_autonomia_grupo([mid], est + mov)
        aut_str, imp_str = formatar_autonomia(aut_h, prox, imp)

        linhas.append({
            'tipo_ord': get_tipo_ord(item.get('tipo', '')),
            'autonomia_sort_val': get_autonomia_sort_value(aut_str),
            'rows': [{
                'codigo': item.get('codigo', ''),
                'nome': item.get('nome', ''),
                'prop': item.get('prop', ''),
                'um': item.get('um', ''),
                'tipo': item.get('tipo', ''),
                'necessidade': nec,
                'estoque': est,
                'mat_mov': mov,
                'restante': restante,
                'autonomia': aut_str,
                'impacto': imp_str,
                'is_grupo': False,
                'is_header': True
            }]
        })

    linhas.sort(key=lambda x: (x['tipo_ord'], x['autonomia_sort_val']))
    return linhas

# ── 8. cores autonomia ───────────────────────────────────────────────────────
def cor_autonomia(aut_str):
    if aut_str == "SAIU OP":
        return "#7f8c8d", "#ffffff"
    if aut_str == "SEM OP":
        return "#95a5a6", "#ffffff"
    if aut_str == "":
        return "#ecf0f1", "#333333"
    try:
        horas = (datetime.strptime(aut_str, "%d/%m/%y %H:%M") - agora).total_seconds() / 3600
        if horas <= 8:
            return "#c0392b", "#ffffff"
        if horas <= 24:
            return "#e67e22", "#ffffff"
        if horas <= 48:
            return "#d4ac0d", "#1a1a1a"
        return "#27ae60", "#ffffff"
    except Exception:
        return "#7f8c8d", "#ffffff"

# ── 9. helpers HTML ──────────────────────────────────────────────────────────
BASE_TD = (
    "padding:8px 10px;"
    "border-bottom:1px solid #e8eaed;"
    "font-size:13px;"
    "font-family:'Segoe UI',Arial,sans-serif;"
    "white-space:nowrap;"
    "word-break:keep-all;"
    "vertical-align:middle;"
    "color:#2c3e50;"
)
BASE_TH = (
    "background:#2c3e50;"
    "color:#ecf0f1;"
    "padding:10px 10px;"
    "font-size:12px;"
    "font-family:'Segoe UI',Arial,sans-serif;"
    "font-weight:700;"
    "text-transform:uppercase;"
    "letter-spacing:0.6px;"
    "white-space:nowrap;"
    "vertical-align:middle;"
    "border-bottom:2px solid #1a252f;"
)

def th(label, w, align="left"):
    return (
        f'<th style="{BASE_TH}width:{w}px;min-width:{w}px;max-width:{w}px;'
        f'text-align:{align};">{label}</th>'
    )

def td(content, w, align="left", extra=""):
    return (
        f'<td style="{BASE_TD}width:{w}px;min-width:{w}px;max-width:{w}px;'
        f'text-align:{align};{extra}">{content}</td>'
    )

def thead_row():
    w = COL_W
    return (
        "<tr>"
        + th("Código",      w['cod'])
        + th("Descrição",   w['desc'])
        + th("Propriedade", w['prop'])
        + th("UM",          w['um'])
        + th("Tipo",        w['tipo'])
        + th("Necessidade", w['num'], "right")
        + th("Estoque",     w['num'], "right")
        + th("Mat.Mov",     w['num'], "right")
        + th("Restante",    w['num'], "right")
        + th("Autonomia",   w['aut'])
        + th("Impacto",     w['imp'])
        + "</tr>"
    )

# ── 10. HTML ─────────────────────────────────────────────────────────────────
def gerar_html():
    w = COL_W
    corpo = ""
    total_mps = 0
    tem_dados = False

    for cliente in sorted(dados_cliente.keys()):
        linhas = montar_linhas(dados_cliente[cliente])
        if not linhas:
            continue

        tem_dados = True
        tbody_html = ""

        for bloco in linhas:
            for row in bloco['rows']:
                if row['is_grupo'] and row['is_header']:
                    row_style = "background:#e8f0fb;"
                    row_fw = ""
                    brd_top = ""  # removido traço azul claro
                    pad_extra = ""
                elif row['is_grupo'] and not row['is_header']:
                    row_style = "background:#f4f8fe;"
                    row_fw = "color:#666;font-size:12px;"
                    brd_top = ""
                    pad_extra = "padding-left:22px;"
                else:
                    row_style = ""
                    row_fw = ""
                    brd_top = ""
                    pad_extra = ""

                nec_str = f"{row['necessidade']:,.3f}" if isinstance(row['necessidade'], (int, float)) else ""
                est_str = f"{row['estoque']:,.3f}" if isinstance(row['estoque'], (int, float)) else ""
                mov_str = f"{row['mat_mov']:,.3f}" if isinstance(row['mat_mov'], (int, float)) else ""
                res_str = f"{row['restante']:,.3f}" if isinstance(row['restante'], (int, float)) else ""

                aut = str(row['autonomia'])
                bg, fg = cor_autonomia(aut)
                aut_html = (
                    f'<span style="display:inline-block;padding:3px 10px;'
                    f'border-radius:12px;font-size:11.5px;font-weight:700;'
                    f'white-space:nowrap;background:{bg};color:{fg};">{aut}</span>'
                ) if aut else ""

                if not row['is_grupo'] or row['is_header']:
                    total_mps += 1

                num_style = f"font-family:'Courier New',monospace;font-size:12.5px;{row_fw}"
                imp_style = f"white-space:normal;font-size:11.5px;{row_fw}"
                row_s = f"{row_style}{brd_top}"

                tbody_html += (
                    f'<tr style="{row_s}">'
                    + td(row['codigo'],  w['cod'],  extra=f"{row_fw}{pad_extra}")
                    + td(row['nome'],    w['desc'], extra=f"{row_fw}{pad_extra}")
                    + td(row['prop'],    w['prop'], extra=row_fw)
                    + td(row['um'],      w['um'],   extra=row_fw)
                    + td(row['tipo'],    w['tipo'], extra=row_fw)
                    + td(nec_str,        w['num'],  "right", num_style)
                    + td(est_str,        w['num'],  "right", num_style)
                    + td(mov_str,        w['num'],  "right", num_style)
                    + td(res_str,        w['num'],  "right", num_style)
                    + td(aut_html,       w['aut'],  extra=row_fw)
                    + td(row['impacto'], w['imp'],  extra=imp_style)
                    + "</tr>"
                )

        # mesma largura para TODOS os blocos (alinhamento global)
        table_style = (
            f"border-collapse:collapse;"
            f"width:{TABLE_W}px;"
            f"table-layout:fixed;"
            f"font-family:'Segoe UI',Arial,sans-serif;"
            f"border:1px solid #dde1e7;"
            f"border-radius:4px;"
            f"box-shadow:none;"
        )

        # removidas linhas azuis claras da faixa do cliente
        corpo += f"""
        <div style="margin-bottom:30px;width:{TABLE_W}px;max-width:{TABLE_W}px;">
          <div style="
            background:#1a252f;
            color:#ffffff;
            padding:8px 14px;
            font-size:13px;
            font-weight:700;
            letter-spacing:0.6px;
            text-transform:uppercase;
            font-family:'Segoe UI',Arial,sans-serif;
            border-radius:0;
            border:none;
            margin:0;">
            {cliente}
          </div>
          <table style="{table_style}">
            <thead>{thead_row()}</thead>
            <tbody>{tbody_html}</tbody>
          </table>
        </div>
        """

    if not tem_dados:
        corpo = "<p style='color:#888;padding:20px;text-align:center;font-family:Segoe UI,Arial,sans-serif;'>Nenhuma MP com ruptura encontrada.</p>"

    legenda = """
    <div style="
      margin-top:20px;padding:12px 18px;
      background:#f8f9fa;border:1px solid #dde1e7;
      border-radius:4px;font-size:11.5px;color:#555;
      font-family:'Segoe UI',Arial,sans-serif;">
      <b style="color:#2c3e50;">Legenda Autonomia:</b>&nbsp;&nbsp;
      <span style="display:inline-block;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:700;background:#c0392b;color:#fff;">&#8804; 8h &nbsp;CRÍTICO</span>&nbsp;
      <span style="display:inline-block;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:700;background:#e67e22;color:#fff;">&#8804; 24h &nbsp;ATENÇÃO</span>&nbsp;
      <span style="display:inline-block;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:700;background:#d4ac0d;color:#1a1a1a;">&#8804; 48h &nbsp;ALERTA</span>&nbsp;
      <span style="display:inline-block;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:700;background:#27ae60;color:#fff;">> 48h &nbsp;OK</span>&nbsp;
      <span style="display:inline-block;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:700;background:#7f8c8d;color:#fff;">SAIU OP</span>
      &nbsp;&nbsp;|&nbsp;&nbsp;
      <span style="color:#888;">Exibindo MPs com <b>RESTANTE NEGATIVO</b>.</span>
    </div>
    """

    return f"""
    <html>
    <head><meta charset="UTF-8"></head>
    <body style="font-family:'Segoe UI',Arial,sans-serif;font-size:13px;
                 color:#1a252f;background:#f0f2f5;padding:20px;margin:0;">

      <div style="
        background:#1a252f;color:#fff;
        padding:18px 24px;
        border-radius:6px 6px 0 0;
        font-family:'Segoe UI',Arial,sans-serif;
        border-bottom:3px solid #2980b9;">
        <div style="font-size:18px;font-weight:700;margin-bottom:5px;letter-spacing:0.3px;">
          &#9888; Necessidade de Matéria Prima
        </div>
        <div style="font-size:12px;color:#aab7c4;">
          Gerado em: <b style="color:#fff;">{agora.strftime('%d/%m/%Y %H:%M')}</b>
          &nbsp;&nbsp;|&nbsp;&nbsp;
          Janela de análise: até <b style="color:#fff;">{limite.strftime('%d/%m/%Y %H:%M')}</b> (+104h)
        </div>
      </div>

      <div style="
        background:#ffffff;
        padding:24px;
        border:1px solid #dde1e7;
        border-top:none;
        border-radius:0 0 6px 6px;">
        {corpo}
        {legenda}
        <p style="margin-top:14px;font-size:11px;color:#aab7c4;text-align:right;
                  font-family:'Segoe UI',Arial,sans-serif;">
          Total de MPs listadas: <b style="color:#555;">{total_mps}</b>
          &nbsp;&nbsp;|&nbsp;&nbsp;
          JAW Plásticos — Sistema de Monitoramento de MP
        </p>
      </div>

    </body>
    </html>
    """

# ── 11. envio ────────────────────────────────────────────────────────────────
print("Gerando HTML e enviando email...")

html_body = gerar_html()

outlook = win32.Dispatch("outlook.application")
mail = outlook.CreateItem(0)
mail.To = DESTINATARIO
mail.Subject = ASSUNTO
mail.HTMLBody = html_body
mail.Send()

print(f"Email enviado para {DESTINATARIO}")

cursor.close()
cursor_mov.close()
conn.close()