#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verificar.py — validação automatizada do extrator contra os PDFs reais.

Checks por PDF (todos determinísticos, sem IA):
  1. PIXEL × STATUS: renderiza 150 dpi e compara a cor do render no número
     (moda de um patch, ignorando glifos pretos) com a cor da legenda do
     status atribuído a cada unidade.
  2. COMPLETUDE VETORIAL: agrupa os retângulos pintados cor de legenda em
     clusters (fatias de uma mesma célula ficam juntas); todo cluster de
     tamanho de célula que CONTÉM um número de unidade precisa ter esse
     número extraído — nada pode ser perdido silenciosamente.
  3. CHIPS DE LEGENDA EXCLUÍDOS pela posição (item.rect da legenda).

Uso: python verificar.py [pasta|arquivo.pdf]
"""
import sys, os, glob, math, collections
import fitz
import colorsys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import extrator_disponibilidade as E
from extrator_disponibilidade import delta_e


def delta_e_rgb(c1, c2):
    return math.sqrt(sum((a - b) ** 2 for a, b in zip(c1, c2)))


def cor_pixel_moda(pix, cx, cy, raio=4):
    px, py = int(round(cx)), int(round(cy))
    cont = collections.Counter()
    for dx in range(-raio, raio + 1):
        for dy in range(-raio, raio + 1):
            x, y = px + dx, py + dy
            if 0 <= x < pix.width and 0 <= y < pix.height:
                r, g, b = pix.pixel(x, y)[:3]
                if max(r, g, b) < 60:
                    continue  # texto preto
                cont[(r, g, b)] += 1
    if not cont:
        return None
    def sat(c):
        return max(c) - min(c)
    ordenadas = cont.most_common()
    melhor = ordenadas[0]
    # supressão de branco: se o modo é branco/papel mas existe cor saturada
    # com contagem comparável (dígitos brancos sobre célula colorida),
    # prefere a cor saturada
    if min(melhor[0]) > 200:
        for c, n in ordenadas[1:]:
            if sat(c) > 60 and n >= 0.5 * melhor[1]:
                return tuple(v / 255.0 for v in c)
    return tuple(v / 255.0 for v in melhor[0])


def casa_legenda(rgb, legenda, lim_de=40.0, lim_matiz=28.0):
    melhor, d_m = None, None
    for it in legenda:
        de = delta_e(rgb, it.rgb)
        if d_m is None or de < d_m:
            melhor, d_m = it, de
    if melhor is not None and d_m <= lim_de:
        return melhor, d_m
    h, s, v = colorsys.rgb_to_hsv(*rgb)
    for it in legenda:
        h2, s2, v2 = colorsys.rgb_to_hsv(*it.rgb)
        if s >= 0.25 and s2 >= 0.25 and E._dist_matiz(h * 360, h2 * 360) <= lim_matiz:
            return it, 99.0
    if s < E.NEUTRA_S:
        cand = [(abs(v - colorsys.rgb_to_hsv(*it.rgb)[2]), it) for it in legenda if it.neutra]
        cand.sort(key=lambda t: t[0])
        if cand and cand[0][0] <= 0.20:
            return cand[0][1], 98.0
    return None, (d_m if melhor else 999.0)


def verificar_pdf(caminho):
    cfg = E.Config()
    cfg.limiar_de = 45.0
    cfg.limiar_matiz = 25.0
    avisos = []
    pal = E.palavras_status(cfg)
    doc = fitz.open(caminho)
    preps = []
    for pno, page in enumerate(doc, start=1):
        preps.append(E.preparar_pagina(page, pno, cfg, pal, avisos))

    # ---- legenda global (mesma lógica do extrator; fallback COR fica na página)
    por_nome = collections.defaultdict(list)
    metodos_leg = set()
    for prep in preps:
        leg, m_leg = E.detectar_legenda(prep["page"], prep["words"], prep["toks"],
                                        prep["formas_all"], prep["celulas"], pal,
                                        prep["formas_fill"])
        metodos_leg.add(m_leg)
        prep["legenda_pag"] = E.juntar_legendas(leg, cfg)
    tem_real = any(it.origem.startswith(("legenda do PDF", "palavra-chave", "texto colorido"))
                   for prep in preps for it in prep["legenda_pag"])
    tem_posicional = any(it.origem.startswith("ficha da legenda")
                         for prep in preps for it in prep["legenda_pag"])
    for prep in preps:
        for it in prep["legenda_pag"]:
            if tem_real and it.origem.startswith(("agrupamento", "ficha da legenda")):
                continue
            if it.origem.startswith("agrupamento") and tem_posicional:
                continue
            por_nome[E.normaliza(it.status)].append(it)
    legenda = []
    for chave, itens in por_nome.items():
        cores = collections.defaultdict(list)
        for it in itens:
            cores[E.hex_rgb_str(it.rgb)].append(it)
        legenda.append(max(cores.items(), key=lambda kv: len(kv[1]))[1][0])
    legenda.sort(key=lambda it: it.ordem)
    paginas_sem_leg = [prep for prep in preps if not prep["legenda_pag"]
                       or all(it.origem.startswith(("agrupamento", "ficha da legenda"))
                              for it in prep["legenda_pag"])]
    nao_cobertas = collections.Counter()
    for prep in paginas_sem_leg:
        for cel in prep["celulas"]:
            if cel.cor is None:
                continue
            st, _ = E.casar_cor(cel.cor, legenda, cfg)
            if st is None:
                nao_cobertas[cel.cor_hex] += 1
    for k, (hx, _n) in enumerate(sorted(nao_cobertas.items(), key=lambda kv: -kv[1]), start=1):
        legenda.append(E.LegendaItem(status=f"COR {k} (sem legenda)",
                                     rgb=E.hex_rgb(hx), neutra=False,
                                     ordem=900 + k,
                                     origem="cor sem entrada na legenda"))
    unidades, outras, erros = [], [], []
    chips_legenda = [it.rect for it in legenda if it.rect is not None]
    for prep, page in zip(preps, doc):
        pno = prep["pno"]
        us, otr = E.finalizar_pagina(prep, legenda, cfg, avisos)
        unidades.extend(us)
        outras.extend(otr)
        celulas = prep["celulas"]
        formas_fill = prep["formas_fill"]
        tokens = prep["toks"]

        # ---- CHECK 1: pixel × status (1:1 unidades ↔ células)
        if us:
            pix = page.get_pixmap(dpi=150)
            esc = 150 / 72.0
            for u, cel in zip(us, celulas):
                cor_leg = next((it.rgb for it in legenda if it.status == u.status), None)
                if cor_leg is None:
                    continue
                t = cel.num_tok
                if cel.rect is not None:
                    sx = (cel.rect.x0 + cel.rect.x1) / 2
                    sy = (cel.rect.y0 + cel.rect.y1) / 2
                else:
                    sx, sy = t.cx, t.cy
                pt = cor_pixel_moda(pix, sx * esc, sy * esc)
                if pt is None:
                    erros.append(f"pág {pno} unid {u.numero}: sem pixels no centro")
                    continue
                it_casa, d = casa_legenda(pt, legenda)
                ok = it_casa is not None and it_casa.status == u.status
                if not ok and u.status.lower().startswith("livre") and min(pt) > 0.85:
                    ok = True  # papel renderizado como branco
                if not ok:
                    obtido = it_casa.status if it_casa else f"{E.hex_rgb_str(pt)} (fora)"
                    erros.append(f"pág {pno} unid {u.numero}: status '{u.status}' mas pixel='{obtido}'")

        # ---- CHECK 2: completude vetorial por clusters de cor
        if not celulas:
            continue
        rects_validos = [c.rect for c in celulas if c.rect]
        if not rects_validos:
            continue
        w_mod = sorted(r.width for r in rects_validos)[len(rects_validos) // 2]
        h_mod = sorted(r.height for r in rects_validos)[len(rects_validos) // 2]
        area_mod = w_mod * h_mod
        extraidos_idx = {c.num_tok.idx for c in celulas}
        cand = []
        for rect, fill, stroke in prep["formas_all"]:
            if fill is None or not E._celula_elegivel(rect):
                continue
            if any(rect.intersects(ch) for ch in chips_legenda):
                continue  # ficha da própria legenda
            cor = E.cor_no_ponto(formas_fill, rect.x0 + rect.width / 2,
                                 rect.y0 + rect.height / 2, min_lado=2.5)
            if cor is None:
                continue
            it, d = casa_legenda(cor, legenda)
            if it is None:
                continue
            tam_ok = (0.65 * w_mod <= rect.width <= 1.35 * w_mod and
                      0.65 * h_mod <= rect.height <= 1.35 * h_mod)
            tem_num = any(t.tipo == "unidade" and
                          (t.bbox & rect).get_area() / max(t.bbox.get_area(), 0.01) >= 0.8
                          for t in tokens)
            if not (tam_ok or tem_num):
                continue
            cand.append((rect, it))
        # clusters: mesmo status + distância ≤2pt (fatias da mesma célula)
        n = len(cand)
        pai = list(range(n))

        def achar(i):
            while pai[i] != i:
                pai[i] = pai[pai[i]]; i = pai[i]
            return i

        for i in range(n):
            for j in range(i + 1, n):
                if cand[i][1].status != cand[j][1].status:
                    continue
                if E.dist_ret(cand[i][0], cand[j][0]) <= 2.0:
                    pai[achar(i)] = achar(j)
        clusters = collections.defaultdict(list)
        for i in range(n):
            clusters[achar(i)].append(cand[i])
        for cl in clusters.values():
            rects = [r for r, _ in cl]
            status = cl[0][1].status
            união_c = rects[0]
            for r in rects[1:]:
                união_c |= r
            união_g = fitz.Rect(união_c.x0 - 1, união_c.y0 - 1, união_c.x1 + 1, união_c.y1 + 1)
            # caixa de texto (ex.: "Data de Entrega … 2015") nunca é célula
            longas = sum(1 for t in tokens
                         if união_g.contains(fitz.Point(t.cx, t.cy))
                         and t.tipo == "outro" and len(t.texto) >= 4
                         and any(ch.isalpha() for ch in t.texto)
                         and not t.texto.strip()[0].isdigit())
            if longas >= 2:
                continue
            # números (tokens de unidade) com o CENTRO dentro do cluster
            nums_dentro = [t for t in tokens if t.tipo == "unidade" and
                           união_g.contains(fitz.Point(t.cx, t.cy))]
            if nums_dentro:
                extraidos = {c.num_tok.idx for c in celulas}
                perdidos = [t.dados["numero"] for t in nums_dentro if t.idx not in extraidos]
                if perdidos:
                    erros.append(f"pág {pno}: {status} contém unidade(s) {perdidos} NÃO extraída(s)")
                continue
            # sem número de unidade: só aceitável se não parece célula de unidade
            marc = [t for t in tokens if t.tipo == "marcador" and
                    any(r.contains(fitz.Point(t.cx, t.cy)) for r in rects)]
            if marc:
                continue  # Cob/GARDEN sem número → "Outras células"
            tokens_dentro = [t for t in tokens
                             if any(r.contains(fitz.Point(t.cx, t.cy)) for r in rects)]
            if not tokens_dentro:
                continue  # sem texto nenhum: decoração/caixa (X, margens)
            tem_digito = any(E.RE_UNID.match(t.texto.strip().strip("( ).,;:")) for t in tokens_dentro)
            tem_letra = any(any(ch.isalpha() for ch in t.texto) for t in tokens_dentro)
            if not tem_digito:
                continue  # só área/m²/decoração — não é unidade perdida
            # cluster encoberto (balão pintado por cima): o render não mostra
            # a cor do cluster no centro → nada visível foi perdido
            if pix is not None:
                cx = (união_c.x0 + união_c.x1) / 2 * esc
                cy = (união_c.y0 + união_c.y1) / 2 * esc
                pt_c = cor_pixel_moda(pix, cx, cy, raio=3)
                if pt_c is not None:
                    it_px, _d = casa_legenda(pt_c, legenda)
                    if it_px is None or it_px.status != status:
                        continue
            união = rects[0]
            for r in rects[1:]:
                união |= r
            if união.get_area() < 0.75 * area_mod:
                continue  # lasca de decoração (borda, núcleo de escada)
            erros.append(f"pág {pno}: cluster {status} sem unidade — texto {[t.texto for t in tokens if união.contains(fitz.Point(t.cx, t.cy))][:3]} "
                         f"união=({união.x0:.0f},{união.y0:.0f},{união.x1:.0f},{união.y1:.0f}) rects={len(rects)}")
    return unidades, legenda, outras, avisos, erros


def main():
    alvo = sys.argv[1] if len(sys.argv) > 1 else "upload/testes"
    arquivos = sorted(glob.glob(os.path.join(alvo, "*.pdf"))) if os.path.isdir(alvo) else [alvo]
    total_u, total_e = 0, 0
    for caminho in arquivos:
        nome = os.path.basename(caminho)
        try:
            unidades, legenda, outras, avisos, erros = verificar_pdf(caminho)
        except Exception as ex:
            import traceback
            traceback.print_exc()
            print(f"✗✗✗ {nome}: EXCEÇÃO {ex!r}")
            total_e += 1
            continue
        total_u += len(unidades)
        total_e += len(erros)
        st = collections.Counter(u.status for u in unidades)
        print(f"\n=== {nome}")
        print(f"    unidades: {len(unidades)} | sem número: {len(outras)} | avisos: {len(avisos)}")
        print(f"    statuses: {dict(st)}")
        if erros:
            print(f"    ✗ DIVERGÊNCIAS ({len(erros)}):")
            for e in erros[:14]:
                print(f"       • {e}")
            if len(erros) > 14:
                print(f"       • … +{len(erros)-14}")
        else:
            print("    ✓ 0 divergências (pixel × status + completude vetorial)")
    print(f"\nTOTAL: {total_u} unidades | {total_e} divergências")


if __name__ == "__main__":
    main()
