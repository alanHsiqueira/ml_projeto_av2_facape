"""Slides da apresentacao (E7/E8), gerados a partir das saidas do pipeline.

Escreve `slides/apresentacao-g02.pptx` (10 slides, 16:9) com o roteiro da E7:
ODS/decisao -> dados -> metodo -> resultados com IC -> interpretacao ->
limitacoes -> demo do `docker run` -> o que fariamos diferente.

Todos os numeros vem de `reports/tables/*.csv`, as figuras de `reports/figures/`
e o trecho da demo de `reports/reproducao-docker.txt`. Rodar o pipeline de novo
regenera o arquivo. Cada slide tem notas do apresentador.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from src.evaluation.artigo import _ler

# Paleta: agua profunda (fundo escuro), laranja = Random Forest e cinza =
# persistencia, as mesmas cores das figuras do pipeline.
FUNDO_ESCURO = RGBColor(0x0E, 0x2A, 0x36)
AGUA = RGBColor(0x1F, 0x6F, 0x8B)
AGUA_CLARA = RGBColor(0xDD, 0xEE, 0xF3)
LARANJA = RGBColor(0xEB, 0x68, 0x34)
CINZA = RGBColor(0x8A, 0x89, 0x84)
TINTA = RGBColor(0x1B, 0x1B, 0x1B)
TINTA_2 = RGBColor(0x55, 0x55, 0x52)
BRANCO = RGBColor(0xFF, 0xFF, 0xFF)
CARTAO = RGBColor(0xF3, 0xF6, 0xF7)

TITULO_FONTE = "Cambria"
CORPO_FONTE = "Calibri"
LARGURA, ALTURA = Inches(13.333), Inches(7.5)
MARGEM = Inches(0.6)


def br(valor: float, casas: int = 2) -> str:
    texto = f"{float(valor):.{casas}f}".replace(".", ",")
    return texto.replace("-", "−")


def br_sinal(valor: float, casas: int = 2) -> str:
    return ("+" if float(valor) >= 0 else "") + br(valor, casas)


def br_int(valor: float) -> str:
    return f"{int(round(float(valor))):,}".replace(",", ".")


def br_ic(inf: float, sup: float, casas: int = 2) -> str:
    return f"[{br(inf, casas)}; {br(sup, casas)}]"


# ------------------------------------------------------------------ primitivas


def _texto(slide, x, y, w, h, partes, tamanho=16, cor=TINTA, fonte=CORPO_FONTE,
           negrito=False, alinhamento=PP_ALIGN.LEFT, ancora=MSO_ANCHOR.TOP,
           espaco_depois=6, nome=None):
    """Caixa de texto. `partes` e uma string, ou lista de paragrafos; cada
    paragrafo e uma string ou lista de (texto, {opcoes}) para estilizar trechos."""
    caixa = slide.shapes.add_textbox(x, y, w, h)
    if nome:
        caixa.name = nome
    tf = caixa.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = ancora
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    paragrafos = [partes] if isinstance(partes, str) else partes
    for i, par in enumerate(paragrafos):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = alinhamento
        p.space_after = Pt(espaco_depois)
        trechos = [(par, {})] if isinstance(par, str) else par
        for conteudo, op in trechos:
            run = p.add_run()
            run.text = conteudo
            f = run.font
            f.name = op.get("fonte", fonte)
            f.size = Pt(op.get("tamanho", tamanho))
            f.bold = op.get("negrito", negrito)
            f.italic = op.get("italico", False)
            f.color.rgb = op.get("cor", cor)
    return caixa


def _marcadores(slide, x, y, w, h, itens, tamanho=16, cor=TINTA, nome=None):
    """Lista com marcadores reais (buChar), um paragrafo por item."""
    from pptx.oxml.ns import qn
    from lxml import etree

    caixa = _texto(slide, x, y, w, h, itens, tamanho=tamanho, cor=cor,
                   espaco_depois=10, nome=nome)
    for p in caixa.text_frame.paragraphs:
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(Emu(Inches(0.28))))
        pPr.set("indent", str(-Emu(Inches(0.28))))
        bu_font = etree.SubElement(pPr, qn("a:buFont"))
        bu_font.set("typeface", "Arial")
        bu = etree.SubElement(pPr, qn("a:buChar"))
        bu.set("char", "•")
    return caixa


def _retangulo(slide, x, y, w, h, cor, arredondado=True, nome=None):
    forma = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if arredondado else MSO_SHAPE.RECTANGLE, x, y, w, h
    )
    if arredondado:
        forma.adjustments[0] = 0.08
    forma.fill.solid()
    forma.fill.fore_color.rgb = cor
    forma.line.fill.background()
    forma.shadow.inherit = False
    if nome:
        forma.name = nome
    return forma


def _fundo(slide, cor):
    fundo = slide.background.fill
    fundo.solid()
    fundo.fore_color.rgb = cor


def _titulo(slide, texto, cor=TINTA):
    _texto(slide, MARGEM, Inches(0.45), LARGURA - 2 * MARGEM, Inches(0.8), texto,
           tamanho=34, cor=cor, fonte=TITULO_FONTE, negrito=True,
           ancora=MSO_ANCHOR.MIDDLE, nome="Titulo")


def _rodape(slide, n, total, fonte_dados, escuro=False):
    cor = AGUA_CLARA if escuro else TINTA_2
    _texto(slide, MARGEM, Inches(7.0), Inches(10.5), Inches(0.3), fonte_dados,
           tamanho=10, cor=cor, nome="Fonte")
    _texto(slide, LARGURA - MARGEM - Inches(1.2), Inches(7.0), Inches(1.2), Inches(0.3),
           f"G02 · {n}/{total}", tamanho=10, cor=cor, alinhamento=PP_ALIGN.RIGHT,
           nome="Numero")


def _cartao_numero(slide, x, y, w, h, numero, rotulo, cor_numero=AGUA, fundo=CARTAO,
                   cor_rotulo=TINTA_2, tamanho=40):
    _retangulo(slide, x, y, w, h, fundo, nome=f"Cartao {rotulo[:20]}")
    pad = Inches(0.25)
    _texto(slide, x + pad, y + Inches(0.2), w - 2 * pad, Inches(0.9), numero,
           tamanho=tamanho, cor=cor_numero, fonte=TITULO_FONTE, negrito=True)
    _texto(slide, x + pad, y + Inches(1.1), w - 2 * pad, h - Inches(1.2), rotulo,
           tamanho=14, cor=cor_rotulo)


def _imagem(slide, caminho: Path, x, y, w=None, h=None, nome=None):
    img = slide.shapes.add_picture(str(caminho), x, y, width=w, height=h)
    if nome:
        img.name = nome
    return img


# ----------------------------------------------------------------------- dados


def _dados(t: Path) -> dict:
    cv = _ler(t, "cv-repetida-resumo").set_index("modelo")
    pares = _ler(t, "teste-comparacoes-pareadas")
    rf_p = pares[(pares["modelo_a"] == "random_forest") & (pares["modelo_b"] == "persistencia")].iloc[0]
    hold = _ler(t, "holdout-metricas").set_index("modelo")
    split = _ler(t, "preparacao-split").set_index("conjunto")
    sel = _ler(t, "preparacao-selecao-preditores")
    rec = _ler(t, "cobertura-recortes").set_index("recorte")
    cob = _ler(t, "cobertura-nordeste-uf").set_index("UF")
    qual = _ler(t, "qualidade-alvo-nordeste").set_index("metrica")["valor"]
    fr = _ler(t, "teste-friedman").iloc[0]
    imp = _ler(t, "importancia-atributos").sort_values("aumento_mae_media_pp", ascending=False)
    alerta = _ler(t, "holdout-alerta-limites")
    uf = _ler(t, "sensibilidade-cv-por-uf")
    uf_todas = uf[uf["uf_fora"] == "todas"].set_index("modelo")
    hsub = _ler(t, "holdout-subgrupos")
    rn = hsub[(hsub["subgrupo"] == "UF RN") & (hsub["modelo"] == "random_forest")].iloc[0]
    return dict(cv=cv, rf_p=rf_p, hold=hold, split=split, sel=sel, rec=rec, cob=cob,
                qual=qual, fr=fr, imp=imp, alerta=alerta, uf_todas=uf_todas, rn=rn)


def _trecho_docker(raiz: Path) -> list[str]:
    log = raiz / "reports" / "reproducao-docker.txt"
    if not log.is_file():
        return ["(rode o pipeline no Docker para gerar reports/reproducao-docker.txt)"]
    linhas = log.read_text(encoding="utf-8").splitlines()
    manter = []
    for ln in linhas:
        if ln.startswith("$ docker run") or ln.startswith("[final]") or \
                "concluida em" in ln or ln.startswith("[pipeline] concluido") or \
                ln.startswith("# fim") or ln.startswith("[download] extraido"):
            manter.append(ln if len(ln) <= 92 else ln[:89] + "...")
    return manter


# ---------------------------------------------------------------------- slides


def gerar_slides(cfg: dict, raiz: Path) -> Path:
    t = raiz / cfg["saidas"]["tabelas"]
    fig = raiz / cfg["saidas"]["figuras"]
    d = _dados(t)
    cv, rf_p, hold = d["cv"], d["rf_p"], d["hold"]
    rf_h, pe_h = hold.loc["random_forest"], hold.loc["persistencia"]
    n_pred = int(d["sel"]["selecionado"].sum()) + 1

    prs = Presentation()
    prs.slide_width, prs.slide_height = LARGURA, ALTURA
    prs.core_properties.title = "Prever para priorizar: perdas de água no Nordeste (G02)"
    prs.core_properties.author = "Grupo G02 — FACAPE"
    branco = prs.slide_layouts[6]
    total = 10

    def novo(escuro=False):
        s = prs.slides.add_slide(branco)
        _fundo(s, FUNDO_ESCURO if escuro else BRANCO)
        return s

    conteudo_y = Inches(1.55)
    conteudo_w = LARGURA - 2 * MARGEM

    # 1 ---------------------------------------------------------------- capa
    s = novo(escuro=True)
    _texto(s, MARGEM, Inches(1.0), Inches(9), Inches(0.5), "ODS 6 · META 6.4 · NORDESTE",
           tamanho=16, cor=LARANJA, negrito=True)
    _texto(s, MARGEM, Inches(1.6), Inches(11.5), Inches(2.2),
           "Prever para priorizar: perdas de água na distribuição",
           tamanho=44, cor=BRANCO, fonte=TITULO_FONTE, negrito=True)
    _texto(s, MARGEM, Inches(3.75), Inches(11), Inches(1.0),
           "Os indicadores do SINISA de 2023 preveem a perda de 2024 melhor do que "
           "repetir o ano anterior?", tamanho=20, cor=AGUA_CLARA)
    _texto(s, MARGEM, Inches(5.5), Inches(11), Inches(1.0), [
        "Alan Herculino Siqueira · Davi Cordeiro Gomes · Henderson Silva · Bruno Barros da Silva",
        "Grupo G02 · Aprendizado de Máquina · FACAPE 2026.2",
    ], tamanho=14, cor=AGUA_CLARA)
    s.notes_slide.notes_text_frame.text = (
        "Abertura (30 s). Apresentar o grupo e a pergunta: um modelo com os indicadores "
        "do SINISA de 2023 prevê a perda de água de 2024 melhor do que simplesmente "
        "repetir o valor de 2023? Adiantar a resposta: sim, mas por pouco.")

    # 2 ---------------------------------------------------------- ODS e decisao
    s = novo()
    _titulo(s, "A decisão: onde fazer a próxima avaliação técnica")
    perda_ne = br(d["rec"].loc["Nordeste", "alvo_t1_media"], 1)
    perda_br = br(d["rec"].loc["Brasil", "alvo_t1_media"], 1)
    _cartao_numero(s, MARGEM, conteudo_y, Inches(3.6), Inches(2.3), f"{perda_ne}%",
                   "da água que entra na rede se perde no Nordeste (2024)",
                   cor_numero=LARANJA, tamanho=48)
    _cartao_numero(s, MARGEM, conteudo_y + Inches(2.6), Inches(3.6), Inches(2.3), f"{perda_br}%",
                   "média do Brasil no mesmo ano", cor_numero=CINZA, tamanho=48)
    x2 = MARGEM + Inches(4.1)
    _retangulo(s, x2, conteudo_y, Inches(8.0), Inches(2.0), AGUA_CLARA, nome="Cartao decisao")
    _texto(s, x2 + Inches(0.35), conteudo_y + Inches(0.25), Inches(7.3), Inches(1.6), [
        [("Decisão apoiada", {"negrito": True, "cor": AGUA, "tamanho": 14})],
        [("Se o modelo prevê perda acima de um limite, a equipe de abastecimento prioriza "
          "uma avaliação técnica do sistema em até 30 dias.", {"tamanho": 18, "italico": True})],
    ])
    _marcadores(s, x2 + Inches(0.1), conteudo_y + Inches(2.4), Inches(7.8), Inches(2.6), [
        [("Público: ", {"negrito": True}), ("equipes de operação e gestores municipais de saneamento", {})],
        [("Erro mais caro: ", {"negrito": True}), ("não alertar um município de perda alta (falso negativo)", {})],
        [("Métrica: ", {"negrito": True}), ("MAE em pontos percentuais, a mesma unidade do alvo", {})],
        [("Referência a bater: ", {"negrito": True}), ("repetir a perda do ano anterior (persistência)", {})],
    ], tamanho=16)
    _rodape(s, 2, total, "Fonte: SINISA, módulo Água, base municipal (cobertura-recortes.csv)")
    s.notes_slide.notes_text_frame.text = (
        "ODS 6, meta 6.4: eficiência no uso da água. No Nordeste, cerca de 40% da água se "
        "perde antes do consumo. A equipe tem poucas visitas por mês e precisa priorizar. "
        "O falso negativo é o erro mais caro. Por que MAE: alvo contínuo, mesma unidade "
        "do alvo, fácil de explicar; acurácia não se aplica.")

    # 3 ------------------------------------------------------------------ dados
    s = novo()
    _titulo(s, "Dados: SINISA 2023 → 2024, municípios do Nordeste")
    w = Inches(2.85)
    gap = Inches(0.27)
    cartoes = [
        (br_int(d["split"].loc["base", "municipios"]), "municípios com perda válida nos dois anos"),
        (str(n_pred), "preditores de 2023 após a regra de ≤ 20% de ausentes"),
        (f"{br_int(d['split'].loc['treino', 'municipios'])} / {br_int(d['split'].loc['teste', 'municipios'])}",
         "treino / teste, separados antes de qualquer ajuste"),
        (br_int(d["qual"]["pares_salto"]), "municípios com salto > 30 p.p. entre os anos"),
    ]
    for i, (n, rot) in enumerate(cartoes):
        _cartao_numero(s, MARGEM + i * (w + gap), conteudo_y, w, Inches(2.1), n, rot,
                       tamanho=36 if len(n) <= 6 else 28)
    _marcadores(s, MARGEM, conteudo_y + Inches(2.5), Inches(6.2), Inches(2.8), [
        [("Alvo: ", {"negrito": True}), ("IAG2013, perdas totais na distribuição (%) em 2024", {})],
        [("Fonte: ", {"negrito": True}), ("Ministério das Cidades; SHA-256 conferido a cada execução", {})],
        [("Licença: ", {"negrito": True}), ("planilhas sem licença explícita: o pipeline baixa da fonte, não redistribui", {})],
        [("LGPD: ", {"negrito": True}), ("dados agregados por município, sem dado pessoal", {})],
    ], tamanho=15)
    pi = d["cob"].loc["PI"]
    _retangulo(s, MARGEM + Inches(6.6), conteudo_y + Inches(2.5), Inches(5.53), Inches(2.6),
               AGUA_CLARA, nome="Cartao cobertura")
    _texto(s, MARGEM + Inches(6.9), conteudo_y + Inches(2.7), Inches(5.0), Inches(2.3), [
        [("Cobertura desigual", {"negrito": True, "cor": AGUA, "tamanho": 14})],
        [(f"Piauí: {int(pi['pares_validos'])} de {int(pi['municipios_no_arquivo_t'])} municípios "
          f"({br(pi['cobertura_pct'], 1)}%)", {"tamanho": 22, "negrito": True})],
        [("A maioria não aparece no arquivo de 2024. O modelo não deve ser usado no PI.",
          {"tamanho": 15})],
    ])
    _rodape(s, 3, total, "Fontes: preparacao-split.csv, qualidade-alvo-nordeste.csv, cobertura-nordeste-uf.csv")
    s.notes_slide.notes_text_frame.text = (
        "Dados oficiais do SINISA. Pareamos 2023 e 2024 pelo código IBGE e ficamos com os "
        "municípios do Nordeste com perda válida nos dois anos. Mantivemos os extremos e os "
        "saltos: tirá-los usaria o próprio alvo para escolher a amostra. Atenção ao Piauí, "
        "quase ausente da base.")

    # 4 ----------------------------------------------------------------- metodo
    s = novo()
    _titulo(s, "Método: quem escolhe o modelo não mede o erro")
    etapas = [
        ("1", "Split 80/20", "estratificado por quintis do alvo, antes de qualquer fit"),
        ("2", "Pipeline no fold", "seleção, winsorização, imputação e escala reajustadas em cada fold"),
        ("3", "CV 5×10 aninhada", "50 folds externos iguais para todos; grade interna de 3 folds"),
        ("4", "Testes", "Friedman → Wilcoxon + Holm e t corrigido de Nadeau–Bengio"),
        ("5", "Holdout único", "campeão contra a persistência, uma só vez"),
    ]
    w = Inches(2.3)
    gap = Inches(0.2)
    for i, (num_, nome, desc) in enumerate(etapas):
        x = MARGEM + i * (w + gap)
        _retangulo(s, x, conteudo_y, w, Inches(2.6), CARTAO, nome=f"Etapa {num_}")
        circ = s.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.25), conteudo_y + Inches(0.25),
                                  Inches(0.55), Inches(0.55))
        circ.fill.solid()
        circ.fill.fore_color.rgb = AGUA
        circ.line.fill.background()
        circ.shadow.inherit = False
        _texto(s, x + Inches(0.25), conteudo_y + Inches(0.25), Inches(0.55), Inches(0.55), num_,
               tamanho=18, cor=BRANCO, negrito=True, alinhamento=PP_ALIGN.CENTER,
               ancora=MSO_ANCHOR.MIDDLE)
        _texto(s, x + Inches(0.25), conteudo_y + Inches(0.95), w - Inches(0.4), Inches(0.5), nome,
               tamanho=17, negrito=True, fonte=TITULO_FONTE)
        _texto(s, x + Inches(0.25), conteudo_y + Inches(1.45), w - Inches(0.4), Inches(1.1), desc,
               tamanho=14, cor=TINTA_2)
    modelos = [
        ("Persistência", "repete a perda de 2023 (baseline)", CINZA),
        ("Ridge", "linear regularizado", AGUA),
        ("Random Forest", "ensemble de árvores", LARANJA),
        ("KNN", "vizinhos mais próximos", RGBColor(0x1B, 0xAF, 0x7A)),
    ]
    _texto(s, MARGEM, conteudo_y + Inches(3.0), conteudo_w, Inches(0.4),
           "Baseline + três famílias de modelos", tamanho=16, negrito=True, cor=AGUA)
    w = Inches(2.9)
    gap = Inches(0.21)
    for i, (nome, desc, cor) in enumerate(modelos):
        x = MARGEM + i * (w + gap)
        y = conteudo_y + Inches(3.5)
        bolinha = s.shapes.add_shape(MSO_SHAPE.OVAL, x, y + Inches(0.08), Inches(0.22), Inches(0.22))
        bolinha.fill.solid()
        bolinha.fill.fore_color.rgb = cor
        bolinha.line.fill.background()
        bolinha.shadow.inherit = False
        _texto(s, x + Inches(0.35), y, w - Inches(0.35), Inches(0.9), [
            [(nome, {"negrito": True, "tamanho": 16})], [(desc, {"tamanho": 14, "cor": TINTA_2})]],
            espaco_depois=2)
    _rodape(s, 4, total, "Regra fixada antes dos resultados: diferença relevante só se o IC 95% inteiro passar de 1 p.p.")
    s.notes_slide.notes_text_frame.text = (
        "Ponto central: nada é ajustado olhando o teste. A preparação vive dentro do "
        "Pipeline e é reajustada em cada fold. A busca de hiperparâmetros é aninhada. Por que "
        "esse teste: Friedman para 4 modelos; Wilcoxon com Holm no par a par; e o t corrigido "
        "de Nadeau–Bengio porque os folds compartilham municípios e o Wilcoxon fica otimista. "
        "O mínimo relevante de 1 p.p. foi declarado antes de rodar.")

    # 5 -------------------------------------------------------------- CV com IC
    s = novo()
    _titulo(s, "Na CV, o Random Forest erra menos, mas pouco")
    img = fig / "figura-e5-01-mae-cv-ic.png"
    _imagem(s, img, MARGEM, conteudo_y, w=Inches(7.9), nome="Figura CV com IC")
    x2 = MARGEM + Inches(8.3)
    _cartao_numero(s, x2, conteudo_y, Inches(3.83), Inches(2.4),
                   f"−{br(rf_p['ganho_mae_pp'])} p.p.",
                   f"MAE do RF contra a persistência; IC 95% "
                   f"{br_ic(rf_p['ganho_ic95_inferior_pp'], rf_p['ganho_ic95_superior_pp'])}",
                   cor_numero=LARANJA, tamanho=38)
    _marcadores(s, x2, conteudo_y + Inches(2.7), Inches(3.83), Inches(2.6), [
        f"RF vence em {int(rf_p['folds_a_vence'])} de 50 folds; p corrigido = "
        f"{br(rf_p['p_holm_nadeau_bengio'], 3)}",
        f"Friedman: χ²(3) = {br(d['fr']['qui_quadrado'], 1)}, p < 0,0001",
        "Ganho abaixo do mínimo relevante de 1 p.p.",
        "Ridge empata com a persistência; KNN é o pior",
    ], tamanho=15)
    _rodape(s, 5, total, "Fontes: cv-repetida-resumo.csv, teste-comparacoes-pareadas.csv, teste-friedman.csv")
    s.notes_slide.notes_text_frame.text = (
        f"CV repetida 5×10 aninhada no treino. RF: {br(cv.loc['random_forest', 'mae_media_pp'])} p.p.; "
        f"persistência: {br(cv.loc['persistencia', 'mae_media_pp'])} p.p. A diferença é confirmada "
        "pelos dois testes, mas o IC quase todo fica abaixo de 1 p.p.: estatisticamente real, "
        "praticamente modesta.")

    # 6 --------------------------------------------------------------- holdout
    s = novo()
    _titulo(s, "No teste, o ganho se repete, mas o IC cruza o zero")
    _imagem(s, fig / "figura-e6-01-holdout.png", MARGEM, conteudo_y, w=Inches(7.3),
            nome="Figura holdout")
    x2 = MARGEM + Inches(7.7)
    _cartao_numero(s, x2, conteudo_y, Inches(4.43), Inches(1.75),
                   f"{br_sinal(rf_h['delta_mae_vs_persistencia_pp'])} p.p.",
                   f"RF − persistência em {int(rf_h['n_municipios'])} municípios; IC 95% "
                   f"{br_ic(rf_h['delta_ic95_inferior_pp'], rf_h['delta_ic95_superior_pp'])}",
                   cor_numero=LARANJA, tamanho=34)
    al = d["alerta"]
    dados_graf = CategoryChartData()
    dados_graf.categories = [f"{int(v)}%" for v in sorted(al["limite_pct"].unique())]
    for modelo, rotulo in (("persistencia", "Persistência"), ("random_forest", "Random Forest")):
        serie = al[al["modelo"] == modelo].sort_values("limite_pct")["falsos_negativos"]
        dados_graf.add_series(rotulo, [int(v) for v in serie])
    gx, gy = x2, conteudo_y + Inches(2.0)
    graf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, gx, gy, Inches(4.43),
                              Inches(3.3), dados_graf).chart
    graf.has_title = True
    graf.chart_title.text_frame.text = "Municípios de perda alta não alertados"
    tp = graf.chart_title.text_frame.paragraphs[0]
    tp.runs[0].font.size = Pt(14)
    tp.runs[0].font.bold = True
    tp.runs[0].font.color.rgb = TINTA
    graf.has_legend = True
    graf.legend.position = XL_LEGEND_POSITION.BOTTOM
    graf.legend.include_in_layout = False
    graf.legend.font.size = Pt(12)
    graf.legend.font.color.rgb = TINTA_2
    for serie, cor in zip(graf.series, (CINZA, LARANJA)):
        serie.format.fill.solid()
        serie.format.fill.fore_color.rgb = cor
    plot = graf.plots[0]
    plot.gap_width = 60
    plot.has_data_labels = True
    plot.data_labels.font.size = Pt(12)
    plot.data_labels.font.color.rgb = TINTA
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    graf.value_axis.visible = False
    graf.value_axis.has_major_gridlines = False
    graf.category_axis.tick_labels.font.size = Pt(12)
    graf.category_axis.tick_labels.font.color.rgb = TINTA_2
    graf.category_axis.format.line.color.rgb = RGBColor(0xD0, 0xD0, 0xCC)
    _rodape(s, 6, total, "Limite de alerta = perda observada acima de 30, 40 ou 50%. Fontes: holdout-metricas.csv, holdout-alerta-limites.csv")
    s.notes_slide.notes_text_frame.text = (
        f"Confirmação única no holdout. RF: {br(rf_h['mae_pp'])} p.p.; persistência: "
        f"{br(pe_h['mae_pp'])} p.p. O ganho tem o mesmo tamanho da CV, mas com 292 municípios o "
        "teste não tem poder para confirmá-lo. Na decisão, o RF reduz os não alertados nos "
        "limites de 30% e 40%; em 50% piora, porque puxa os extremos para o meio.")

    # 7 ---------------------------------------------------------- interpretacao
    s = novo()
    _titulo(s, "O modelo se apoia na perda do ano anterior")
    imp = d["imp"].head(6).iloc[::-1]
    dados_imp = CategoryChartData()
    dados_imp.categories = [p if p != "alvo_t" else "Perda de 2023" for p in imp["preditor"]]
    dados_imp.add_series("Aumento do MAE (p.p.)", [round(float(v), 2) for v in imp["aumento_mae_media_pp"]])
    graf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, MARGEM, conteudo_y, Inches(6.6),
                              Inches(4.9), dados_imp).chart
    graf.has_title = True
    graf.chart_title.text_frame.text = "Importância por permutação: aumento do MAE (p.p.)"
    tp = graf.chart_title.text_frame.paragraphs[0]
    tp.runs[0].font.size = Pt(14)
    tp.runs[0].font.bold = True
    tp.runs[0].font.color.rgb = TINTA
    graf.has_legend = False
    serie = graf.series[0]
    serie.format.fill.solid()
    serie.format.fill.fore_color.rgb = LARANJA
    plot = graf.plots[0]
    plot.gap_width = 50
    plot.has_data_labels = True
    plot.data_labels.number_format = "0.0"
    plot.data_labels.number_format_is_linked = False
    plot.data_labels.font.size = Pt(12)
    plot.data_labels.font.color.rgb = TINTA
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    graf.value_axis.visible = False
    graf.value_axis.has_major_gridlines = False
    graf.category_axis.tick_labels.font.size = Pt(12)
    graf.category_axis.tick_labels.font.color.rgb = TINTA_2
    graf.category_axis.format.line.color.rgb = RGBColor(0xD0, 0xD0, 0xCC)
    x2 = MARGEM + Inches(7.0)
    _marcadores(s, x2, conteudo_y + Inches(0.1), Inches(5.1), Inches(4.8), [
        [("Perdas são persistentes: ", {"negrito": True}),
         ("dependem da rede, que muda devagar", {})],
        [("IAG2015 e IAG2010 ", {"negrito": True}),
         ("são outras formas de medir a mesma perda", {})],
        [("Maiores erros: ", {"negrito": True}),
         ("saltos como 11% → 100% em um ano, que nenhum indicador antecipa (provável erro de preenchimento)", {})],
        [("Importância ≠ causa: ", {"negrito": True}),
         ("preditores correlacionados dividem a importância", {})],
    ], tamanho=16)
    _rodape(s, 7, total, "Fontes: importancia-atributos.csv, holdout-maiores-erros.csv")
    s.notes_slide.notes_text_frame.text = (
        "Embaralhar a perda de 2023 aumenta o MAE em mais de 6 p.p.; todo o resto soma pouco. "
        "Os maiores erros são saltos implausíveis, como Santo André/PB (11% para 100%). Neles a "
        "persistência erra o mesmo. Em alguns municípios o RF erra mais, porque puxa para a média.")

    # 8 ------------------------------------------------------------ limitacoes
    s = novo()
    _titulo(s, "Limitações: onde o modelo não deve ser usado")
    ut = d["uf_todas"]
    _cartao_numero(s, MARGEM, conteudo_y, Inches(3.9), Inches(2.3),
                   f"{br_sinal(ut.loc['random_forest', 'delta_vs_persistencia_pp'])} p.p.",
                   "erro do RF contra a persistência quando a UF fica fora do treino",
                   cor_numero=LARANJA, tamanho=40)
    rn = d["rn"]
    _cartao_numero(s, MARGEM, conteudo_y + Inches(2.6), Inches(3.9), Inches(2.3),
                   f"{br_sinal(rn['delta_vs_persistencia_pp'])} p.p.",
                   f"RF pior que a persistência no RN ({int(rn['n_municipios'])} municípios do teste)",
                   cor_numero=LARANJA, tamanho=40)
    _marcadores(s, MARGEM + Inches(4.4), conteudo_y + Inches(0.1), Inches(7.7), Inches(4.9), [
        [("Uma só transição anual (2023 → 2024): ", {"negrito": True}),
         ("nada mede o desempenho em 2025", {})],
        [("Aprende o prestador, não o município: ", {"negrito": True}),
         ("não generaliza para UF ou prestador fora do treino", {})],
        [("Dados autodeclarados: ", {"negrito": True}),
         ("perdas de 0% ou 100% e saltos > 30 p.p. contaminam o alvo", {})],
        [("Amostras pequenas: ", {"negrito": True}),
         ("PI, SE, AL e a RIDE Petrolina–Juazeiro não permitem conclusão", {})],
        [("Não usar para: ", {"negrito": True}),
         ("decidir investimentos, ranquear municípios ou substituir a inspeção", {})],
    ], tamanho=16)
    _rodape(s, 8, total, "Fontes: sensibilidade-cv-por-uf.csv, holdout-subgrupos.csv, erro-subgrupos.csv")
    s.notes_slide.notes_text_frame.text = (
        "O risco de uso indevido mais sério: aplicar o modelo a um estado sem dados de treino, "
        "onde ele erra mais que repetir o ano anterior. Onde o modelo é pior que a persistência "
        "(RN, PI, UF não vista), a recomendação é usar a persistência.")

    # 9 ---------------------------------------------------------- demo docker
    s = novo(escuro=True)
    _titulo(s, "Demo: um comando reproduz tudo", cor=BRANCO)
    _retangulo(s, MARGEM, conteudo_y, conteudo_w, Inches(1.0), RGBColor(0x07, 0x1A, 0x22),
               nome="Comando")
    _texto(s, MARGEM + Inches(0.3), conteudo_y, conteudo_w - Inches(0.6), Inches(1.0),
           "docker build -t grupo-02 .  &&  docker run --rm grupo-02",
           tamanho=22, cor=LARANJA, fonte="Courier New", negrito=True, ancora=MSO_ANCHOR.MIDDLE)
    trecho = _trecho_docker(raiz)
    _retangulo(s, MARGEM, conteudo_y + Inches(1.25), Inches(8.4), Inches(4.0),
               RGBColor(0x07, 0x1A, 0x22), nome="Log")
    _texto(s, MARGEM + Inches(0.3), conteudo_y + Inches(1.45), Inches(7.9), Inches(3.7),
           trecho, tamanho=10, cor=AGUA_CLARA, fonte="Courier New", espaco_depois=2)
    _marcadores(s, MARGEM + Inches(8.8), conteudo_y + Inches(1.35), Inches(3.3), Inches(4.0), [
        "Baixa os dados oficiais e confere o SHA-256",
        "Imagem fixada por digest; versões com ==",
        "Semente 42 em todo o pipeline",
        "A última etapa gera as tabelas do artigo e estes slides",
    ], tamanho=15, cor=BRANCO)
    _rodape(s, 9, total, "Trecho de reports/reproducao-docker.txt (execução em ambiente limpo)", escuro=True)
    s.notes_slide.notes_text_frame.text = (
        "Demonstração ao vivo ou vídeo de 30 s. O container parte do zero: baixa os dados, "
        "confere o hash, roda as etapas e imprime os resultados. Leva cerca de 2 minutos em 32 "
        "núcleos. Os números do artigo e destes slides saem dessa mesma execução.")

    # 10 -------------------------------------------- recomendacao e diferente
    s = novo(escuro=True)
    _titulo(s, "Resposta, recomendação e o que faríamos diferente", cor=BRANCO)
    colunas = [
        ("Resposta", ["Sim, os indicadores ajudam, mas por pouco",
                      f"−{br(rf_p['ganho_mae_pp'])} p.p. na CV; não confirmado sozinho no teste",
                      "A persistência continua uma referência forte"]),
        ("Recomendação", ["Usar só como apoio à triagem, com revisão humana",
                          "Limite de alerta entre 30% e 40%",
                          "Conferir o dado quando a perda varia > 30 p.p."]),
        ("Faríamos diferente", ["Juntar mais anos do SINISA e validar no tempo",
                                "Incluir variáveis da rede: idade, pressão, setorização",
                                "Validar limite e mínimo relevante com a operação"]),
    ]
    w = Inches(3.85)
    gap = Inches(0.29)
    for i, (cab, itens) in enumerate(colunas):
        x = MARGEM + i * (w + gap)
        _retangulo(s, x, conteudo_y, w, Inches(4.9), RGBColor(0x16, 0x3A, 0x49), nome=f"Coluna {cab}")
        _texto(s, x + Inches(0.3), conteudo_y + Inches(0.3), w - Inches(0.6), Inches(0.5), cab,
               tamanho=20, cor=LARANJA, fonte=TITULO_FONTE, negrito=True)
        _marcadores(s, x + Inches(0.3), conteudo_y + Inches(1.0), w - Inches(0.6), Inches(3.7),
                    itens, tamanho=16, cor=BRANCO)
    _rodape(s, 10, total, "Artigo, código e dados: github.com/alanHsiqueira/ml_projeto_av2_facape (tag v1.0-entrega)",
            escuro=True)
    s.notes_slide.notes_text_frame.text = (
        "Fechamento (1 min). Responder à pergunta, dar a recomendação de uso e dizer o que "
        "faríamos diferente. Perguntas esperadas: por que MAE, por que esse teste, o que o modelo "
        "erra e qual o risco de uso indevido.")

    destino = raiz / "slides" / "apresentacao-g02.pptx"
    destino.parent.mkdir(parents=True, exist_ok=True)
    prs.save(destino)
    return destino
