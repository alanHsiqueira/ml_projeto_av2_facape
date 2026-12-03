"""Slides da apresentacao (E7/E8), gerados a partir das saidas do pipeline.

Escreve `slides/apresentacao-g02.pptx` (11 slides, 16:9) no roteiro da E7:
ODS/decisao -> dados -> metodo -> resultados com IC -> interpretacao ->
limitacoes -> demo do `docker run` -> o que fariamos diferente.

Principios do desenho (para uma plateia que nao e da area):
  * uma mensagem por slide, e o titulo ja diz a conclusao;
  * linguagem simples; siglas tecnicas so nas notas do apresentador;
  * graficos desenhados para a tela (letra grande, poucos elementos), feitos
    com formas a partir das tabelas: laranja e sempre o Random Forest e cinza e
    sempre "repetir 2023", as mesmas cores das figuras do artigo.

Todos os numeros vem de `reports/tables/*.csv` e o trecho da demo de
`reports/reproducao-docker.txt`. Rodar o pipeline de novo regenera o arquivo.
"""
from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from src.evaluation.artigo import _ler

# --------------------------------------------------------------------- estilo

TINTA = RGBColor(0x10, 0x2A, 0x36)        # agua profunda: texto e fundo escuro
TINTA_2 = RGBColor(0x4E, 0x5E, 0x66)      # texto secundario (contraste > 4.5:1)
SUPERFICIE = RGBColor(0xEE, 0xF3, 0xF5)   # um tom acima do branco, sem sombra
SUPERFICIE_ESCURA = RGBColor(0x1C, 0x3F, 0x4E)
AGUA_CLARA = RGBColor(0xC9, 0xE0, 0xE8)
BRANCO = RGBColor(0xFF, 0xFF, 0xFF)
RF = RGBColor(0xE0, 0x5A, 0x24)           # Random Forest (laranja das figuras)
PERS = RGBColor(0x8A, 0x89, 0x84)         # repetir 2023 (cinza das figuras)
RIDGE = RGBColor(0x2A, 0x78, 0xD6)
KNN = RGBColor(0x1B, 0x9E, 0x6E)
GRADE = RGBColor(0xD5, 0xDD, 0xE0)

FONTE = "Calibri"
LARGURA, ALTURA = Inches(13.333), Inches(7.5)
M = 0.7                                    # margem lateral (pol.)
CW = 13.333 - 2 * M                        # largura util
Y0 = 2.05                                  # topo da area de conteudo
PX = M + 7.9                               # painel da direita (slides 5-8)
PW = CW - 7.9

COR = {"persistencia": PERS, "ridge": RIDGE, "random_forest": RF, "knn": KNN}
NOME = {
    "persistencia": "Repetir 2023",
    "ridge": "Ridge",
    "random_forest": "Random Forest",
    "knn": "KNN",
}


def I(x: float):  # noqa: E743 - atalho para polegadas
    return Inches(x)


def br(valor: float, casas: int = 2) -> str:
    return f"{float(valor):.{casas}f}".replace(".", ",").replace("-", "−")


def br_sinal(valor: float, casas: int = 2) -> str:
    return ("+" if float(valor) >= 0 else "") + br(valor, casas)


def br_int(valor: float) -> str:
    return f"{int(round(float(valor))):,}".replace(",", ".")


# ----------------------------------------------------------------- primitivas


def texto(slide, x, y, w, h, partes, tam=18, cor=TINTA, negrito=False,
          alinh=PP_ALIGN.LEFT, ancora=MSO_ANCHOR.TOP, depois=6, fonte=FONTE,
          entrelinha=1.1):
    """Caixa de texto em polegadas. `partes`: string, ou lista de paragrafos;
    cada paragrafo e string ou lista de (texto, {tam, cor, negrito})."""
    caixa_ = slide.shapes.add_textbox(I(x), I(y), I(w), I(h))
    tf = caixa_.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = ancora
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    paragrafos = [partes] if isinstance(partes, str) else partes
    for i, par in enumerate(paragrafos):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = alinh
        p.space_after = Pt(depois)
        p.line_spacing = entrelinha
        trechos = [(par, {})] if isinstance(par, str) else par
        for conteudo, op in trechos:
            r = p.add_run()
            r.text = conteudo
            f = r.font
            f.name = op.get("fonte", fonte)
            f.size = Pt(op.get("tam", tam))
            f.bold = op.get("negrito", negrito)
            f.color.rgb = op.get("cor", cor)
    return caixa_


def caixa(slide, x, y, w, h, cor, forma=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(forma, I(x), I(y), I(w), I(h))
    s.fill.solid()
    s.fill.fore_color.rgb = cor
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def linha(slide, x1, y1, x2, y2, cor=GRADE, espessura=1.0):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, I(x1), I(y1), I(x2), I(y2))
    ln.line.color.rgb = cor
    ln.line.width = Pt(espessura)
    return ln


def seta(slide, x, y, w, h, cor=TINTA_2):
    return caixa(slide, x, y, w, h, cor, forma=MSO_SHAPE.RIGHT_ARROW)


def fundo(slide, cor):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = cor


def titulo(slide, frase, apoio=None, escuro=False):
    """Titulo = a conclusao do slide (curto); apoio = uma frase que explica."""
    texto(slide, M, 0.5, CW, 0.75, frase, tam=36, negrito=True,
          cor=BRANCO if escuro else TINTA, ancora=MSO_ANCHOR.MIDDLE)
    if apoio:
        texto(slide, M, 1.28, CW, 0.5, apoio, tam=18,
              cor=AGUA_CLARA if escuro else TINTA_2)


def rodape(slide, n, total, fonte_dados, escuro=False):
    cor = AGUA_CLARA if escuro else TINTA_2
    texto(slide, M, 6.95, CW - 1.4, 0.3, fonte_dados, tam=11, cor=cor)
    texto(slide, 13.333 - M - 1.2, 6.95, 1.2, 0.3, f"{n} de {total}", tam=11, cor=cor,
          alinh=PP_ALIGN.RIGHT)


def numero_grande(slide, x, y, w, numero, legenda, cor=TINTA, tam=54, cor_legenda=TINTA_2,
                  h_legenda=0.9):
    texto(slide, x, y, w, 0.95, numero, tam=tam, negrito=True, cor=cor)
    texto(slide, x, y + 0.98, w, h_legenda, legenda, tam=16, cor=cor_legenda)


def ponto_ic(slide, x, y, w, h, itens, eixo, rotulo_eixo, ref=None):
    """Grafico de ponto com intervalo: uma linha por modelo.

    itens: [(nome, media, inf, sup, cor)]; eixo: (min, max, passo).
    """
    lo, hi, passo = eixo
    col_rot = 2.3
    x0, x1 = x + col_rot, x + w - 1.9
    escala = (x1 - x0) / (hi - lo)

    def px(v):
        return x0 + (v - lo) * escala

    altura_linha = (h - 0.6) / len(itens)
    v = lo
    while v <= hi + 1e-9:
        linha(slide, px(v), y, px(v), y + h - 0.55, GRADE, 0.75)
        texto(slide, px(v) - 0.4, y + h - 0.45, 0.8, 0.3, br(v, 0), tam=13, cor=TINTA_2,
              alinh=PP_ALIGN.CENTER)
        v += passo
    texto(slide, x0 - 1.0, y + h - 0.12, x1 - x0 + 2.0, 0.3, rotulo_eixo, tam=13,
          cor=TINTA_2, alinh=PP_ALIGN.CENTER)
    if ref is not None:
        linha(slide, px(ref), y - 0.1, px(ref), y + h - 0.55, PERS, 1.5)
    for i, (nome, media, inf, sup, cor) in enumerate(itens):
        cy = y + altura_linha * (i + 0.5)
        destaque = cor == RF
        texto(slide, x, cy - 0.2, col_rot - 0.2, 0.4, nome, tam=18, negrito=destaque,
              cor=TINTA, ancora=MSO_ANCHOR.MIDDLE)
        caixa(slide, px(inf), cy - 0.035, px(sup) - px(inf), 0.07, cor)
        caixa(slide, px(media) - 0.14, cy - 0.14, 0.28, 0.28, cor, forma=MSO_SHAPE.OVAL)
        texto(slide, px(sup) + 0.15, cy - 0.32, 1.9, 0.64, [
            [(br(media), {"tam": 20, "negrito": True, "cor": TINTA})],
            [(f"{br(inf)} a {br(sup)}", {"tam": 12, "cor": TINTA_2})],
        ], depois=0, entrelinha=0.95)


def barras_h(slide, x, y, w, itens, vmax, rot_w=4.2, h_barra=0.42, gap=0.32, tam=16):
    """Barras horizontais: [(rotulo, valor, cor, texto_valor)]."""
    larg = w - rot_w - 0.9
    for i, (rot, valor, cor, txt) in enumerate(itens):
        cy = y + i * (h_barra + gap)
        texto(slide, x, cy - 0.1, rot_w - 0.2, h_barra + 0.2, rot, tam=tam,
              ancora=MSO_ANCHOR.MIDDLE, entrelinha=0.95)
        comp = max(larg * valor / vmax, 0.04)
        caixa(slide, x + rot_w, cy, comp, h_barra, cor)
        texto(slide, x + rot_w + comp + 0.12, cy, 1.0, h_barra, txt, tam=tam, negrito=True,
              ancora=MSO_ANCHOR.MIDDLE)


def notas(slide, texto_notas: str):
    slide.notes_slide.notes_text_frame.text = texto_notas


# ---------------------------------------------------------------------- dados


def _dados(t: Path) -> dict:
    pares = _ler(t, "teste-comparacoes-pareadas")
    sel = _ler(t, "preparacao-selecao-preditores")
    uf = _ler(t, "sensibilidade-cv-por-uf")
    hsub = _ler(t, "holdout-subgrupos")
    return dict(
        cv=_ler(t, "cv-repetida-resumo").set_index("modelo"),
        rf_p=pares[(pares["modelo_a"] == "random_forest")
                   & (pares["modelo_b"] == "persistencia")].iloc[0],
        fr=_ler(t, "teste-friedman").iloc[0],
        hold=_ler(t, "holdout-metricas").set_index("modelo"),
        split=_ler(t, "preparacao-split").set_index("conjunto"),
        n_pred=int(sel["selecionado"].sum()) + 1,
        rec=_ler(t, "cobertura-recortes").set_index("recorte"),
        cob=_ler(t, "cobertura-nordeste-uf").set_index("UF"),
        imp=_ler(t, "importancia-atributos").sort_values("aumento_mae_media_pp", ascending=False),
        alerta=_ler(t, "holdout-alerta-limites"),
        uf_todas=uf[uf["uf_fora"] == "todas"].set_index("modelo"),
        rn=hsub[(hsub["subgrupo"] == "UF RN") & (hsub["modelo"] == "random_forest")].iloc[0],
        erros=_ler(t, "holdout-maiores-erros"),
    )


def _trecho_docker(raiz: Path) -> list[str]:
    log = raiz / "reports" / "reproducao-docker.txt"
    if not log.is_file():
        return ["(rode o pipeline no Docker para gerar reports/reproducao-docker.txt)"]
    manter = []
    for ln in log.read_text(encoding="utf-8").splitlines():
        if ln.startswith("$ docker run") or "concluida em" in ln or \
                ln.startswith("[pipeline] concluido") or ln.startswith("# fim"):
            manter.append(ln if len(ln) <= 70 else ln[:67] + "...")
    return manter


# Rotulos em linguagem simples para os preditores mais importantes.
ROTULO_PREDITOR = {
    "alvo_t": "Perda de 2023",
    "IAG2015": "Perda por ligação",
    "IFA1005": "Dias para receber as contas",
    "IAG2010": "Consumo ÷ água distribuída",
    "IAG2001": "Cobertura de hidrômetros",
    "IAG2005": "Consumo faturado por economia",
}


# --------------------------------------------------------------------- slides


def gerar_slides(cfg: dict, raiz: Path) -> Path:
    t = raiz / cfg["saidas"]["tabelas"]
    d = _dados(t)
    cv, rf_p, hold = d["cv"], d["rf_p"], d["hold"]
    rf_h, pe_h = hold.loc["random_forest"], hold.loc["persistencia"]
    pi = d["cob"].loc["PI"]
    w3 = (CW - 0.6) / 3

    prs = Presentation()
    prs.slide_width, prs.slide_height = LARGURA, ALTURA
    prs.core_properties.title = "Prever para priorizar: perdas de água no Nordeste (G02)"
    prs.core_properties.author = "Grupo G02, FACAPE"
    vazio = prs.slide_layouts[6]
    total = 11

    def novo(escuro=False):
        s = prs.slides.add_slide(vazio)
        fundo(s, TINTA if escuro else BRANCO)
        return s

    perda_ne = float(d["rec"].loc["Nordeste", "alvo_t1_media"])
    perda_br = float(d["rec"].loc["Brasil", "alvo_t1_media"])
    ganho = float(rf_p["ganho_mae_pp"])

    # 1 -------------------------------------------------------------- capa
    s = novo(escuro=True)
    texto(s, M, 1.7, 10.5, 1.1, "Prever para priorizar", tam=60, negrito=True, cor=BRANCO)
    texto(s, M, 2.95, 10.5, 1.4,
          "Dá para prever quais municípios do Nordeste vão perder mais água "
          "no ano que vem?", tam=26, cor=AGUA_CLARA, entrelinha=1.05)
    texto(s, M, 4.6, 11, 0.4, "ODS 6, meta 6.4: usar a água com mais eficiência",
          tam=18, cor=AGUA_CLARA)
    texto(s, M, 5.6, 12, 0.9, [
        "Alan Herculino Siqueira, Davi Cordeiro Gomes, Henderson Silva e Bruno Barros da Silva",
        "Grupo G02, Aprendizado de Máquina, FACAPE 2026.2",
    ], tam=15, cor=AGUA_CLARA, depois=2)
    notas(s, "Abertura (30 s). A pergunta: com os dados que os municípios informam ao SINISA "
             "em um ano, dá para prever a perda de água do ano seguinte melhor do que "
             "simplesmente repetir o valor do ano anterior? Adiantar a resposta: sim, mas por pouco.")

    # 2 ------------------------------------------------------- problema e decisao
    s = novo()
    titulo(s, f"{round(perda_ne)} de cada 100 litros se perdem no caminho",
           "Água que entra na rede de distribuição e não chega ao consumo, em 2024.")
    barras_h(s, M, Y0 + 0.35, 6.0, [
        ("Nordeste", perda_ne, RF, f"{br(perda_ne, 1)}%"),
        ("Brasil", perda_br, PERS, f"{br(perda_br, 1)}%"),
    ], vmax=60, rot_w=1.6, h_barra=0.7, gap=0.45, tam=20)
    texto(s, M, Y0 + 2.45, 5.6, 1.6,
          "As equipes de abastecimento têm poucas visitas técnicas por mês. "
          "Precisam saber onde procurar primeiro.", tam=18, cor=TINTA_2)
    xd = M + 6.6
    caixa(s, xd, Y0, CW - 6.6, 4.4, SUPERFICIE)
    texto(s, xd + 0.4, Y0 + 0.3, CW - 7.4, 0.5, "A decisão que o modelo apoia", tam=20,
          negrito=True)
    passos = [
        ("Modelo prevê perda acima do limite", RF),
        ("Equipe avalia o sistema em até 30 dias", TINTA),
    ]
    for i, (frase, cor) in enumerate(passos):
        yy = Y0 + 1.0 + i * 1.35
        caixa(s, xd + 0.4, yy, CW - 7.4, 0.9, BRANCO)
        caixa(s, xd + 0.4, yy, 0.12, 0.9, cor)
        texto(s, xd + 0.7, yy, CW - 7.9, 0.9, frase, tam=18, negrito=True,
              ancora=MSO_ANCHOR.MIDDLE)
        if i == 0:
            texto(s, xd + 0.4, yy + 0.92, CW - 7.4, 0.4, "↓", tam=22, cor=TINTA_2,
                  alinh=PP_ALIGN.CENTER)
    texto(s, xd + 0.4, Y0 + 3.6, CW - 7.4, 0.7, [
        [("Pior erro: ", {"negrito": True, "cor": RF}),
         ("não alertar um município que perde muito.", {})]], tam=16)
    rodape(s, 2, total, "Fonte: SINISA 2024, Ministério das Cidades (cobertura-recortes.csv)")
    notas(s, "ODS 6, meta 6.4: eficiência no uso da água. No Nordeste a perda média é "
             f"{br(perda_ne, 1)}%, contra {br(perda_br, 1)}% no Brasil. A decisão é simples: "
             "se a previsão passa do limite, a equipe prioriza uma avaliação técnica. O erro "
             "mais caro é o falso negativo, deixar de alertar quem perde muito.")

    # 3 ------------------------------------------------------------------ dados
    s = novo()
    n_base = d["split"].loc["base", "municipios"]
    n_tr, n_te = d["split"].loc["treino", "municipios"], d["split"].loc["teste", "municipios"]
    titulo(s, f"{br_int(n_base)} municípios, dois anos de dados",
           "Dados oficiais do SINISA: o que cada município informou em 2023 e em 2024.")
    caixa(s, M, Y0 + 0.1, 4.0, 1.7, SUPERFICIE)
    texto(s, M + 0.35, Y0 + 0.3, 3.4, 1.4, [
        [("2023: o que sabemos", {"negrito": True, "tam": 20})],
        [(f"{d['n_pred']} indicadores de cada município, incluindo a perda daquele ano",
          {"cor": TINTA_2})]], tam=16)
    seta(s, M + 4.15, Y0 + 0.7, 0.6, 0.5)
    caixa(s, M + 4.9, Y0 + 0.1, 4.0, 1.7, SUPERFICIE)
    caixa(s, M + 4.9, Y0 + 0.1, 0.12, 1.7, RF)
    texto(s, M + 5.25, Y0 + 0.3, 3.4, 1.4, [
        [("2024: o que queremos prever", {"negrito": True, "tam": 20})],
        [("A perda de água na distribuição, em %", {"cor": TINTA_2})]], tam=16)
    yb = Y0 + 2.45
    texto(s, M, yb, 8, 0.4, "Como os municípios foram divididos", tam=18, negrito=True)
    w_tr = 8.9 * n_tr / n_base
    caixa(s, M, yb + 0.55, w_tr, 0.8, TINTA)
    caixa(s, M + w_tr + 0.05, yb + 0.55, 8.9 - w_tr - 0.05, 0.8, RF)
    texto(s, M + 0.25, yb + 0.55, w_tr - 0.5, 0.8,
          f"{br_int(n_tr)} para treinar e comparar os modelos", tam=17, cor=BRANCO,
          negrito=True, ancora=MSO_ANCHOR.MIDDLE)
    texto(s, M + w_tr + 0.2, yb + 0.55, 8.9 - w_tr - 0.3, 0.8, f"{br_int(n_te)} guardados",
          tam=15, cor=BRANCO, negrito=True, ancora=MSO_ANCHOR.MIDDLE)
    texto(s, M, yb + 1.5, 8.9, 0.5,
          "Os municípios guardados só foram usados uma vez, no teste final.",
          tam=16, cor=TINTA_2)
    xr = M + 9.3
    caixa(s, xr, Y0 + 0.1, CW - 9.3, 3.95, SUPERFICIE)
    texto(s, xr + 0.3, Y0 + 0.35, CW - 9.9, 0.4, "Atenção ao Piauí", tam=18, negrito=True)
    numero_grande(s, xr + 0.3, Y0 + 0.8, CW - 9.9, f"{int(pi['pares_validos'])}",
                  f"municípios na base, de {int(pi['municipios_no_arquivo_t'])}. "
                  "A maioria não aparece no arquivo de 2024.",
                  cor=RF, tam=54, h_legenda=1.8)
    rodape(s, 3, total, "Fontes: preparacao-split.csv, cobertura-nordeste-uf.csv. "
                        "Dados agregados por município, sem dado pessoal (LGPD).")
    notas(s, "Pareamos 2023 e 2024 pelo código IBGE e ficamos com os municípios do Nordeste "
             "que informaram a perda nos dois anos. A divisão treino/teste foi feita antes de "
             "qualquer ajuste. Mantivemos valores extremos: tirá-los usaria o próprio resultado "
             "para escolher a amostra. Licença: as planilhas não têm licença explícita, então o "
             "pipeline baixa da fonte oficial e não redistribui os dados.")

    # 4 ----------------------------------------------------------------- metodo
    s = novo()
    titulo(s, "O adversário é repetir o ano anterior",
           "Um modelo só serve se errar menos do que essa regra simples.")
    colunas = [
        ("Quem compete", [
            ("Repetir 2023", "a perda do ano passado vira a previsão", PERS),
            ("Ridge", "uma soma ponderada dos indicadores", RIDGE),
            ("Random Forest", "centenas de árvores de decisão", RF),
            ("KNN", "a média dos municípios mais parecidos", KNN),
        ]),
        ("Como medimos", [
            ("50 rodadas", "em cada uma, treina numa parte e mede na outra", None),
            ("Mesmas rodadas", "para todos os modelos, comparação justa", None),
            ("Ajuste às cegas", "nenhum ajuste olha a parte usada para medir", None),
        ]),
        ("O que conta como vitória", [
            ("Erro médio", "quantos pontos percentuais a previsão erra, em média", None),
            ("Diferença real", "dois testes estatísticos precisam concordar", None),
            ("Diferença útil", "ganho acima de 1 ponto, combinado antes", None),
        ]),
    ]
    for c, (cab, itens) in enumerate(colunas):
        x = M + c * (w3 + 0.3)
        caixa(s, x, Y0, w3, 4.6, SUPERFICIE)
        texto(s, x + 0.35, Y0 + 0.3, w3 - 0.7, 0.5, cab, tam=20, negrito=True)
        for i, (forte, fraco, cor) in enumerate(itens):
            yy = Y0 + 1.0 + i * 0.88
            dx = 0
            if cor is not None:
                caixa(s, x + 0.35, yy + 0.09, 0.2, 0.2, cor, forma=MSO_SHAPE.OVAL)
                dx = 0.35
            texto(s, x + 0.35 + dx, yy, w3 - 0.7 - dx, 0.85, [
                [(forte, {"negrito": True, "tam": 17})],
                [(fraco, {"tam": 14, "cor": TINTA_2})]], depois=0, entrelinha=1.0)
    rodape(s, 4, total, "Validação cruzada 5×10 aninhada; Friedman, Wilcoxon com Holm e t corrigido "
                        "de Nadeau–Bengio (detalhes no artigo).")
    notas(s, "Termos técnicos, para a arguição: a métrica é o MAE (erro absoluto médio) em "
             "pontos percentuais, na mesma unidade do alvo; acurácia não se aplica a um alvo "
             "contínuo. As 50 rodadas são uma validação cruzada 5×10, e o ajuste de "
             "hiperparâmetros é aninhado. Testes: Friedman para os quatro modelos; Wilcoxon com "
             "correção de Holm no par a par; e o t de Nadeau–Bengio, porque as rodadas "
             "compartilham municípios e o Wilcoxon sozinho fica otimista. O mínimo de 1 ponto "
             "foi fixado antes de ver os resultados.")

    # 5 ------------------------------------------------------------ CV com IC
    s = novo()
    titulo(s, "O Random Forest erra menos, mas pouco",
           "Erro médio da previsão em 50 rodadas, em pontos percentuais. Menor é melhor.")
    ordem = cv.sort_values("posicao").index
    itens = [(NOME[m], cv.loc[m, "mae_media_pp"], cv.loc[m, "mae_ic95_inferior_pp"],
              cv.loc[m, "mae_ic95_superior_pp"], COR[m]) for m in ordem]
    ponto_ic(s, M, Y0 + 0.15, 7.5, 4.5, itens, (6, 11, 1),
             "Erro médio (pontos). Barra: intervalo de 95%",
             ref=cv.loc["persistencia", "mae_media_pp"])
    xr = PX
    caixa(s, xr, Y0 + 0.15, PW, 4.4, SUPERFICIE)
    numero_grande(s, xr + 0.35, Y0 + 0.4, PW - 0.7, br(ganho),
                  "ponto a menos de erro que repetir 2023", cor=RF, tam=54)
    texto(s, xr + 0.35, Y0 + 2.2, PW - 0.7, 2.2, [
        [(f"Vence em {int(rf_p['folds_a_vence'])} de 50 rodadas: ", {"negrito": True}),
         ("a diferença é real.", {})],
        [("Mas fica abaixo de 1 ponto, ", {"negrito": True}),
         ("o mínimo que combinamos para chamar de útil.", {})],
    ], tam=16, depois=10)
    rodape(s, 5, total, "Linha cinza: erro de repetir 2023. Fontes: cv-repetida-resumo.csv, "
                        "teste-comparacoes-pareadas.csv")
    notas(s, f"Random Forest: {br(cv.loc['random_forest', 'mae_media_pp'])} pontos de erro "
             f"médio; repetir 2023: {br(cv.loc['persistencia', 'mae_media_pp'])}. Ganho de "
             f"{br(ganho)} ponto, intervalo de 95% de {br(rf_p['ganho_ic95_inferior_pp'])} a "
             f"{br(rf_p['ganho_ic95_superior_pp'])}; p corrigido = "
             f"{br(rf_p['p_holm_nadeau_bengio'], 3)}. Friedman: qui-quadrado de "
             f"{br(d['fr']['qui_quadrado'], 1)}, p < 0,0001. Ridge empata com repetir 2023 e "
             "o KNN é o pior. Conclusão: estatisticamente real, praticamente modesto.")

    # 6 ---------------------------------------------------------------- holdout
    s = novo()
    titulo(s, "No teste final, o ganho não se confirma",
           f"Erro médio em {int(rf_h['n_municipios'])} municípios guardados até o fim, "
           "em pontos percentuais.")
    itens = [
        (NOME["random_forest"], rf_h["mae_pp"], rf_h["mae_ic95_inferior_pp"],
         rf_h["mae_ic95_superior_pp"], RF),
        (NOME["persistencia"], pe_h["mae_pp"], pe_h["mae_ic95_inferior_pp"],
         pe_h["mae_ic95_superior_pp"], PERS),
    ]
    ponto_ic(s, M, Y0 + 0.15, 7.5, 3.4, itens, (6, 12, 1),
             "Erro médio (pontos). Barra: intervalo de 95%")
    xr = PX
    caixa(s, xr, Y0 + 0.15, PW, 4.4, SUPERFICIE)
    numero_grande(s, xr + 0.35, Y0 + 0.4, PW - 0.7,
                  br(-rf_h['delta_mae_vs_persistencia_pp']),
                  "ponto a menos: o mesmo ganho das 50 rodadas", cor=RF, tam=54)
    texto(s, xr + 0.35, Y0 + 2.2, PW - 0.7, 2.2, [
        [("Mas o intervalo vai de ", {}),
         (f"{br_sinal(rf_h['delta_ic95_inferior_pp'])} a {br_sinal(rf_h['delta_ic95_superior_pp'])}",
          {"negrito": True}),
         (" e inclui o zero.", {})],
        [(f"{int(rf_h['n_municipios'])} municípios não bastam para confirmar um ganho tão pequeno.",
          {"cor": TINTA_2})],
    ], tam=16, depois=10)
    texto(s, M, Y0 + 4.0, 7.4, 0.8,
          "Os dois erram mais aqui do que nas rodadas, inclusive repetir 2023. "
          "Esses municípios simplesmente mudaram mais de um ano para o outro.",
          tam=15, cor=TINTA_2)
    rodape(s, 6, total, "Intervalos por bootstrap de municípios. Fonte: holdout-metricas.csv")
    notas(s, f"Teste final, feito uma única vez. Random Forest: {br(rf_h['mae_pp'])}; repetir "
             f"2023: {br(pe_h['mae_pp'])}. A diferença tem o mesmo tamanho da validação, mas o "
             "intervalo cruza o zero. A leitura honesta: consistente com a etapa anterior, sem "
             "evidência adicional forte. Não é sobreajuste: o baseline, que não ajusta nada, "
             "piorou na mesma proporção.")

    # 7 --------------------------------------------------------------- alerta
    s = novo()
    titulo(s, "Menos municípios críticos ficam sem alerta",
           "Municípios acima do limite de perda que não receberiam alerta, no teste final.")
    al = d["alerta"]
    limites = sorted(al["limite_pct"].unique())
    vmax = float(al["falsos_negativos"].max())
    base_y, alt_max = Y0 + 3.7, 2.7
    larg_g = 2.2
    for g, lim in enumerate(limites):
        gx = M + 0.2 + g * (larg_g + 0.35)
        for b, modelo in enumerate(("persistencia", "random_forest")):
            v = float(al[(al["limite_pct"] == lim) & (al["modelo"] == modelo)]
                      ["falsos_negativos"].iloc[0])
            hb = alt_max * v / vmax
            bx = gx + b * 1.05
            caixa(s, bx, base_y - hb, 0.95, hb, COR[modelo])
            texto(s, bx, base_y - hb - 0.5, 0.95, 0.45, str(int(v)), tam=20, negrito=True,
                  alinh=PP_ALIGN.CENTER)
        acima = int(al[(al["limite_pct"] == lim)]["municipios_acima"].iloc[0])
        texto(s, gx, base_y + 0.12, 2.0, 0.7, [
            [(f"Limite {int(lim)}%", {"negrito": True, "tam": 17})],
            [(f"{acima} acima do limite", {"tam": 13, "cor": TINTA_2})]],
            alinh=PP_ALIGN.CENTER, depois=0)
    linha(s, M + 0.1, base_y, M + 0.3 + 3 * larg_g + 2 * 0.35, base_y, TINTA_2, 1.0)
    for i, (modelo, rot) in enumerate((("persistencia", "Repetir 2023"),
                                       ("random_forest", "Random Forest"))):
        caixa(s, M + 0.3 + i * 2.4, Y0 + 0.05, 0.25, 0.25, COR[modelo])
        texto(s, M + 0.65 + i * 2.4, Y0, 2.0, 0.35, rot, tam=15)
    xr = PX
    caixa(s, xr, Y0 + 0.15, PW, 4.4, SUPERFICIE)
    texto(s, xr + 0.35, Y0 + 0.45, PW - 0.7, 3.9, [
        [("Use um limite entre 30% e 40%.", {"negrito": True, "tam": 20})],
        [("Nesses limites, o modelo esquece menos municípios críticos, com alguns "
          "alarmes falsos a mais.", {"cor": TINTA_2})],
        [("Em 50% ele piora: ", {"negrito": True, "cor": RF}),
         ("puxa as previsões extremas para a média.", {"cor": TINTA_2})],
    ], tam=16, depois=12)
    rodape(s, 7, total, "Fonte: holdout-alerta-limites.csv")
    notas(s, "Aqui o ganho pequeno vira algo concreto: nos limites de 30% e 40%, o Random "
             "Forest deixa menos municípios de perda alta sem avaliação, que é o erro mais caro "
             "para a meta 6.4. Em 50% ele perde para a regra simples, porque suaviza os extremos. "
             "O limite oficial deve ser validado com quem decide.")

    # 8 -------------------------------------------------------- interpretacao
    s = novo()
    titulo(s, "O modelo se apoia na perda do ano anterior",
           "Quanto o erro aumenta se embaralharmos cada informação (pontos percentuais).")
    imp = d["imp"].head(5)
    itens = []
    for _, r in imp.iterrows():
        rot = ROTULO_PREDITOR.get(r["preditor"], str(r["descricao"])[:34])
        cor = RF if r["preditor"] == "alvo_t" else PERS
        itens.append((rot, float(r["aumento_mae_media_pp"]), cor,
                      br(r["aumento_mae_media_pp"], 1)))
    barras_h(s, M, Y0 + 0.2, 7.4, itens, vmax=float(imp["aumento_mae_media_pp"].max()),
             rot_w=3.4, h_barra=0.5, gap=0.32, tam=17)
    texto(s, M, Y0 + 4.3, 7.4, 0.5,
          "Importância mostra o que o modelo usa, não a causa das perdas.",
          tam=15, cor=TINTA_2)
    e = d["erros"].iloc[0]
    xr = PX
    caixa(s, xr, Y0 + 0.15, PW, 4.4, SUPERFICIE)
    texto(s, xr + 0.35, Y0 + 0.4, PW - 0.7, 0.4, "O maior erro do teste", tam=18, negrito=True)
    texto(s, xr + 0.35, Y0 + 0.95, PW - 0.7, 0.9,
          f"{br(e['perda_2023_pct'], 0)}% → {br(e['perda_2024_pct'], 0)}%",
          tam=40, negrito=True, cor=RF)
    texto(s, xr + 0.35, Y0 + 2.0, PW - 0.7, 2.4, [
        [(f"{e['municipio']}/{e['uf']}, de 2023 para 2024.", {"negrito": True})],
        [("Nenhum indicador antecipa um salto assim. Provável erro de preenchimento: "
          "o dado deve ser conferido antes de prever.", {"cor": TINTA_2})],
    ], tam=16, depois=8)
    rodape(s, 8, total, "Importância por permutação. Fontes: importancia-atributos.csv, "
                        "holdout-maiores-erros.csv")
    notas(s, "Embaralhar a perda de 2023 aumenta o erro em "
             f"{br(imp.iloc[0]['aumento_mae_media_pp'], 1)} pontos; o resto soma pouco. Perda "
             "por ligação e consumo sobre volume distribuído são outras formas de medir a mesma "
             "perda. Os maiores erros são saltos de um ano para o outro; neles repetir 2023 erra "
             "o mesmo. Em alguns municípios o Random Forest erra mais, porque puxa para a média.")

    # 9 ------------------------------------------------------------ limitacoes
    s = novo()
    titulo(s, "Onde o modelo não deve ser usado",
           "Nesses casos, repetir o valor do ano anterior é a melhor escolha.")
    ut, rn = d["uf_todas"], d["rn"]
    blocos = [
        (f"{br_sinal(ut.loc['random_forest', 'delta_vs_persistencia_pp'])}",
         "Estado sem dados no treino",
         "pontos de erro a mais que repetir 2023. O modelo aprende o padrão de cada "
         "companhia estadual."),
        (f"{br_sinal(rn['delta_vs_persistencia_pp'])}",
         "Rio Grande do Norte",
         f"pontos de erro a mais no teste ({int(rn['n_municipios'])} municípios)."),
        (f"{int(pi['pares_validos'])}",
         "Piauí",
         "municípios na base: poucos demais para confiar."),
    ]
    for i, (num, cab, desc) in enumerate(blocos):
        x = M + i * (w3 + 0.3)
        caixa(s, x, Y0, w3, 3.3, SUPERFICIE)
        texto(s, x + 0.35, Y0 + 0.25, w3 - 0.7, 0.9, num, tam=48, negrito=True, cor=RF)
        texto(s, x + 0.35, Y0 + 1.2, w3 - 0.7, 0.45, cab, tam=19, negrito=True)
        texto(s, x + 0.35, Y0 + 1.7, w3 - 0.7, 1.5, desc, tam=15, cor=TINTA_2)
    texto(s, M, Y0 + 3.65, CW, 1.1, [
        [("Também: ", {"negrito": True}),
         ("só uma virada de ano medida (2023 para 2024), e os dados são informados pelas "
          "próprias companhias. Não use para decidir investimentos nem para ranquear municípios.",
          {"cor": TINTA_2})]], tam=16)
    rodape(s, 9, total, "Fontes: sensibilidade-cv-por-uf.csv, holdout-subgrupos.csv, "
                        "cobertura-nordeste-uf.csv")
    notas(s, "O risco de uso indevido mais sério: aplicar o modelo a um estado sem dados de "
             "treino. Quando deixamos um estado inteiro de fora, o Random Forest erra "
             f"{br(ut.loc['random_forest', 'mae_pp'])} contra "
             f"{br(ut.loc['persistencia', 'mae_pp'])} de repetir 2023. No RN, PI e em estados "
             "não vistos, a recomendação é usar a regra simples.")

    # 10 ----------------------------------------------------------- demo docker
    s = novo(escuro=True)
    titulo(s, "Um comando reproduz tudo",
           "Em qualquer computador com Docker, do download dos dados aos slides.", escuro=True)
    caixa(s, M, Y0, CW, 0.95, SUPERFICIE_ESCURA)
    texto(s, M + 0.35, Y0, CW - 0.7, 0.95, "docker run --rm grupo-02", tam=30, negrito=True,
          cor=BRANCO, fonte="Courier New", ancora=MSO_ANCHOR.MIDDLE)
    passos = [
        "Baixa as planilhas oficiais e confere que são as mesmas da auditoria",
        "Treina e compara os quatro modelos nas 50 rodadas",
        "Faz o teste final uma única vez",
        "Gera as tabelas do artigo e estes slides",
    ]
    texto(s, M, Y0 + 1.35, 5.6, 3.4, [[("→  ", {"cor": RF, "negrito": True}), (p, {})]
                                     for p in passos], tam=17, cor=BRANCO, depois=14)
    caixa(s, M + 6.0, Y0 + 1.3, CW - 6.0, 3.4, SUPERFICIE_ESCURA)
    texto(s, M + 6.3, Y0 + 1.5, CW - 6.6, 3.1, _trecho_docker(raiz), tam=11, cor=AGUA_CLARA,
          fonte="Courier New", depois=1)
    rodape(s, 10, total, "Trecho real de reports/reproducao-docker.txt (ambiente limpo, cerca "
                         "de 2 minutos)", escuro=True)
    notas(s, "Demonstração ao vivo ou vídeo de 30 s. Antes: docker build -t grupo-02 . O "
             "container parte do zero, baixa os dados, confere o SHA-256, roda as etapas e "
             "imprime os resultados. Imagem fixada por digest, versões com == e semente 42.")

    # 11 --------------------------------------------------------------- fecho
    s = novo(escuro=True)
    titulo(s, "Resposta: sim, mas por pouco", escuro=True)
    colunas = [
        ("O que descobrimos", [
            f"O modelo erra {br(ganho)} ponto a menos que repetir 2023",
            "O ganho é real nas rodadas, mas não se confirma no teste final",
        ]),
        ("Como usar", [
            "Como lista de prioridade, revisada por uma pessoa",
            "Limite de alerta entre 30% e 40%",
            "Conferir o dado quando a perda muda mais de 30 pontos",
        ]),
        ("O que faríamos diferente", [
            "Juntar mais anos do SINISA e testar no tempo",
            "Incluir dados da rede: idade, pressão e setores",
            "Definir o limite junto com a equipe de operação",
        ]),
    ]
    for c, (cab, itens_c) in enumerate(colunas):
        x = M + c * (w3 + 0.3)
        caixa(s, x, 1.7, w3, 3.9, SUPERFICIE_ESCURA)
        texto(s, x + 0.35, 2.0, w3 - 0.7, 0.5, cab, tam=21, negrito=True, cor=RF)
        texto(s, x + 0.35, 2.75, w3 - 0.7, 2.8, itens_c, tam=17, cor=BRANCO, depois=16)
    texto(s, M, 5.95, CW, 0.5, "O modelo apoia a escolha da equipe. Não decide sozinho.",
          tam=20, negrito=True, cor=BRANCO)
    rodape(s, 11, total, "Código, dados e artigo: github.com/alanHsiqueira/ml_projeto_av2_facape "
                         "(tag v1.0-entrega)", escuro=True)
    notas(s, "Fechamento (1 min). Responder à pergunta, dar a recomendação de uso e dizer o "
             "que faríamos diferente. Perguntas esperadas: por que MAE (unidade do alvo, fácil de "
             "explicar); por que esse teste (folds dependentes, por isso o t corrigido); o que o "
             "modelo erra (saltos entre anos); risco de uso indevido (estado sem dados no treino).")

    destino = raiz / "slides" / "apresentacao-g02.pptx"
    destino.parent.mkdir(parents=True, exist_ok=True)
    prs.save(destino)
    return destino
