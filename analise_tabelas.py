import math
import sys

import numpy as np
import pandas as pd
from scipy import stats
from openpyxl.styles import Font, Alignment

CSV = sys.argv[1] if len(sys.argv) > 1 else "Planilha_tratado_v01.csv"
XLSX = sys.argv[2] if len(sys.argv) > 2 else "tabelas_AP2.xlsx"
ALPHA = 0.05

# ---------------------------------------------------------------------------
# 0. Leitura e preparação dos dados
# ---------------------------------------------------------------------------
df = pd.read_csv(CSV, sep=";", encoding="utf-8-sig")
n = len(df)

ROT_MEIO = {
    "Onibus": "Ônibus",
    "Carro": "Carro",
    "Aplicativo (Uber/99) ou taxi": "Aplicativo (Uber/99) ou táxi",
    "Moto": "Moto",
    "A pe": "A pé",
}
ROT_ATRASO = {
    "Nunca": "Nunca",
    "Raramente": "Raramente",
    "As vezes": "Às vezes",
    "Frequentemente": "Frequentemente",
    "Sempre": "Sempre",
}
ORDEM_ATRASO = ["Nunca", "Raramente", "As vezes", "Frequentemente", "Sempre"]
GRUPO_ATRASO = {"Nunca": "NR", "Raramente": "NR", "As vezes": "AV",
                "Frequentemente": "FS", "Sempre": "FS"}
COLS_ATRASO = ["NR", "AV", "FS"]
ROT_COLS_ATRASO = ["Nunca ou raramente", "Às vezes", "Frequentemente ou sempre"]
df["AtrasoG"] = df["Frequencia_atraso"].map(GRUPO_ATRASO)

# Faixas de tempo e de coeficiente de rendimento (escolhas do grupo)
ROT_TEMPO = ["Até 30 min", "31 a 60 min", "Mais de 60 min"]
df["TempoF"] = pd.cut(df["Tempo"], [0, 30, 60, 10_000], labels=ROT_TEMPO)
ROT_CR = ["Menos de 7,0", "De 7,0 a menos de 8,5", "8,5 ou mais"]
df["CRF"] = pd.cut(df["Coeficiente"], [0, 7, 8.5, 10.1], right=False, labels=ROT_CR)

tabelas = {}  # nome da aba -> (título, DataFrame)


def guarda(aba, titulo, tabela):
    tabelas[aba] = (titulo, tabela)
    print("\n" + titulo)
    print(tabela.to_string(index=False))


def tabela_classes(coluna):
    x = df[coluna]
    k = int(round(1 + 3.322 * math.log10(n)))
    h = math.ceil((x.max() - x.min()) / k)
    inicio = int(x.min())
    bordas = [inicio + i * h for i in range(k + 1)]
    if bordas[-1] <= x.max():          # garante que o maior valor entra na última classe
        bordas.append(bordas[-1] + h)
        k += 1
    fi = pd.cut(x, bordas, right=False).value_counts(sort=False).values
    fr = fi / n * 100
    t = pd.DataFrame({
        "Classes": [f"{bordas[i]} |— {bordas[i + 1]}" for i in range(k)],
        "Ponto médio (xi)": [(bordas[i] + bordas[i + 1]) / 2 for i in range(k)],
        "fi": fi,
        "fr (%)": fr.round(1),
        "Fi": np.cumsum(fi),
        "Fr (%)": np.cumsum(fr).round(1),
    })
    total = pd.DataFrame([{"Classes": "Total", "Ponto médio (xi)": np.nan,
                           "fi": fi.sum(), "fr (%)": 100.0, "Fi": np.nan, "Fr (%)": np.nan}])
    return pd.concat([t, total], ignore_index=True), k, h


t1, k1, h1 = tabela_classes("Tempo")
guarda("T1_classes_tempo",
       f"Tabela 1 – Tempo de deslocamento (min) | Sturges k = {k1}, h = {h1}", t1)
t2, k2, h2 = tabela_classes("Gasto")
guarda("T2_classes_gasto",
       f"Tabela 2 – Gasto semanal com o deslocamento (R$) | Sturges k = {k2}, h = {h2}", t2)


# ---------------------------------------------------------------------------
# 2. Tabelas simples (variáveis qualitativas)
# ---------------------------------------------------------------------------
def tabela_simples(serie, rotulos, ordem, nome):
    vc = serie.value_counts()
    vc = vc.reindex(ordem) if ordem is not None else vc 
    t = pd.DataFrame({nome: [rotulos[k] for k in vc.index],
                      "Frequência absoluta (fi)": vc.values,
                      "Frequência relativa (%)": (vc.values / n * 100).round(1)})
    total = pd.DataFrame([{nome: "Total", "Frequência absoluta (fi)": n,
                           "Frequência relativa (%)": 100.0}])
    return pd.concat([t, total], ignore_index=True)


guarda("T3_meio_transporte", "Tabela 3 – Meio de transporte (variável nominal)",
       tabela_simples(df["Meio"], ROT_MEIO, None, "Meio de transporte"))
guarda("T4_freq_atraso", "Tabela 4 – Frequência de atrasos (variável ordinal)",
       tabela_simples(df["Frequencia_atraso"], ROT_ATRASO, ORDEM_ATRASO, "Frequência de atraso"))


def dupla_entrada(linha, rot_linhas, chaves_linhas, coluna, chaves_colunas, rot_colunas, nome_linha):
    ct = pd.crosstab(df[linha], df[coluna]).reindex(index=chaves_linhas, columns=chaves_colunas, fill_value=0)
    rows = []
    for rot, ch in zip(rot_linhas, chaves_linhas):
        r = {nome_linha: rot}
        for c, rc in zip(chaves_colunas, rot_colunas):
            v = ct.loc[ch, c]
            r[rc] = f"{v} ({v / n * 100:.1f}%)".replace(".", ",")
        tot = ct.loc[ch].sum()
        r["Total"] = f"{tot} ({tot / n * 100:.1f}%)".replace(".", ",")
        rows.append(r)
    r = {nome_linha: "Total"}
    for c, rc in zip(chaves_colunas, rot_colunas):
        v = ct[c].sum()
        r[rc] = f"{v} ({v / n * 100:.1f}%)".replace(".", ",")
    r["Total"] = f"{n} (100,0%)"
    rows.append(r)
    return pd.DataFrame(rows), ct


CH_MEIO = list(ROT_MEIO.keys())
t5, ct5 = dupla_entrada("Meio", list(ROT_MEIO.values()), CH_MEIO, "AtrasoG", COLS_ATRASO,
                        ROT_COLS_ATRASO, "Meio de transporte")
guarda("T5_meio_x_atraso", "Tabela 5 – Meio de transporte × frequência de atrasos (n e % do total)", t5)
t6, _ = dupla_entrada("TempoF", ROT_TEMPO, ROT_TEMPO, "AtrasoG", COLS_ATRASO,
                      ROT_COLS_ATRASO, "Tempo de deslocamento")
guarda("T6_tempo_x_atraso", "Tabela 6 – Faixa de tempo × frequência de atrasos (n e % do total)", t6)
t7, _ = dupla_entrada("TempoF", ROT_TEMPO, ROT_TEMPO, "CRF", ROT_CR, ROT_CR, "Tempo de deslocamento")
guarda("T7_tempo_x_CR", "Tabela 7 – Faixa de tempo × faixa do coeficiente de rendimento (n e % do total)", t7)


VARS = [("Idade (anos)", "Idade"), ("Tempo (min)", "Tempo"),
        ("Gasto semanal (R$)", "Gasto"), ("Coeficiente (0 a 10)", "Coeficiente")]


def p_fmt(p):
    return "< 0,001" if p < 0.001 else f"{p:.3f}".replace(".", ",")


medidas = {"Medida": ["Média", "Mediana", "Moda", "Variância", "Desvio-padrão",
                      "Coeficiente de variação (%)", "Assimetria (g1)",
                      "Shapiro-Wilk (p-valor)", "Medida de tendência central indicada"]}
for rot, c in VARS:
    x = df[c]
    p_sw = stats.shapiro(x).pvalue
    medidas[rot] = [
        round(x.mean(), 2), round(x.median(), 2),
        " e ".join(f"{m:.2f}" for m in x.mode()),
        round(x.var(ddof=1), 2), round(x.std(ddof=1), 2),
        round(x.std(ddof=1) / x.mean() * 100, 1),
        round(stats.skew(x, bias=False), 2),
        p_fmt(p_sw),
        "Média" if p_sw >= ALPHA and abs(stats.skew(x, bias=False)) < 0.5 else "Mediana",
    ]
guarda("T8_medidas", "Tabela 8 – Medidas descritivas das variáveis quantitativas", pd.DataFrame(medidas))


t_crit = stats.t.ppf(1 - ALPHA / 2, n - 1)
linhas_ic = []
for rot, c in [("Tempo médio de deslocamento (min)", "Tempo"),
               ("Gasto semanal médio (R$)", "Gasto"),
               ("Coeficiente de rendimento médio", "Coeficiente")]:
    m = df[c].mean()
    ep = df[c].std(ddof=1) / math.sqrt(n)
    e = t_crit * ep
    linhas_ic.append([rot, m, ep, e, m - e, m + e])
for rot, k in [("Proporção que usa ônibus (%)", int((df["Meio"] == "Onibus").sum())),
               ("Proporção com atrasos frequentes ou sempre (%)", int((df["AtrasoG"] == "FS").sum()))]:
    p = k / n
    ep = math.sqrt(p * (1 - p) / n)
    e = 1.96 * ep
    linhas_ic.append([rot, p * 100, ep * 100, e * 100, (p - e) * 100, (p + e) * 100])
t9 = pd.DataFrame(linhas_ic, columns=["Parâmetro", "Estimativa", "Erro-padrão", "Margem de erro",
                                      "Limite inferior", "Limite superior"]).round(2)
guarda("T9_IC95", f"Tabela 9 – Intervalos de confiança de 95% (t = {t_crit:.3f}, {n - 1} g.l.)", t9)


with pd.ExcelWriter(XLSX, engine="openpyxl") as writer:
    for aba, (titulo, tabela) in tabelas.items():
        tabela.to_excel(writer, sheet_name=aba[:31], index=False, startrow=2)
        ws = writer.sheets[aba[:31]]
        ws["A1"] = titulo
        ws["A1"].font = Font(name="Arial", bold=True, size=11)
        for linha in ws.iter_rows(min_row=3):
            for cel in linha:
                cel.font = Font(name="Arial", size=10, bold=(cel.row == 3))
                cel.alignment = Alignment(horizontal="left" if cel.column == 1 else "center",
                                          vertical="center", wrap_text=True)
        for col in ws.columns:
            largura = max(len(str(c.value)) if c.value is not None else 0 for c in col[2:])
            ws.column_dimensions[col[0].column_letter].width = min(max(12, largura + 2), 45)
        fim = ws.max_row + 2
        ws.cell(row=fim, column=1, value=f"Valores calculados por analise_ap2.py a partir de {CSV} (n = {n}).").font = Font(name="Arial", italic=True, size=9)

print(f"\nPronto: {len(tabelas)} tabelas salvas em {XLSX}")