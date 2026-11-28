import base64
import glob
import json
import os

import pandas as pd
import plotly.express as px
import streamlit as st

APP_TITLE = "Collecte de données – Examen"
THEME = "violet"   # "violet" ou "rouge"
KOBO_URL = "https://ee.kobotoolbox.org/x/pj9B4Qlc"
GOOGLE_URL = "https://docs.google.com/forms/d/e/1FAIpQLSd_oLAyF2laWI5L3JuBmkdxdjGE6Vd_Wb6JTepJK1ytr0fcGg/viewform?embedded=true"

DATASETS = {
    "Books to Scrape": {
        "key": "books",
        "desc": "Livres collectés sur books.toscrape.com avec un outil de scraping sans code (no code).",
        "source": "https://books.toscrape.com",
        "color": "#6C5CE7",
    },
    "Dakar Auto": {
        "key": "dakar",
        "desc": "Annonces de véhicules collectées sur dakar-auto.com avec un outil de scraping sans code (no code).",
        "source": "https://dakar-auto.com",
        "color": "#00B894",
    },
    "Gaaraas": {
        "key": "gaaraas",
        "desc": "Annonces collectées sur gaaraas.com avec un outil de scraping sans code (no code).",
        "source": "https://gaaraas.com",
        "color": "#E17055",
    },
}

PALETTES = {
    "violet": {"primary": "#7C3AED", "secondary": "#A78BFA", "dark": "#5B21B6", "soft": "#17121F",
               "seq": ["#7C3AED", "#A78BFA", "#4C1D95", "#C4B5FD", "#6D28D9", "#DDD6FE"]},
    "rouge": {"primary": "#DC2626", "secondary": "#F87171", "dark": "#B91C1C", "soft": "#1F1213",
              "seq": ["#DC2626", "#F87171", "#7F1D1D", "#FCA5A5", "#B91C1C", "#FECACA"]},
}
P = PALETTES[THEME]
for _cfg in DATASETS.values():
    _cfg["color"] = P["primary"]
import plotly.io as pio
pio.templates["plotly_dark"].layout.paper_bgcolor = "rgba(0,0,0,0)"
pio.templates["plotly_dark"].layout.plot_bgcolor = "rgba(0,0,0,0)"
px.defaults.template = "plotly_dark"
px.defaults.color_discrete_sequence = P["seq"]

st.set_page_config(page_title=APP_TITLE, page_icon=None, layout="wide")

st.markdown(
    """
<style>
.stApp {background: #000000; color: #FFFFFF;}
.block-container {padding-top: 1.5rem;}
section[data-testid="stSidebar"] {background: __SOFT__; border-right: 1px solid __PRIMARY__66;}
.hero {
    background: linear-gradient(135deg, __DARK__ 0%, __PRIMARY__ 55%, __SECONDARY__ 100%);
    padding: 2rem 2.2rem; border-radius: 20px; color: #FFFFFF; margin-bottom: 1.5rem;
    box-shadow: 0 10px 30px __PRIMARY__44;
}
.hero h1 {margin: 0; font-size: 2.1rem; color: #FFFFFF;}
.hero p {margin: .4rem 0 0; opacity: .95; font-size: 1.05rem; color: #FFFFFF;}
.card {
    background: __SOFT__; border-radius: 16px; padding: 1.2rem 1.3rem;
    border-left: 6px solid var(--c, __PRIMARY__); margin-bottom: .8rem;
    box-shadow: none;
}
.card h3 {margin: 0 0 .3rem; font-size: 1.15rem; color: __SECONDARY__;}
.card p {margin: 0; color: #D9D9E3; font-size: .95rem;}
div[data-testid="stMetric"] {
    background: __SOFT__; border: 1px solid __PRIMARY__66; border-top: 4px solid __PRIMARY__;
    border-radius: 14px; padding: .9rem 1rem;
}
.stButton > button, .stDownloadButton > button, .stLinkButton > a {
    background: __PRIMARY__; color: #FFFFFF; border: none; border-radius: 10px;
}
.stLinkButton > a:hover, .stDownloadButton > button:hover {background: __DARK__; color: #FFFFFF;}
</style>
""".replace("__PRIMARY__", P["primary"]).replace("__SECONDARY__", P["secondary"])
      .replace("__DARK__", P["dark"]).replace("__SOFT__", P["soft"]),
    unsafe_allow_html=True,
)


def hero(title, subtitle):
    st.markdown(
        f'<div class="hero"><h1>{title}</h1><p>{subtitle}</p></div>',
        unsafe_allow_html=True,
    )


def card(title, text, color=P["primary"]):
    st.markdown(
        f'<div class="card" style="--c:{color}"><h3>{title}</h3><p>{text}</p></div>',
        unsafe_allow_html=True,
    )


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SKIP_CONVERT = ("url", "lien", "link", "image", "img", "tel", "phone", "id")


def find_file(key):
    for path in sorted(glob.glob(os.path.join(BASE_DIR, "*.xlsx"))):
        if key.lower() in os.path.basename(path).lower():
            return path
    return None


def clean(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
    for col in df.columns:
        if df[col].dtype == object and not any(k in col.lower() for k in SKIP_CONVERT):
            txt = (
                df[col].astype(str)
                .str.replace(r"[^\d,.\-]", "", regex=True)
                .str.replace(",", ".", regex=False)
            )
            num = pd.to_numeric(txt, errors="coerce")
            if num.notna().mean() >= 0.8:
                df[col] = num
    return df


@st.cache_data(show_spinner="Chargement des données…")
def load(path, sheet=0):
    return clean(pd.read_excel(path, sheet_name=sheet))


@st.cache_data
def sheets_of(path):
    return pd.ExcelFile(path).sheet_names


def page_home():
    hero(APP_TITLE, "Dashboard global des données collectées par web scraping et par formulaires.")

    rows = []
    for name, cfg in DATASETS.items():
        path = find_file(cfg["key"])
        if path:
            df = load(path)
            rows.append({"Jeu de données": name, "Lignes": len(df), "Colonnes": df.shape[1],
                         "Manquants (%)": round(df.isna().mean().mean() * 100, 1)})
    summary = pd.DataFrame(rows)

    if summary.empty:
        st.warning("Aucun fichier .xlsx trouvé à côté de app.py.")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("Jeux de données", len(summary))
        c2.metric("Total de lignes", f"{summary['Lignes'].sum():,}".replace(",", " "))
        c3.metric("Valeurs manquantes (moy.)", f"{summary['Manquants (%)'].mean():.1f} %")

        left, right = st.columns(2)
        with left:
            fig = px.bar(summary, x="Jeu de données", y="Lignes", color="Jeu de données",
                         text="Lignes", title="Nombre d'observations par source")
            fig.update_layout(showlegend=False)
            st.plotly_chart(fig, use_container_width=True)
        with right:
            fig = px.pie(summary, names="Jeu de données", values="Lignes", hole=0.5,
                         title="Répartition des données collectées")
            st.plotly_chart(fig, use_container_width=True)
        st.dataframe(summary, use_container_width=True, hide_index=True)

    st.subheader("Les sources")
    cols = st.columns(len(DATASETS))
    for col, (name, cfg) in zip(cols, DATASETS.items()):
        with col:
            card(name, cfg["desc"], cfg["color"])
            st.link_button("Voir le site source", cfg["source"], use_container_width=True)


def page_dataset(name, cfg):
    hero(name, cfg["desc"])
    path = find_file(cfg["key"])
    if not path:
        st.error(f"Fichier introuvable (mot-clé : « {cfg['key']} »). Mets le .xlsx dans le même dossier que app.py.")
        return

    sheet = 0
    sheets = sheets_of(path)
    if len(sheets) > 1:
        sheet = st.selectbox("Feuille Excel", sheets)
    df = load(path, sheet)

    num_cols = df.select_dtypes("number").columns.tolist()
    cat_cols = [c for c in df.columns if c not in num_cols and 1 < df[c].nunique() <= 60]

    # ---- Filtres
    with st.sidebar:
        st.markdown("### Filtres")
        if cat_cols:
            fcat = st.selectbox("Filtrer par", ["(aucun)"] + cat_cols)
            if fcat != "(aucun)":
                vals = st.multiselect(fcat, sorted(df[fcat].dropna().astype(str).unique()))
                if vals:
                    df = df[df[fcat].astype(str).isin(vals)]
        if num_cols:
            fnum = st.selectbox("Plage de valeurs sur", ["(aucune)"] + num_cols)
            if fnum != "(aucune)":
                lo, hi = float(df[fnum].min()), float(df[fnum].max())
                if lo < hi:
                    a, b = st.slider(fnum, lo, hi, (lo, hi))
                    df = df[df[fnum].between(a, b)]

    # ---- KPIs
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Lignes", f"{len(df):,}".replace(",", " "))
    k2.metric("Colonnes", df.shape[1])
    k3.metric("Colonnes numériques", len(num_cols))
    k4.metric("Valeurs manquantes", f"{df.isna().mean().mean() * 100:.1f} %")

    tab1, tab2, tab3 = st.tabs(["Données", "Dashboard", "Qualité"])

    with tab1:
        q = st.text_input("Rechercher un mot", placeholder="ex : Toyota, Dakar, Poetry…")
        view = df
        if q:
            mask = df.astype(str).apply(lambda s: s.str.contains(q, case=False, na=False)).any(axis=1)
            view = df[mask]
        st.dataframe(view, use_container_width=True, height=450)
        st.download_button("Télécharger en CSV", view.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"{cfg['key']}.csv", mime="text/csv")

    with tab2:
        if not num_cols and not cat_cols:
            st.info("Pas assez de colonnes exploitables pour un dashboard.")
        else:
            c1, c2 = st.columns(2)
            if num_cols:
                with c1:
                    n = st.selectbox("Variable numérique", num_cols, key="n1")
                    s = df[n].dropna()
                    if not s.empty:
                        m1, m2, m3 = st.columns(3)
                        m1.metric("Moyenne", f"{s.mean():,.2f}")
                        m2.metric("Médiane", f"{s.median():,.2f}")
                        m3.metric("Max", f"{s.max():,.2f}")
                    st.plotly_chart(px.histogram(df, x=n, nbins=30, title=f"Distribution de {n}",
                                                 color_discrete_sequence=[cfg["color"]]),
                                    use_container_width=True)
            if cat_cols:
                with c2:
                    c = st.selectbox("Variable catégorielle", cat_cols, key="c1")
                    top = df[c].astype(str).value_counts().head(15).reset_index()
                    top.columns = [c, "Effectif"]
                    st.plotly_chart(px.bar(top, x="Effectif", y=c, orientation="h",
                                           title=f"Top 15 – {c}", color_discrete_sequence=[cfg["color"]])
                                    .update_layout(yaxis={"categoryorder": "total ascending"}),
                                    use_container_width=True)
            if num_cols and cat_cols:
                st.plotly_chart(px.box(df, x=c, y=n, title=f"{n} selon {c}",
                                       color_discrete_sequence=[cfg["color"]]),
                                use_container_width=True)
            if len(num_cols) >= 2:
                a, b = st.columns(2)
                x = a.selectbox("Axe X", num_cols, index=0, key="x")
                y = b.selectbox("Axe Y", num_cols, index=1, key="y")
                st.plotly_chart(px.scatter(df, x=x, y=y, opacity=.7, title=f"{y} vs {x}",
                                           color_discrete_sequence=[cfg["color"]]),
                                use_container_width=True)
                st.plotly_chart(px.imshow(df[num_cols].corr(), text_auto=".2f", aspect="auto",
                                          color_continuous_scale="RdBu_r", title="Corrélations"),
                                use_container_width=True)

    with tab3:
        q1, q2 = st.columns(2)
        q1.metric("Doublons", int(df.duplicated().sum()))
        q2.metric("Colonnes avec manquants", int((df.isna().sum() > 0).sum()))
        miss = (df.isna().mean() * 100).round(1).reset_index()
        miss.columns = ["Colonne", "Manquants (%)"]
        st.plotly_chart(px.bar(miss, x="Colonne", y="Manquants (%)", title="Valeurs manquantes par colonne",
                               color_discrete_sequence=[cfg["color"]]), use_container_width=True)
        st.dataframe(df.describe(include="all").T, use_container_width=True)


def page_forms():
    hero("Formulaires", "Accède aux outils de collecte du projet.")
    c1, c2 = st.columns(2)
    with c1:
        card("Formulaire KoboToolbox", "Collecte de données sur le terrain via Kobo.", P["primary"])
        st.link_button("https://ee.kobotoolbox.org/x/pj9B4Qlc", KOBO_URL, use_container_width=True)
    with c2:
        card("Google", "Formulaire et document Google du projet.", P["secondary"])
        st.link_button("https://docs.google.com/forms/d/e/1FAIpQLSd_oLAyF2laWI5L3JuBmkdxdjGE6Vd_Wb6JTepJK1ytr0fcGg/viewform?embedded=true", GOOGLE_URL, use_container_width=True)


def show_output(out):
    kind = out.get("output_type")
    if kind == "stream":
        st.code("".join(out.get("text", []))[:3000])
    elif kind in ("execute_result", "display_data"):
        data = out.get("data", {})
        if "image/png" in data:
            st.image(base64.b64decode(data["image/png"]))
        elif "text/plain" in data:
            st.code("".join(data["text/plain"])[:3000])
    elif kind == "error":
        st.error(f"{out.get('ename', 'Erreur')} : {out.get('evalue', '')}")


def page_notebooks():
    hero("Notebooks", "Le code Selenium utilisé pour collecter les données, lisible directement ici.")
    files = sorted(glob.glob(os.path.join(BASE_DIR, "*.ipynb")))
    if not files:
        st.warning("Aucun fichier .ipynb trouvé à côté de app.py.")
        return
    names = [os.path.basename(f) for f in files]
    sel = st.selectbox("Choisir un notebook", names)
    path = files[names.index(sel)]
    with open(path, encoding="utf-8") as f:
        nb = json.load(f)
    cells = nb.get("cells", [])

    c1, c2, c3 = st.columns(3)
    c1.metric("Cellules", len(cells))
    c2.metric("Cellules de code", sum(c["cell_type"] == "code" for c in cells))
    show_out = c3.toggle("Afficher les résultats", True)
    st.divider()

    for cell in cells:
        src = "".join(cell.get("source", []))
        if not src.strip():
            continue
        if cell["cell_type"] == "markdown":
            st.markdown(src)
        elif cell["cell_type"] == "code":
            st.code(src, language="python")
            if show_out:
                for out in cell.get("outputs", []):
                    show_output(out)

    with open(path, "rb") as f:
        st.download_button("Télécharger le notebook", f.read(), file_name=sel)


PAGES = {"Accueil": page_home}
for _name, _cfg in DATASETS.items():
    PAGES[f"Données scrapées (no code) : {_name}"] = (lambda n=_name, c=_cfg: page_dataset(n, c))
PAGES["Scraping avec code : Notebooks"] = page_notebooks
PAGES["Formulaires de collecte"] = page_forms

with st.sidebar:
    st.markdown("## Fonctionnalités")
    choice = st.selectbox("Options", list(PAGES.keys()))
    st.divider()

PAGES[choice]()
