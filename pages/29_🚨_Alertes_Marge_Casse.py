"""SmartBuyer Hub · Alertes marge et casse — marges négatives et casse, Réseau ou Magasin.

Page de pilotage (usage personnel) : on charge l'export Power BI du jour (Département > Rayon > Famille > Article > Site)
et, si on l'a, l'historique des alertes ; on lit la vue Direction, on traite les actions, on envoie un message unique
aux parties prenantes et on télécharge le dossier du jour (Excel acheteurs, note direction, historique mis à jour).

Les calculs et les exports sont dans modules/alertes_marge_casse/engine.py (mêmes règles que la macro Excel des équipes).
Exports Excel : valeurs uniquement, aucune formule. Aucun historique n'est conservé dans le module : il passe par un fichier CSV.
"""
from __future__ import annotations

import html as _h
import pathlib
import sys

import pandas as pd
import streamlit as st

ROOT = pathlib.Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core import theme as T  # noqa: E402
from modules.alertes_marge_casse import engine as E  # noqa: E402

st.set_page_config(page_title="Alertes marge et casse · SmartBuyer", page_icon="🚨", layout="wide", initial_sidebar_state="expanded")
T.apply()

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
STATUT_BADGE = {"Nouveau": "info", "Persiste": "att", "Chronique": "crit"}


def esc(x) -> str:
    return _h.escape(str(x))


def table(df, **kw):
    st.dataframe(df, use_container_width=True, hide_index=True, **kw)


@st.cache_data(show_spinner=False)
def read_export(data: bytes, name: str):
    return E.load_export(data, name)


def delta_pill(cur: float, prev: float | None, label: str):
    """Écart en k FCFA par jour vs la veille : rouge si la perte ou la casse augmente."""
    if prev is None:
        return "", "mut", ""
    d = abs(cur) - abs(prev)
    return f"{'+' if d > 0 else '−' if d < 0 else ''}{abs(d) / 1000:,.0f} k".replace(",", " "), ("neg" if d > 0 else "pos" if d < 0 else "mut"), label


# ══════════════════════════════════════════════════════════════════════════════
# BARRE LATÉRALE
# ══════════════════════════════════════════════════════════════════════════════
T.sidebar_brand("🚨", "Alertes marge et casse")
T.sidebar_label("1 · Export Power BI du jour")
with st.sidebar:
    files = st.file_uploader("Export article × site (xlsx ou csv ;)", type=["xlsx", "xls", "csv"], key="amc_exports", accept_multiple_files=True,
                             help="Axes : Département, Rayon, Famille, Article, Site nom long. Pour démarrer sans historique, "
                                  "chargez les 3 derniers jours d'un coup : l'historique se reconstitue.")
T.sidebar_label("2 · Historique des alertes (facultatif)")
with st.sidebar:
    hist_file = st.file_uploader("historique_alertes.csv", type=["csv"], key="amc_hist",
                                 help="Fichier téléchargé la veille avec le dossier du jour.")
T.sidebar_label("3 · Articles assumés (facultatif)")
with st.sidebar:
    exc_file = st.file_uploader("Exceptions (xlsx ou csv)", type=["xlsx", "xls", "csv"], key="amc_exc",
                                help="Colonnes : Article (code ou libellé), Motif, Jusqu'au (jj/mm/aaaa, facultatif). "
                                     "Ces articles sortent des actions à traiter.")
T.sidebar_label("4 · Seuils")
with st.sidebar:
    s_marge = st.number_input("Marge très faible sous (%)", 0.0, 20.0, E.SEUIL_MARGE * 100, 0.5) / 100
    s_casse = st.number_input("Alerte casse dès (% du CA)", 0.0, 10.0, E.SEUIL_CASSE * 100, 0.1) / 100
    s_impact = st.number_input("Impact minimum par jour (FCFA)", 0, 100000, int(E.SEUIL_IMPACT), 1000)
    auteur = st.text_input("Signature du message", value="", placeholder="Prénom Nom, fonction")


# ══════════════════════════════════════════════════════════════════════════════
# ACCUEIL (avant dépôt)
# ══════════════════════════════════════════════════════════════════════════════
if not files:
    T.sidebar_footer("Mêmes règles que la macro Excel des équipes<br>Exports Excel : valeurs uniquement, sans formule")
    rows = [("Export Power BI du jour", "wait", "à déposer"), ("Historique des alertes", "wait", "facultatif"), ("Articles assumés", "wait", "facultatif")]
    T.landing_hero("MARGE NÉGATIVE ET <b>CASSE</b>",
                   "Où part la marge, où part la casse, et est-ce un sujet Réseau pour l'acheteur ou un cas isolé pour le magasin. "
                   "Une vue pour la direction, une liste d'actions pour les équipes et un message unique pour les parties prenantes.",
                   eyebrow="Alertes marge et casse · SmartBuyer Hub",
                   status=T.landing_status("Préparation de l'analyse", rows, "fichier obligatoire reçu", count=1))
    T.steps([("Exporter", "l'article × site de la veille dans Power BI"),
             ("Déposer", "l'export et, si on l'a, l'historique des alertes"),
             ("Lire", "la vue Direction : perte de marge, casse, évolution"),
             ("Agir", "les actions Réseau (acheteurs) et Magasin (magasins)"),
             ("Communiquer", "le message unique et le dossier du jour")])
    T.section("Avant de déposer")
    c1, c2, c3 = st.columns(3)
    with c1:
        T.columns_card("Colonnes attendues", [
            ("Export Power BI (une ligne par article × site)", ["Departement", "Rayon", "Famille", "Article", "Site nom long", "CA", "Marge",
                                                              "%Marge", "Marge Hors Promo", "Marge Promo", "Casse (Valeur)", "Casse (Qté)"]),
            ("Historique (fichier du module)", ["date", "cle", "type", "nature", "code", "article", "site", "rayon", "impact_jour"]),
            ("Exceptions", ["Article", "Motif", "Jusqu'au (facultatif)"]),
        ], "La période est lue dans les filtres de l'export (« Date est le ou après le … »). Une journée par export.")
    with c2:
        T.rules_card("📐 Règles de calcul", [
            ("Marge négative", "article × magasin avec marge < 0"),
            ("Marge très faible", f"marge entre 0 et {E.SEUIL_MARGE * 100:.0f} % : surveillance seule"),
            ("Réseau", f"≥ {E.SEUIL_RESEAU} magasins, ou ≥ 2 et la moitié de ceux qui vendent l'article"),
            ("Magasin", "cas isolé : le magasin agit"),
            ("Casse", f"alerte dès {E.SEUIL_CASSE * 100:.1f} % du CA par site et rayon ; Réseau si ≥ {E.SEUIL_RESEAU} magasins"),
            ("À traiter", f"impact ≥ {E.fmt(E.SEUIL_IMPACT)} FCFA par jour, hors articles assumés"),
        ])
    with c3:
        T.rules_card("🔁 Historique et statuts", [
            ("Nouveau", f"{T.badge('Nouveau', 'info')} absent la veille"),
            ("Persiste", f"{T.badge('Persiste', 'att')} déjà là hier"),
            ("Chronique", f"{T.badge('Chronique', 'crit')} {E.CHRONIQUE} jours d'export consécutifs ou plus"),
            ("Résolu", "présent hier, disparu aujourd'hui"),
            ("Où est l'historique ?", "dans un CSV que vous téléchargez avec le dossier du jour et rechargez le lendemain"),
        ])
    st.stop()


# ══════════════════════════════════════════════════════════════════════════════
# CHARGEMENT ET CALCUL
# ══════════════════════════════════════════════════════════════════════════════
try:
    with st.spinner("Lecture des exports…"):
        exports = sorted((read_export(f.getvalue(), f.name) for f in files), key=lambda e: e.date)
except ValueError as err:
    T.page_header("🚨", "Alertes marge et casse")
    T.alert("Export non reconnu", esc(err), "crit")
    st.stop()

exc = {}
if exc_file is not None:
    try:
        exc = E.load_exceptions(exc_file.getvalue(), exc_file.name)
    except Exception:  # noqa: BLE001
        T.alert("Fichier d'exceptions illisible", "Colonnes attendues : Article, Motif, Jusqu'au.", "att")

hist = None
if hist_file is not None:
    try:
        hist = E.read_history(hist_file.getvalue())
    except Exception as err:  # noqa: BLE001
        T.alert("Historique illisible", esc(err), "att")

dates = [e.date for e in exports]
if len(set(dates)) < len(dates):
    T.alert("Deux exports ont la même date", "Seul le dernier chargé pour cette date est conservé.", "att")
by_date = {e.date: e for e in exports}
exports = [by_date[d] for d in sorted(by_date)]

# les exports précédents alimentent l'historique ; le dernier est le jour affiché
for e in exports[:-1]:
    r_prev = E.compute(e, s_marge, s_casse, s_impact, exc)
    hist = E.merge_history(hist, E.hist_rows(r_prev))
ex = exports[-1]
res = E.compute(ex, s_marge, s_casse, s_impact, exc)
if hist is not None and not hist.empty and hist["date"].max() > ex.date.isoformat():
    T.alert("L'historique est plus récent que l'export", f"Dernier jour de l'historique : {hist['date'].max()}. Vérifiez la date de l'export chargé.", "att")
res = E.apply_history(res, hist, s_impact)
for p in ex.problemes:
    T.alert("À vérifier", esc(p), "att")
if ex.nb_jours > 1:
    T.alert(f"Export de {ex.nb_jours} jours", f"Le seuil d'impact est multiplié par {ex.nb_jours} ; le message le précise.", "info")

a, t = res.actions, res.a_traiter
st_ = res.statuts
n_res, n_mag = int((t["type"] == "Réseau").sum()), int((t["type"] == "Magasin").sum())
ca = res.ca or 1
per = ex.date.strftime("%d/%m/%Y") + ("" if ex.nb_jours == 1 else f" au {(ex.fin - pd.Timedelta(days=1)).strftime('%d/%m/%Y')}")
T.sidebar_footer(f"{len(ex.lignes):,} lignes article × site".replace(",", " ") + f"<br>{len(exports)} export(s) chargé(s)")

prev_perte = prev_casse = None
if st_ and hist is not None:
    pp, pc = E.day_totals(hist, st_["veille"])
    prev_perte, prev_casse = pp * res.nb_jours, pc * res.nb_jours

# ── bandeau et KPI ────────────────────────────────────────────────────────────
chips = [f"{ex.lignes['site'].nunique()} magasins", f"{len(t)} actions à traiter", f"{n_res} Réseau · {n_mag} Magasin"]
if st_:
    chips.append((f"{st_['chroniques']} chroniques", "alert") if st_["chroniques"] else ("Aucune alerte chronique", "ok"))
T.hero(f"PERTE DE MARGE · <b>{E.fmt_k(res.perte)}</b> FCFA", f"Export du {per}", chips, eyebrow="Alertes marge et casse")
dp, sp, rp = delta_pill(res.perte, prev_perte, f"vs {st_['veille'][8:]}/{st_['veille'][5:7]}" if st_ else "")
dc, sc, rc = delta_pill(res.casse, prev_casse, f"vs {st_['veille'][8:]}/{st_['veille'][5:7]}" if st_ else "")
T.kpi_row([
    T.kpi("Perte de marge", E.fmt_k(res.perte), dp, sp, rp or f"{E.pct(abs(res.perte) / ca)} du CA", "blue", "💸", "FCFA"),
    T.kpi("Casse", E.fmt_k(res.casse), dc, sc, rc or f"{E.pct(abs(res.casse) / ca, 2)} du CA", "violet", "🗑️", "FCFA"),
    T.kpi("Part des promos", f"{abs(E.part_promo(res)) * 100:.0f}", "", "mut", "de la perte de marge", "teal", "🏷️", "%"),
    T.kpi("Actions à traiter", str(len(t)), f"{n_res} Réseau", "mut", f"≥ {E.fmt(res.seuil_impact)} FCFA", "", "🎯"),
])

tab0, tab1, tab2, tab3 = st.tabs(["🎯 Direction", f"📋 Actions · {len(t)}", "🏪 Magasins", "✉️ Communiquer"])

# ── Direction ─────────────────────────────────────────────────────────────────
with tab0:
    if st_:
        T.section(f"Évolution depuis le {pd.Timestamp(st_['veille']).strftime('%d/%m')}")
        T.kpi_row([T.kpi("Nouvelles alertes", str(st_["nouveaux"]), "", "mut", "absentes la veille", "blue", "🆕"),
                   T.kpi("Chroniques", str(st_["chroniques"]), "", "neg" if st_["chroniques"] else "pos", f"{E.CHRONIQUE} jours consécutifs ou plus", "violet", "🔁"),
                   T.kpi("Résolues", str(st_["resolues"]), "", "pos", "présentes la veille, disparues", "teal", "✅")])
    else:
        T.alert("Pas d'historique chargé", "Les statuts Nouveau, Persiste et Chronique apparaissent dès qu'un historique est chargé "
                "(ou 2 exports ou plus d'un coup).", "info")
    left, right = st.columns([1.2, 1])
    with left:
        T.section("Ce qu'il faut retenir")
        lines = []
        tf = E.top_famille_perte(res)
        if tf:
            lines.append(f"La famille <b>{esc(tf[0].lower())}</b> pèse {tf[1] * 100:.0f} % de la perte de marge.")
        tops = a[(a["nature"] == "Marge") & (a["type"] != "Surveillance")].head(10)["impact"].sum()
        tot = res.perte or 1
        lines.append(f"Les 10 plus gros articles concentrent <b>{tops / tot * 100:.0f} %</b> de la perte de marge.")
        td = E.top_dep_casse(res)
        if td:
            lines.append(f"<b>{td[1] * 100:.0f} %</b> de la casse est en {esc(td[0].lower())}.")
        s4 = res.casse_sites.head(4)
        if len(s4):
            lines.append(f"<b>{len(s4)} sites</b> concentrent {s4['part'].sum() * 100:.0f} % de la casse : {esc(', '.join(s4['site_c']))}.")
        lines.append(f"<b>{res.alertes_casse}</b> alertes casse site × rayon (≥ {E.pct(s_casse)} du CA).")
        T.card("<ul class='bul'>" + "".join(f"<li>{x}</li>" for x in lines) + "</ul>")
        T.section("Où agir")
        rows = []
        for ty, lab in (("Réseau", "Réseau : l'acheteur agit"), ("Magasin", "Magasin : le magasin agit")):
            m = a[(a["type"] == ty) & (a["nature"] == "Marge")]
            c = a[(a["type"] == ty) & (a["nature"] == "Casse")]
            rows.append(f"<tr><td>{lab}</td><td>{len(m)}</td><td class='neg'>{E.fmt(m['impact'].sum())}</td><td>{len(c)}</td><td class='neg'>{E.fmt(c['impact'].sum())}</td></tr>")
        T.card("<table class='tbl'><thead><tr><th>Type</th><th>Marge : lignes</th><th>Perte (FCFA)</th><th>Casse : lignes</th><th>Casse (FCFA)</th></tr></thead>"
               f"<tbody>{''.join(rows)}</tbody></table><div class='note'>Toutes les lignes, y compris sous le seuil d'impact.</div>")
    with right:
        T.section("Casse par site (% du CA)")
        cs = res.casse_sites.copy()
        vmax = cs["pcasse"].abs().max() or 1
        body = "".join(f"<div class='dv-row'><div>{esc(r.site_c)}<small>{E.fmt_k(r.casse)} FCFA</small></div>"
                       f"<div class='dv-track'><div class='dv-bar' style='left:0;width:{abs(r.pcasse) / vmax * 100:.0f}%;background:{T.RED}'></div></div>"
                       f"<b class='neg' style='text-align:right'>{E.pct(abs(r.pcasse), 2)}</b></div>"
                       for r in cs.sort_values("casse").head(10).itertuples())
        T.card(body)
    T.section("Par département")
    d = res.par_dep.sort_values("casse")
    body = "".join(f"<tr><td>{esc(r.dep)}</td><td>{E.fmt_m(r.ca)}</td><td>{E.pct(r.pm)}</td><td class='neg'>{E.fmt(r.perte_traiter)}</td>"
                   f"<td class='neg'>{E.fmt(r.casse)}</td><td>{E.pct(abs(r.pcasse), 2)}</td><td>{int(r.n_traiter)}</td></tr>" for r in d.itertuples())
    T.card("<table class='tbl'><thead><tr><th>Département</th><th>CA</th><th>% marge</th><th>Perte de marge (à traiter)</th><th>Casse</th><th>% casse / CA</th><th>Actions</th></tr></thead>"
           f"<tbody>{body}</tbody></table>")

# ── Actions ───────────────────────────────────────────────────────────────────
with tab1:
    f1, f2, f3, f4 = st.columns(4)
    sel_type = f1.multiselect("Type", ["Réseau", "Magasin"], default=["Réseau", "Magasin"])
    sel_nat = f2.multiselect("Nature", ["Marge", "Casse"], default=["Marge", "Casse"])
    rayons = sorted(t["ray"].unique())
    sel_ray = f3.multiselect("Rayon", rayons, default=[], placeholder="Tous", format_func=E.nom_court)
    sel_stat = f4.multiselect("Statut", ["Nouveau", "Persiste", "Chronique"], default=[], placeholder="Tous", disabled=not st_)
    show_all = st.toggle("Inclure les lignes sous le seuil d'impact et les articles assumés", value=False)
    base = a if show_all else t
    base = base[base["type"] != "Surveillance"]
    v = base[base["type"].isin(sel_type) & base["nature"].isin(sel_nat)]
    if sel_ray:
        v = v[v["ray"].isin(sel_ray)]
    if sel_stat:
        v = v[v["statut"].isin(sel_stat)]
    if v.empty:
        T.alert("Aucune action pour ce filtre", "Élargissez les filtres.", "att")
    else:
        T.section(f"{len(v)} ligne(s) · impact {E.fmt(v['impact'].sum())} FCFA")
        for r in v.head(15).itertuples():
            kind = "crit" if r.type == "Réseau" else "att"
            bad = [T.badge(r.type, "info" if r.type == "Réseau" else "att"), T.badge(r.nature, "info")]
            if getattr(r, "statut", ""):
                s_txt = r.statut + (f" · {r.jours} jours" if r.statut != "Nouveau" else "")
                bad.append(T.badge(s_txt, STATUT_BADGE.get(r.statut, "info")))
            if getattr(r, "evol", ""):
                bad.append(T.badge(r.evol, "crit" if r.evol == "Aggravé" else "ok"))
            if r.exception:
                bad.append(T.badge("Assumé", "ok"))
            T.html(f"<div class='alert-card alert-{kind}'><div style='display:flex;justify-content:space-between;gap:10px'>"
                   f"<div class='alert-title'>{esc(E.nom_court(r.art))}</div><b class='neg'>{E.fmt(r.impact)}</b></div>"
                   f"<div class='alert-line'>{' '.join(bad)}</div>"
                   f"<div class='alert-line'>{esc(E.nom_court(r.ray))} · {esc(r.magasins) if r.type == 'Magasin' else f'{r.n_mag} magasins : ' + esc(r.magasins)}</div>"
                   f"<div class='alert-line'><b>{esc(r.cause)}</b> (hypothèse) · {esc(r.action)}</div></div>")
        if len(v) > 15:
            st.caption(f"15 premières lignes sur {len(v)} : le tableau ci-dessous contient tout.")
        with st.expander("📑 Tableau complet", expanded=False):
            cols = {"type": "Type", "nature": "Nature", "ray": "Rayon", "art": "Article", "magasins": "Magasins", "impact": "Impact (FCFA)", "cause": "Cause probable",
                    "action": "Action suggérée", "statut": "Statut", "jours": "Jours"}
            table(v[[c for c in cols if c in v.columns]].rename(columns=cols))

# ── Magasins ──────────────────────────────────────────────────────────────────
with tab2:
    sr = res.casse_sites.sort_values("casse")
    sites = list(sr["site_c"])
    T.section("Casse en % du CA, rayons × sites")
    p = res.casse_sr.pivot_table(index="ray", columns="site_c", values="pcasse", aggfunc="sum").reindex(columns=sites[:8])
    p = p.loc[p.sum(axis=1).sort_values().index].head(12)
    head = "".join(f"<th>{esc(c)}</th>" for c in p.columns)
    body = ""
    for ray, row in p.iterrows():
        cells = ""
        for val in row:
            if pd.isna(val) or val == 0:
                cells += "<td class='mut'>·</td>"
            else:
                bg, fg = T.heat(val, 0.04)
                cells += f"<td class='hm' style='background:{bg};color:{fg};text-align:center'>{abs(val) * 100:.1f}</td>"
        body += f"<tr><td>{esc(E.nom_court(ray))}</td>{cells}</tr>"
    T.card(f"<table class='tbl'><thead><tr><th>Rayon</th>{head}</tr></thead><tbody>{body}</tbody></table>"
           "<div class='note'>Valeurs en % du CA du rayon sur le site. Les 8 sites à plus forte casse, les 12 rayons les plus touchés.</div>")
    T.section("Consigne à envoyer à un magasin")
    site = st.selectbox("Magasin", sites, key="amc_site")
    n_site = int(((t["type"] == "Magasin") & (t["magasins"] == site)).sum())
    st.caption(f"{n_site} action(s) à vérifier pour ce magasin. Le bouton de copie est en haut à droite du bloc.")
    st.code(E.consigne_magasin(res, site), language=None, wrap_lines=True)

# ── Communiquer ───────────────────────────────────────────────────────────────
with tab3:
    c1, c2 = st.columns([1.35, 1])
    with c2:
        T.section("Décisions attendues")
        st.caption("Une décision par ligne ; modifiez ou supprimez avant de copier.")
        dec_txt = st.text_area("Décisions", value="\n".join(E.default_decisions(res)), height=170, label_visibility="collapsed",
                               key=f"amc_dec_{ex.date}")
        T.section("Dossier du jour")
        T.card("<div style='font-size:13px;line-height:1.55'>Trois fichiers : l'Excel pour les acheteurs et les magasins (synthèse, à traiter, détail), "
               "la note direction d'une page, et l'historique mis à jour à recharger demain.</div>"
               "<div class='note'>Valeurs uniquement, aucune formule.</div>")
    decisions = [x.strip(" •-") for x in dec_txt.splitlines() if x.strip()]
    objet, corps = E.build_message(res, decisions, auteur)
    with c1:
        T.section("Message unique pour la direction")
        st.caption("Pour le CEO, le CFO, le COO et le directeur. Le bouton de copie est en haut à droite du bloc.")
        st.text_input("Objet", value=objet, key=f"amc_obj_{ex.date}")
        st.code(corps, language=None, wrap_lines=True)
    sig = (ex.date, len(ex.lignes), s_marge, s_casse, s_impact, len(exc), hist is None or len(hist), dec_txt, auteur)
    if st.button("Préparer le dossier du jour", type="primary", key="amc_prep", use_container_width=True):
        with st.spinner("Génération des fichiers (quelques secondes)…"):
            h_new = E.merge_history(hist, E.hist_rows(res))
            st.session_state["amc_dossier"] = dict(sig=sig, date=ex.date.strftime("%Y-%m-%d"), xl=E.build_excel_acheteurs(res),
                                                   note=E.build_note_direction(res, objet, corps), hist=E.history_csv(h_new), nh=h_new["date"].nunique())
    d = st.session_state.get("amc_dossier")
    if d and d["sig"] == sig:
        k1, k2, k3 = st.columns(3)
        k1.download_button("⬇️ Excel acheteurs", d["xl"], file_name=f"Alertes_Marge_Casse_{d['date']}.xlsx", mime=XLSX, key="amc_dl1", use_container_width=True)
        k2.download_button("⬇️ Note direction", d["note"], file_name=f"Note_Direction_Marge_Casse_{d['date']}.xlsx", mime=XLSX, key="amc_dl2", use_container_width=True)
        k3.download_button("⬇️ Historique mis à jour", d["hist"], file_name="historique_alertes.csv", mime="text/csv", key="amc_dl3", use_container_width=True)
        st.caption(f"Historique : {d['nh']} jour(s) d'export. Remplacez l'ancien fichier par celui-ci, il est à recharger demain avec l'export du jour.")
    elif d:
        T.alert("Les réglages ont changé", "Cliquez de nouveau sur « Préparer le dossier du jour ».", "att")
