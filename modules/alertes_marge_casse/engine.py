"""Moteur « Alertes marge et casse » : lecture de l'export PBI, alertes Réseau / Magasin, historique, message.

Mêmes règles que la macro Excel (Module_RapportMargesCasse.bas), pour que les deux outils donnent les mêmes chiffres.
Export attendu : Département > Rayon > Famille > Article > Site nom long (une ligne article × site par magasin).
"""
from __future__ import annotations

import datetime as dt
import io
import re
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

# ------------------------------------------------------------------ règles (identiques à la macro)
SEUIL_MARGE = 0.03          # marge très faible < 3 %
SEUIL_CASSE = 0.005         # alerte casse >= 0,5 % du CA (site × rayon)
SEUIL_IMPACT = 5000.0       # impact minimum par jour pour « À traiter »
SEUIL_RESEAU = 3            # Réseau : >= 3 magasins, ou >= 2 magasins et la moitié des magasins vendeurs
CHRONIQUE = 3               # alerte chronique à partir de N jours d'export consécutifs
VAR_SIGNIFICATIVE = 0.20    # variation d'impact jugée significative
HIST_JOURS = 60             # historique plafonné à 60 jours d'export

COLONNES = {
    "ca": "CA", "marge": "Marge", "pm": "%Marge", "mhp": "Marge Hors Promo", "mp": "Marge Promo",
    "cas": "Casse (Valeur)", "casq": "Casse (Qté)",
}
HIST_COLS = ["date", "cle", "type", "nature", "code", "article", "site", "rayon", "impact_jour"]


def fmt(n, dec=0) -> str:
    """Nombre entier à la française : 1 087 423."""
    if n is None or (isinstance(n, float) and np.isnan(n)):
        return "—"
    return f"{n:,.{dec}f}".replace(",", " ").replace(".", ",")


def fmt_k(n) -> str:
    return f"{abs(n) / 1000:,.0f} k".replace(",", " ")


def fmt_m(n) -> str:
    return f"{abs(n) / 1e6:,.2f} M".replace(",", " ").replace(".", ",")


def pct(v, dec=1) -> str:
    return "—" if v is None or pd.isna(v) else f"{v * 100:.{dec}f} %".replace(".", ",")


def code_art(s: str) -> str:
    s = str(s)
    return s.split(" - ", 1)[0].strip() if " - " in s else s.strip()


def nom_court(s: str) -> str:
    s = str(s)
    return s.split(" - ", 1)[1].strip() if " - " in s else s


# ====================================================================== lecture
@dataclass
class Export:
    lignes: pd.DataFrame            # une ligne article × site
    date: dt.date
    fin: dt.date
    nb_jours: int
    periode_trouvee: bool
    reste_ancien: int               # lignes résiduelles sous la ligne Total (ancien export mal effacé)
    ca_total: float
    problemes: list = field(default_factory=list)


def _footer_dates(col0: pd.Series):
    for v in col0.dropna().astype(str):
        i = v.find("Date est le ou")
        if i >= 0:
            d = re.findall(r"(\d{2})/(\d{2})/(\d{4})", v[i:])
            if len(d) >= 2:
                a = dt.date(int(d[0][2]), int(d[0][1]), int(d[0][0]))
                b = dt.date(int(d[1][2]), int(d[1][1]), int(d[1][0]))
                return a, b
    return None


def load_export(data: bytes, filename: str = "") -> Export:
    """Lit l'export PBI (xlsx ou csv ;) et retourne les lignes article × site."""
    if filename.lower().endswith((".csv", ".txt")):
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                raw = pd.read_csv(io.BytesIO(data), sep=";", encoding=enc, decimal=",")
                break
            except Exception:  # noqa: BLE001
                continue
        else:
            raise ValueError("Fichier illisible : encodage ou séparateur non reconnu.")
    else:
        raw = pd.read_excel(io.BytesIO(data))
    raw.columns = [str(c).strip() for c in raw.columns]
    need = ["Departement", "Rayon", "Famille", "Article", "Site nom long"]
    miss = [c for c in need + [COLONNES["ca"], COLONNES["marge"], COLONNES["cas"]] if c not in raw.columns]
    if miss:
        raise ValueError("Colonnes manquantes : " + ", ".join(miss) + ". Les cinq axes attendus : Departement, Rayon, Famille, Article, Site nom long.")
    col0 = raw["Departement"]
    pos_total = None
    for i, v in enumerate(col0):
        if isinstance(v, str) and v.strip() == "Total":
            pos_total = i
            break
    body = raw if pos_total is None else raw.iloc[:pos_total]
    tail = pd.Series([], dtype=object) if pos_total is None else raw.iloc[pos_total:]["Departement"]

    num = {k: v for k, v in COLONNES.items() if v in raw.columns}
    arr = {k: pd.to_numeric(body[v], errors="coerce").fillna(0.0).to_numpy() for k, v in num.items()}
    for k in COLONNES:
        arr.setdefault(k, np.zeros(len(body)))
    dep = ray = fam = art = None
    rows = []
    cols = (body["Departement"].tolist(), body["Rayon"].tolist(), body["Famille"].tolist(),
            body["Article"].tolist(), body["Site nom long"].tolist())
    for i in range(len(body)):
        a, b, c, d, e = (x[i] if isinstance(x[i], str) and x[i].strip() else None for x in cols)
        if a:
            dep, ray, fam, art = a, None, None, None
        if b:
            ray, fam, art = b, None, None
        if c:
            fam, art = c, None
        if d:
            art = d
        if e and e != "Total" and art and art != "Total" and ray and ray != "Total" and fam and fam != "Total":
            rows.append((dep, ray, fam, art, e, arr["ca"][i], arr["marge"][i], arr["pm"][i], arr["mhp"][i], arr["mp"][i],
                         arr["cas"][i], arr["casq"][i]))
    df = pd.DataFrame(rows, columns=["dep", "ray", "fam", "art", "site", "ca", "marge", "pm", "mhp", "mp", "cas", "casq"])
    if df.empty:
        raise ValueError("Aucune ligne article × site trouvée. L'export doit contenir les axes Département, Rayon, Famille, Article et Site nom long.")

    reste = 0
    if pos_total is not None:
        reste = int(sum(1 for v in tail.iloc[1:] if isinstance(v, str) and v.strip() and not v.startswith("Filtres")))
    dates = _footer_dates(tail if len(tail) else col0)
    problemes = []
    if dates:
        d0, d1 = dates
        nb = max((d1 - d0).days, 1)
        trouvee = True
    else:
        d0 = dt.date.today() - dt.timedelta(days=1)
        d1 = dt.date.today()
        nb, trouvee = 1, False
        problemes.append("Date de l'export introuvable dans les filtres : la date d'hier est utilisée.")
    if reste > 1:
        problemes.append("Des lignes subsistent sous la ligne Total : l'ancien export est peut-être mal effacé.")
    return Export(df, d0, d1, nb, trouvee, reste, float(df["ca"].sum()), problemes)


def load_exceptions(data: bytes, filename: str = "") -> dict:
    """Articles assumés : colonnes Article (code ou libellé), Motif, Jusqu'au (facultatif). Retourne {code: (motif, jusqu_au)}."""
    if filename.lower().endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(data), dtype=str)
    else:
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                df = pd.read_csv(io.BytesIO(data), sep=None, engine="python", encoding=enc, dtype=str)
                break
            except Exception:  # noqa: BLE001
                continue
        else:
            return {}
    df.columns = [str(c).strip().lower() for c in df.columns]
    c_art = next((c for c in df.columns if c.startswith("article")), df.columns[0])
    c_mot = next((c for c in df.columns if c.startswith("motif")), None)
    c_dat = next((c for c in df.columns if "jusqu" in c or "date" in c), None)
    out = {}
    for _, r in df.iterrows():
        code = code_art(r[c_art]) if isinstance(r[c_art], str) else ""
        if not code:
            continue
        jusqu = pd.to_datetime(r[c_dat], dayfirst=True, errors="coerce") if c_dat else pd.NaT
        out[code] = (str(r[c_mot]) if c_mot and isinstance(r[c_mot], str) else "", None if pd.isna(jusqu) else jusqu.date())
    return out


# ====================================================================== calcul
def cause_marge(mhp: float, mp: float) -> str:
    if mp < 0 and mhp >= 0:
        return "Promo à perte"
    if mhp < 0 and mp >= 0:
        return "Prix de vente < coût (hors promo)"
    if mhp < 0 and mp < 0:
        return "Promo + hors promo"
    return "Marge négative"


def action_marge(reseau: bool, cause: str) -> str:
    if reseau:
        return {"Promo à perte": "Vérifier prix promo vs coût net et participation fournisseur ; corriger ou arrêter",
                "Prix de vente < coût (hors promo)": "Contrôler prix de vente vs prix d'achat ; corriger le tarif"}.get(
            cause, "Revoir promo et prix de vente sur coût net")
    return ("Appeler le magasin : vérifier étiquette promo et prix en caisse" if cause == "Promo à perte"
            else "Appeler le magasin : vérifier prix en rayon et saisie")


def _reseau(n_mag: int, n_neg: int) -> bool:
    return n_neg >= SEUIL_RESEAU or (n_neg >= 2 and n_mag >= 2 and n_neg / n_mag >= 0.5)


@dataclass
class Resultat:
    export: Export
    actions: pd.DataFrame           # toutes les lignes d'alerte (Réseau, Magasin, Surveillance)
    nb_jours: int
    seuil_impact: float
    ca: float
    marge: float
    casse: float
    perte: float
    par_dep: pd.DataFrame
    casse_sites: pd.DataFrame       # site : casse, CA, % ; et part cumulée
    casse_sr: pd.DataFrame          # site × rayon : casse, CA, %
    alertes_casse: int
    exceptions_n: int = 0
    statuts: dict = field(default_factory=dict)

    @property
    def a_traiter(self) -> pd.DataFrame:
        a = self.actions
        return a[a["a_traiter"]].sort_values("impact")


def compute(ex: Export, seuil_marge=SEUIL_MARGE, seuil_casse=SEUIL_CASSE, seuil_impact=SEUIL_IMPACT, exceptions: dict | None = None) -> Resultat:
    df = ex.lignes.copy()
    nbj = ex.nb_jours
    sImp = seuil_impact * nbj
    df["code"] = df["art"].map(code_art)
    df["site_c"] = df["site"].map(nom_court)
    key = ["dep", "ray", "art"]

    # --- marge : lignes de ventes avec CA, marge négative / faible
    v = df[df["ca"] != 0].copy()
    nb_mag = v.groupby(key)["site"].nunique().rename("n_mag")
    neg = v[v["marge"] < 0]
    g = neg.groupby(key).agg(n_neg=("site", "nunique"), somme=("marge", "sum"), mhp=("mhp", "sum"), mp=("mp", "sum"),
                             sites=("site_c", lambda s: ", ".join(s)), fam=("fam", "first")).join(nb_mag)
    g["reseau"] = [_reseau(int(a), int(b)) for a, b in zip(g["n_mag"], g["n_neg"])]
    out = []
    for (d, r, a), x in g[g["reseau"]].iterrows():
        c = cause_marge(x.mhp, x.mp)
        out.append(("Réseau", "Marge", d, r, x.fam, a, x.sites, int(x.n_neg), float(x.somme), c, action_marge(True, c), float(x.mp), float(x.mhp)))
    gm = g[~g["reseau"]].index
    nm = neg.set_index(key).loc[gm].reset_index() if len(gm) else neg.iloc[0:0]
    for x in nm.itertuples():
        c = cause_marge(x.mhp, x.mp)
        out.append(("Magasin", "Marge", x.dep, x.ray, x.fam, x.art, x.site_c, 1, float(x.marge), c, action_marge(False, c), float(x.mp), float(x.mhp)))

    # --- casse : par article (>= 3 magasins = Réseau)
    cs = df[df["cas"] != 0]
    gc = cs.groupby(key).agg(n=("site", "nunique"), somme=("cas", "sum"), sites=("site_c", lambda s: ", ".join(s)), fam=("fam", "first"))
    for (d, r, a), x in gc[gc["n"] >= SEUIL_RESEAU].iterrows():
        out.append(("Réseau", "Casse", d, r, x.fam, a, x.sites, int(x.n), float(x.somme), "Casse récurrente sur plusieurs magasins",
                    "Revoir calibrage de commande et fréquence d'approvisionnement", np.nan, np.nan))
    small = gc[gc["n"] < SEUIL_RESEAU].index
    for x in (cs.set_index(key).loc[small].reset_index() if len(small) else cs.iloc[0:0]).itertuples():
        out.append(("Magasin", "Casse", x.dep, x.ray, x.fam, x.art, x.site_c, 1, float(x.cas), "Casse concentrée sur un magasin",
                    "Contrôler DLC, baisses de prix et process casse avec le chef de rayon", np.nan, np.nan))

    # --- surveillance : marge 0 à seuil
    low = v[(v["marge"] >= 0) & (v["pm"] < seuil_marge)]
    for x in low.itertuples():
        out.append(("Surveillance", "Marge 0-3 %" if seuil_marge == 0.03 else f"Marge 0-{seuil_marge * 100:.0f} %", x.dep, x.ray, x.fam, x.art, x.site_c, 1,
                    float(x.marge), f"Marge très faible ({x.pm * 100:.1f} %)".replace(".", ","), "Surveiller ; vérifier prix de vente et coût", np.nan, np.nan))

    a = pd.DataFrame(out, columns=["type", "nature", "dep", "ray", "fam", "art", "magasins", "n_mag", "impact", "cause", "action", "mp", "mhp"])
    a["code"] = a["art"].map(code_art)
    a["qui"] = np.where(a["type"] == "Réseau", "Acheteur", np.where(a["type"] == "Magasin", "Magasin", ""))
    exc = exceptions or {}
    def _exc(code):
        if code in exc:
            motif, jusqu = exc[code]
            if jusqu is None or jusqu >= ex.date:
                return ("Assumé jusqu'au " + jusqu.strftime("%d/%m/%Y") + " : " if jusqu else "Assumé : ") + motif
        return ""
    a["exception"] = a["code"].map(_exc)
    a["a_traiter"] = (a["type"] != "Surveillance") & (a["impact"] <= -sImp) & (a["exception"] == "")
    a = a.sort_values("impact").reset_index(drop=True)
    a["cle"] = np.where(a["type"] == "Réseau", a["type"] + "|" + a["nature"] + "|" + a["code"],
                        a["type"] + "|" + a["nature"] + "|" + a["code"] + "|" + a["magasins"])
    # (une alerte Magasin est par article × magasin ; un Réseau par article)

    # --- agrégats
    ca, mg, cas = float(df["ca"].sum()), float(df["marge"].sum()), float(df["cas"].sum())
    perte = float(a.loc[(a["nature"] == "Marge") & (a["type"] != "Surveillance"), "impact"].sum())
    pd_ = df.groupby("dep").agg(ca=("ca", "sum"), marge=("marge", "sum"), casse=("cas", "sum"))
    at = a[a["a_traiter"]]
    pd_["perte_traiter"] = at[at["nature"] == "Marge"].groupby("dep")["impact"].sum()
    pd_["n_traiter"] = at.groupby("dep").size()
    pd_ = pd_.fillna(0).reset_index()
    pd_["pm"] = np.where(pd_["ca"] != 0, pd_["marge"] / pd_["ca"], 0.0)
    pd_["pcasse"] = np.where(pd_["ca"] != 0, pd_["casse"] / pd_["ca"], 0.0)
    cs_ = df.groupby("site_c").agg(ca=("ca", "sum"), casse=("cas", "sum")).reset_index()
    cs_["pcasse"] = np.where(cs_["ca"] != 0, cs_["casse"] / cs_["ca"], 0.0)
    cs_ = cs_.sort_values("casse")
    tot = cs_["casse"].sum()
    cs_["part"] = np.where(tot != 0, cs_["casse"] / tot, 0.0)
    sr = df.groupby(["ray", "site_c"]).agg(ca=("ca", "sum"), casse=("cas", "sum")).reset_index()
    sr["pcasse"] = np.where(sr["ca"] != 0, sr["casse"] / sr["ca"], 0.0)
    nal = int(((sr["ca"] != 0) & (sr["casse"] / sr["ca"].replace(0, np.nan) <= -seuil_casse)).sum())
    return Resultat(ex, a, nbj, sImp, ca, mg, cas, perte, pd_, cs_, sr, nal,
                    exceptions_n=int(((a["type"] != "Surveillance") & (a["impact"] <= -sImp) & (a["exception"] != "")).sum()))


# ====================================================================== historique
def hist_rows(res: Resultat) -> pd.DataFrame:
    """Lignes à stocker pour le jour : toutes les alertes hors surveillance (le seuil est appliqué à la lecture)."""
    a = res.actions[res.actions["type"] != "Surveillance"]
    return pd.DataFrame({
        "date": res.export.date.isoformat(), "cle": a["cle"], "type": a["type"], "nature": a["nature"], "code": a["code"],
        "article": a["art"].map(nom_court), "site": np.where(a["type"] == "Magasin", a["magasins"], ""), "rayon": a["ray"],
        "impact_jour": a["impact"] / res.nb_jours,
    }, columns=HIST_COLS).reset_index(drop=True)


def read_history(data: bytes) -> pd.DataFrame:
    h = pd.read_csv(io.BytesIO(data), sep=";", dtype={"code": str}, encoding="utf-8-sig")
    miss = [c for c in HIST_COLS if c not in h.columns]
    if miss:
        raise ValueError("Fichier d'historique invalide (colonnes manquantes : " + ", ".join(miss) + ").")
    return h[HIST_COLS]


def merge_history(hist: pd.DataFrame | None, rows: pd.DataFrame) -> pd.DataFrame:
    """Ajoute les lignes du jour ; un jour déjà présent est remplacé ; 60 derniers jours d'export."""
    h = rows if hist is None or hist.empty else pd.concat([hist[~hist["date"].isin(rows["date"].unique())], rows], ignore_index=True)
    dates = sorted(h["date"].unique())[-HIST_JOURS:]
    return h[h["date"].isin(dates)].sort_values(["date", "impact_jour"]).reset_index(drop=True)


def history_csv(h: pd.DataFrame) -> bytes:
    return h.to_csv(sep=";", index=False, encoding="utf-8-sig").encode("utf-8-sig")


def apply_history(res: Resultat, hist: pd.DataFrame | None, seuil_impact=SEUIL_IMPACT) -> Resultat:
    """Ajoute à res.actions : statut (Nouveau / Persiste / Chronique), jours consécutifs, évolution ; et res.statuts (compteurs, résolues)."""
    a = res.actions
    a["statut"] = ""
    a["jours"] = 0
    a["evol"] = ""
    res.statuts = {}
    if hist is None or hist.empty:
        return res
    today = res.export.date.isoformat()
    h = hist[hist["date"] < today]
    if h.empty:
        return res
    h = h[h["impact_jour"] <= -seuil_impact]            # alertes « à traiter » de chaque jour
    dates = sorted(hist[hist["date"] < today]["date"].unique())
    par_jour = {d: h[h["date"] == d].set_index("cle")["impact_jour"] for d in dates}
    veille = dates[-1]
    at = a["a_traiter"]
    stat, jours, evol = [], [], []
    for cle, imp, ok in zip(a["cle"], a["impact"] / res.nb_jours, at):
        if not ok:
            stat.append(""); jours.append(0); evol.append(""); continue
        n = 0
        for d in reversed(dates):
            if cle in par_jour[d].index:
                n += 1
            else:
                break
        jours.append(n + 1)
        if n == 0:
            stat.append("Nouveau"); evol.append("")
        else:
            stat.append("Chronique" if n + 1 >= CHRONIQUE else "Persiste")
            prev = par_jour[veille].get(cle, np.nan)
            if prev == prev and prev != 0:
                v = imp / prev - 1
                evol.append("Aggravé" if v > VAR_SIGNIFICATIVE else ("Amélioré" if v < -VAR_SIGNIFICATIVE else ""))
            else:
                evol.append("")
    a["statut"], a["jours"], a["evol"] = stat, jours, evol
    cles_auj = set(a.loc[at, "cle"])
    resolues = par_jour[veille][~par_jour[veille].index.isin(cles_auj)]
    rv = hist[(hist["date"] == veille) & (hist["cle"].isin(resolues.index))]
    res.statuts = dict(veille=veille, nouveaux=int((a["statut"] == "Nouveau").sum()), chroniques=int((a["statut"] == "Chronique").sum()),
                       persistent=int((a["statut"] == "Persiste").sum()), resolues=int(len(rv)), resolues_df=rv,
                       delta_perte=None, delta_casse=None)
    return res


def day_totals(hist: pd.DataFrame, date: str):
    """Perte de marge et casse (par jour) d'un jour de l'historique, pour comparer aux totaux du jour."""
    d = hist[hist["date"] == date]
    return (float(d.loc[d["nature"] == "Marge", "impact_jour"].sum()), float(d.loc[d["nature"] == "Casse", "impact_jour"].sum()))


# ====================================================================== message unique
def part_promo(res: Resultat) -> float:
    m = res.actions[(res.actions["nature"] == "Marge") & (res.actions["type"] != "Surveillance")]
    tot = m["impact"].sum()
    return float(m.loc[m["cause"] == "Promo à perte", "impact"].sum() / tot) if tot else 0.0


def top_famille_perte(res: Resultat):
    m = res.actions[(res.actions["nature"] == "Marge") & (res.actions["type"] != "Surveillance")]
    if m.empty or m["impact"].sum() == 0:
        return None
    g = m.groupby("fam")["impact"].sum().sort_values()
    return nom_court(g.index[0]), float(g.iloc[0] / m["impact"].sum())


def top_dep_casse(res: Resultat):
    d = res.par_dep.sort_values("casse")
    tot = d["casse"].sum()
    return (nom_court(d.iloc[0]["dep"]), float(d.iloc[0]["casse"] / tot)) if tot else None


def default_decisions(res: Resultat) -> list[str]:
    out = []
    t = res.a_traiter
    rm = t[(t["type"] == "Réseau") & (t["nature"] == "Marge")]
    if len(rm):
        out.append(f"Décider du maintien ou de l'arrêt des promos à perte sur les {min(len(rm), 10)} articles Réseau les plus coûteux.")
    s = res.casse_sites.head(4)
    if len(s) and s["part"].sum() > 0:
        out.append("Organiser un point exploitation avec les sites en tête de casse : " + ", ".join(s["site_c"]) + ".")
    return out


def _acc(mot: str, n: int) -> str:
    return mot + ("s" if n > 1 else "")


def build_message(res: Resultat, decisions: list[str] | None = None, auteur: str = "") -> tuple[str, str]:
    """(objet, corps) du message unique pour CEO, CFO, COO et directeur."""
    ex = res.export
    j = ex.date.strftime("%d/%m")
    ca = res.ca or 1
    t = res.a_traiter
    n_res, n_mag = int((t["type"] == "Réseau").sum()), int((t["type"] == "Magasin").sum())
    obj = f"Marges et casse du {j} : points d'attention"
    per = "" if res.nb_jours == 1 else f" (période de {res.nb_jours} jours)"
    L = ["Bonjour,", "", "L'essentiel" + per]
    L.append(f"• Marge : {fmt_m(res.perte)} FCFA perdus sur des articles vendus à perte ({pct(abs(res.perte) / ca)} du CA). "
             f"{abs(part_promo(res)) * 100:.0f} % viennent de promotions" + (
                 f", dont {top_famille_perte(res)[1] * 100:.0f} % sur la famille {top_famille_perte(res)[0].lower()}." if top_famille_perte(res) else "."))
    top = top_dep_casse(res)
    s4 = res.casse_sites.head(4)
    L.append(f"• Casse : {fmt_m(res.casse)} FCFA ({pct(abs(res.casse) / ca, 2)} du CA)"
             + (f", {top[1] * 100:.0f} % en {top[0].lower()}" if top else "")
             + (f". Les 4 premiers sites concentrent {s4['part'].sum() * 100:.0f} % du total ({', '.join(s4['site_c'])})." if len(s4) else "."))
    st_ = res.statuts
    if st_:
        L.append(f"• Évolution vs {dt.date.fromisoformat(st_['veille']).strftime('%d/%m')} : {st_['nouveaux']} {_acc('nouvelle', st_['nouveaux'])} alerte{'s' if st_['nouveaux'] > 1 else ''}, "
                 f"{st_['resolues']} {_acc('résolue', st_['resolues'])}, {st_['chroniques']} {_acc('chronique', st_['chroniques'])}.")
    L += ["", "Qui agit", f"• Réseau ({n_res} actions) : les acheteurs revoient prix promo et commandes.",
          f"• Magasin ({n_mag} actions) : chaque magasin reçoit sa liste à vérifier."]
    dec = default_decisions(res) if decisions is None else [d for d in decisions if d.strip()]
    if dec:
        L += ["", "Décisions attendues"] + [f"• {d}" for d in dec]
    L += ["", "À noter : chiffres " + ("d'une journée" if res.nb_jours == 1 else f"de {res.nb_jours} jours") + ", avant financement fournisseur."]
    L += ["", "Cordialement" + (f"\n{auteur}" if auteur else "")]
    return obj, "\n".join(L)


def consigne_magasin(res: Resultat, site: str) -> str:
    """Consigne à copier pour un magasin : ses alertes à traiter (tutoiement)."""
    t = res.a_traiter
    s = t[(t["type"] == "Magasin") & (t["magasins"] == site)]
    if s.empty:
        return f"Rien à vérifier pour {site} aujourd'hui."
    L = [f"Bonjour {site}, voici ce que tu dois vérifier ({res.export.date.strftime('%d/%m')}) :", ""]
    m = s[s["nature"] == "Marge"].head(10)
    c = s[s["nature"] == "Casse"].head(10)
    if len(m):
        L.append("Marge négative : contrôle l'étiquette et le prix en caisse")
        L += [f"• {nom_court(r.art)} ({fmt_k(r.impact)})" for r in m.itertuples()]
        L.append("")
    if len(c):
        L.append("Casse : contrôle DLC, baisses de prix et process casse avec le chef de rayon")
        L += [f"• {nom_court(r.art)} ({fmt_k(r.impact)})" for r in c.itertuples()]
    return "\n".join(L).rstrip()


# ====================================================================== exports Excel (valeurs uniquement, aucune formule)
NAVY, ORANGE, TEAL, RED, GRIS = "#24235C", "#F09F39", "#08868D", "#E62244", "#F3F4F8"
_NUM = '#,##0;[Red]-#,##0'


def _fmts(wb):
    f = lambda **k: wb.add_format({"font_name": "Calibri", "font_size": 10, "valign": "vcenter", **k})  # noqa: E731
    return dict(
        titre=f(bold=True, font_size=16, font_color="#FFFFFF", bg_color=NAVY), sous=f(font_color="#6B7090", italic=True),
        head=f(bold=True, font_color="#FFFFFF", bg_color=NAVY, text_wrap=True, border=1, border_color="#E3E5EE"),
        txt=f(border=1, border_color="#E3E5EE"), wrap=f(border=1, border_color="#E3E5EE", text_wrap=True),
        num=f(num_format=_NUM, border=1, border_color="#E3E5EE"), pct=f(num_format="0.0%", border=1, border_color="#E3E5EE"),
        res=f(bold=True, font_color=NAVY, bg_color="#E4E4F2", border=1, border_color="#E3E5EE"),
        sect=f(bold=True, font_size=12, font_color=NAVY), gris=f(font_color="#9A9DB5", border=1, border_color="#E3E5EE"),
        kl=f(font_color="#6B7090", bg_color=GRIS, border=1, border_color="#E3E5EE"), kv=f(bold=True, font_size=14, font_color=NAVY, bg_color=GRIS, border=1, border_color="#E3E5EE"),
        msg=f(text_wrap=True, valign="top", font_size=11), crit=f(bold=True, font_color="#C81E3C", border=1, border_color="#E3E5EE"),
    )


COLS_ACT = [("type", "Type", 11), ("nature", "Nature", 12), ("ray", "Rayon", 24), ("art", "Article", 40), ("magasins", "Magasins concernés", 34),
            ("impact", "Impact (FCFA)", 13), ("action", "Action suggérée", 56), ("cause", "Cause probable (hypothèse)", 30), ("n_mag", "Nb magasins", 9),
            ("fam", "Famille", 24), ("qui", "Qui agit", 11), ("statut", "Statut", 11), ("jours", "Jours", 7), ("exception", "Exception", 30),
            ("dep", "Département", 16), ("mp", "Marge promo (FCFA)", 14), ("mhp", "Marge hors promo (FCFA)", 14)]


def _feuille_actions(wb, F, titre, sous, df, a_traiter_only):
    ws = wb.add_worksheet(titre.split(" :")[0])
    ws.hide_gridlines(2)
    ws.set_row(0, 28)
    ws.merge_range(0, 0, 0, len(COLS_ACT) - 1, titre, F["titre"])
    ws.write(1, 0, sous, F["sous"])
    cols = [c for c in COLS_ACT if c[0] in df.columns]
    for j, (k, lab, w) in enumerate(cols):
        ws.write(3, j, lab, F["head"])
        ws.set_column(j, j, w)
    ws.set_row(3, 30)
    for i, r in enumerate(df.itertuples(index=False), 4):
        d = r._asdict()
        for j, (k, lab, w) in enumerate(cols):
            v = d[k]
            if isinstance(v, float) and np.isnan(v):
                ws.write_blank(i, j, None, F["txt"])
            elif k in ("impact", "mp", "mhp"):
                ws.write_number(i, j, round(float(v)), F["num"])
            elif k in ("n_mag", "jours"):
                ws.write_number(i, j, int(v), F["txt"])
            elif k == "type" and v == "Réseau":
                ws.write(i, j, v, F["res"])
            elif d["type"] == "Surveillance":
                ws.write(i, j, v, F["gris"])
            elif k == "statut" and v == "Chronique":
                ws.write(i, j, v, F["crit"])
            else:
                ws.write(i, j, "" if v is None else v, F["wrap"] if k in ("action", "magasins") else F["txt"])
    ws.autofilter(3, 0, 3 + max(len(df), 1), len(cols) - 1)
    ws.freeze_panes(4, 0)
    return ws


def build_excel_acheteurs(res: Resultat) -> bytes:
    """Classeur à envoyer aux acheteurs et aux magasins : Synthèse, À traiter, Détail."""
    buf = io.BytesIO()
    import xlsxwriter
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    F = _fmts(wb)
    ex = res.export
    per = ex.date.strftime("%d/%m/%Y") + ("" if res.nb_jours == 1 else f" au {(ex.fin - dt.timedelta(days=1)).strftime('%d/%m/%Y')}")
    a = res.actions.copy()
    for c in ("statut", "jours"):
        if c not in a.columns:
            a[c] = "" if c == "statut" else 0
    # Synthèse
    ws = wb.add_worksheet("Synthèse")
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 34); ws.set_column(1, 6, 18)
    ws.set_row(0, 28)
    ws.merge_range(0, 0, 0, 6, "Synthèse : marges et casse, Réseau ou Magasin", F["titre"])
    ws.write(1, 0, f"Export du {per}  |  À traiter = impact >= {fmt(res.seuil_impact)} FCFA, hors articles assumés", F["sous"])
    kp = [("CA", fmt_m(res.ca)), ("Perte de marge", fmt_k(res.perte)), ("Casse", fmt_k(res.casse)),
          ("Actions à traiter", str(len(res.a_traiter))), ("dont Réseau", str(int((res.a_traiter["type"] == "Réseau").sum())))]
    for j, (l, v) in enumerate(kp):
        ws.write(3, j, l, F["kl"]); ws.write(4, j, v, F["kv"])
    ws.set_row(4, 24)
    r0 = 7
    ws.write(r0 - 1, 0, "Où agir", F["sect"])
    for j, h in enumerate(["Type", "Marge : lignes", "Perte de marge (FCFA)", "Casse : lignes", "Casse (FCFA)"]):
        ws.write(r0, j, h, F["head"])
    for i, t in enumerate(["Réseau", "Magasin"], r0 + 1):
        m = a[(a["type"] == t) & (a["nature"] == "Marge")]
        c = a[(a["type"] == t) & (a["nature"] == "Casse")]
        ws.write(i, 0, t, F["txt"]); ws.write_number(i, 1, len(m), F["txt"]); ws.write_number(i, 2, round(m["impact"].sum()), F["num"])
        ws.write_number(i, 3, len(c), F["txt"]); ws.write_number(i, 4, round(c["impact"].sum()), F["num"])
    r1 = r0 + 5
    ws.write(r1 - 1, 0, "Par département", F["sect"])
    for j, h in enumerate(["Département", "CA", "% marge", "Perte de marge (à traiter)", "Casse", "% casse / CA", "Actions à traiter"]):
        ws.write(r1, j, h, F["head"])
    for i, r in enumerate(res.par_dep.itertuples(), r1 + 1):
        ws.write(i, 0, r.dep, F["txt"]); ws.write_number(i, 1, round(r.ca), F["num"]); ws.write_number(i, 2, r.pm, F["pct"])
        ws.write_number(i, 3, round(r.perte_traiter), F["num"]); ws.write_number(i, 4, round(r.casse), F["num"])
        ws.write_number(i, 5, r.pcasse, F["pct"]); ws.write_number(i, 6, int(r.n_traiter), F["txt"])
    r2 = r1 + len(res.par_dep) + 3
    ws.write(r2 - 1, 0, "Top 10 des actions à traiter", F["sect"])
    for j, h in enumerate(["Article", "Type · Nature", "Rayon", "Magasins concernés", "Impact (FCFA)", "Cause probable"]):
        ws.write(r2, j, h, F["head"])
    for i, r in enumerate(res.a_traiter.head(10).itertuples(), r2 + 1):
        ws.write(i, 0, nom_court(r.art), F["txt"]); ws.write(i, 1, f"{r.type} · {r.nature}", F["txt"]); ws.write(i, 2, nom_court(r.ray), F["txt"])
        ws.write(i, 3, r.magasins, F["wrap"]); ws.write_number(i, 4, round(r.impact), F["num"]); ws.write(i, 5, r.cause, F["txt"])
    # À traiter, Détail
    t = res.a_traiter
    _feuille_actions(wb, F, "À traiter : actions prioritaires", f"Export du {per}  |  Filtrez sur votre rayon ou votre famille", t, True)
    _feuille_actions(wb, F, "Détail : toutes les lignes", f"Export du {per}  |  Toutes les alertes, y compris sous le seuil et la surveillance", a, False)
    wb.close()
    return buf.getvalue()


def build_note_direction(res: Resultat, objet: str, corps: str) -> bytes:
    """Note direction d'une page : message, chiffres clés, top 10 et casse par site."""
    import xlsxwriter
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    F = _fmts(wb)
    ws = wb.add_worksheet("Note direction")
    ws.hide_gridlines(2)
    ws.set_landscape(); ws.fit_to_pages(1, 1); ws.set_paper(9)
    ws.set_column(0, 0, 3); ws.set_column(1, 4, 20); ws.set_column(5, 5, 3); ws.set_column(6, 8, 24)
    ws.set_row(0, 30)
    ws.merge_range(0, 0, 0, 8, objet, F["titre"])
    kp = [("CA", fmt_m(res.ca)), ("Perte de marge", fmt_k(res.perte)), ("Casse", fmt_k(res.casse)), ("Actions à traiter", str(len(res.a_traiter)))]
    for j, (l, v) in enumerate(kp, 1):
        ws.write(2, j, l, F["kl"]); ws.write(3, j, v, F["kv"])
    ws.set_row(3, 26)
    ws.merge_range(5, 1, 20, 4, corps, F["msg"])
    ws.write(5, 6, "Top 5 des actions", F["sect"])
    for j, h in enumerate(["Article", "Type", "Impact (FCFA)"]):
        ws.write(6, 6 + j, h, F["head"])
    for i, r in enumerate(res.a_traiter.head(5).itertuples(), 7):
        ws.write(i, 6, nom_court(r.art), F["txt"]); ws.write(i, 7, f"{r.type} · {r.nature}", F["txt"]); ws.write_number(i, 8, round(r.impact), F["num"])
    ws.write(13, 6, "Casse par site", F["sect"])
    for j, h in enumerate(["Site", "Casse (FCFA)", "% du CA"]):
        ws.write(14, 6 + j, h, F["head"])
    for i, r in enumerate(res.casse_sites.head(5).itertuples(), 15):
        ws.write(i, 6, r.site_c, F["txt"]); ws.write_number(i, 7, round(r.casse), F["num"]); ws.write_number(i, 8, r.pcasse, F["pct"])
    wb.close()
    return buf.getvalue()
