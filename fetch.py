"""製薬工場の査察記録：FDAが公表する年度別の「査察での指摘事項（Form 483）」の条項別件数（医薬品）と、
openFDAの医薬品回収（会社・国・理由）から、無菌製造に関する指摘・回収の傾向と、回収の多い会社をまとめる。"""
import io
import json
import re
import unicodedata
from collections import defaultdict

import pandas as pd

from lib import oc

OBS_PAGE = "https://www.fda.gov/inspections-compliance-enforcement-and-criminal-investigations/inspection-references/inspection-observations"
RECALL = "https://download.open.fda.gov/drug/enforcement/drug-enforcement-0001-of-0001.json.zip"
STERILE = re.compile(r"211\.113\s*\(b\)|211\.42\s*\(c\)\s*\(10\)|211\.46\s*\(b\)|211\.167\s*\(a\)|211\.94\s*\(c\)|211\.28\s*\(a\)")
STERILE_RECALL = re.compile(r"steril|aseptic|microb|endotoxin|pyrogen|bacteri|fung|mold|yeast|contaminat|particulate", re.I)
COUNTRY_JA = {"United States": "米国", "India": "インド", "China": "中国", "Japan": "日本", "Germany": "ドイツ", "Italy": "イタリア",
              "France": "フランス", "Korea (the Republic of)": "韓国", "South Korea": "韓国", "Korea, Republic of": "韓国", "Canada": "カナダ",
              "United Kingdom": "英国", "Switzerland": "スイス", "Ireland": "アイルランド", "Spain": "スペイン", "Mexico": "メキシコ",
              "Taiwan": "台湾", "Israel": "イスラエル", "Netherlands": "オランダ", "Belgium": "ベルギー", "Denmark": "デンマーク",
              "Sweden": "スウェーデン", "Austria": "オーストリア", "Brazil": "ブラジル", "Singapore": "シンガポール", "Puerto Rico": "プエルトリコ"}


def ja(c):
    c = str(c).strip()
    return COUNTRY_JA.get(c, c)


def norm(s):
    s = unicodedata.normalize("NFKC", str(s)).upper()
    s = re.sub(r"\b(INC|LLC|LTD|LIMITED|CO|CORP|CORPORATION|COMPANY|GMBH|AG|SA|SPA|PVT|PRIVATE|KK|PLC|BV|NV|AB|AS|USA|US)\b\.?", " ", s)
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def observations():
    """年度別Excelの医薬品シートから、条項ごとの件数を読む。"""
    out = {}
    for u, t, b in oc.anchors(OBS_PAGE, r"/media/\d+/download"):
        m = re.search(r"FY\s*(\d{4})", t + " " + b[-30:])
        if not m:
            continue
        fy = int(m.group(1))
        try:
            sheets = pd.read_excel(io.BytesIO(oc.get(u, cache="obs_%d.xlsx" % fy)), sheet_name=None, header=None, dtype=str)
        except Exception as e:  # noqa
            oc.log("skip", fy, e)
            continue
        name = next((k for k in sheets if re.search(r"drug", k, re.I) and not re.search(r"vet|animal", k, re.I)), None)
        if not name:
            continue
        df = sheets[name].fillna("")
        h = next((i for i in range(15) if df.iloc[i].astype(str).str.contains("Short Description", case=False).any()), None)
        if h is None:
            continue
        df.columns = [str(c).strip() for c in df.iloc[h]]
        df = df.iloc[h + 1:]
        c_ref = oc.col(df, "Reference", required=False) or df.columns[0]
        c_short, c_freq = oc.col(df, "Short Description"), oc.col(df, "Frequency")
        rows = {}
        for _, r in df.iterrows():
            ref = re.sub(r"\s+", " ", str(r[c_ref])).strip()
            n = oc.num(r[c_freq])
            if ref and n:
                rows[ref] = (int(n), str(r[c_short]).strip()[:140])
        if rows:
            out[fy] = rows
        oc.log("FY", fy, len(rows))
    oc.check(len(out) >= 5, "年度別の指摘事項が少なすぎます(%d年度)" % len(out))
    return out


def run():
    obs = observations()
    years = sorted(obs)
    tot = defaultdict(int)
    desc = {}
    for fy in years:
        for ref, (n, d) in obs[fy].items():
            tot[ref] += n
            desc.setdefault(ref, d)
    top = [{"cfr": k, "desc": desc[k], "n": v, "last": obs[years[-1]].get(k, (0, ""))[0], "sterile": "無菌" if STERILE.search(k) else ""}
           for k, v in sorted(tot.items(), key=lambda x: -x[1])[:300]]
    st_rows = [r for r in top if r["sterile"]]
    yr = []
    for fy in years:
        all_n = sum(n for n, _ in obs[fy].values())
        st_n = sum(n for k, (n, _) in obs[fy].items() if STERILE.search(k))
        yr.append({"fy": "%d年度" % fy, "share": st_n / all_n if all_n else None, "sterile": st_n, "all": all_n})
    rec = json.loads(next(iter(oc.unzip(oc.get(RECALL, cache="drug_enforcement.zip")).values())))["results"]
    oc.check(len(rec) > 5000, "回収の記録が少なすぎます")
    R_ = defaultdict(lambda: {"firm": "", "country": "", "n": 0, "sterile": 0, "c1": 0, "last": "", "reason": ""})
    byc = defaultdict(lambda: {"n": 0, "sterile": 0, "c1": 0})
    for r in rec:
        k = (norm(r.get("recalling_firm", "")), r.get("country", ""))
        x = R_[k]
        x["firm"], x["country"] = r.get("recalling_firm", ""), r.get("country", "")
        x["n"] += 1
        s = bool(STERILE_RECALL.search(r.get("reason_for_recall", "")))
        x["sterile"] += s
        x["c1"] += r.get("classification") == "Class I"
        if r.get("recall_initiation_date", "") > x["last"]:
            x["last"] = r.get("recall_initiation_date", "")
            if s:
                x["reason"] = r.get("reason_for_recall", "")[:120]
        c = byc[ja(r.get("country", ""))]
        c["n"] += 1; c["sterile"] += s; c["c1"] += r.get("classification") == "Class I"
    for x in R_.values():
        x["country_ja"] = ja(x["country"])
        d = x["last"]
        x["last"] = "%s-%s-%s" % (d[:4], d[4:6], d[6:8]) if len(d) == 8 else d
    recs = sorted([x for x in R_.values() if x["sterile"] > 0], key=lambda x: (-x["sterile"], -x["c1"]))
    jp = sorted([x for x in R_.values() if x["country"] == "Japan"], key=lambda x: (-x["n"], x["firm"]))
    countries = sorted([{"country": k, "rate": v["sterile"] / v["n"], "sterile": v["sterile"], "n": v["n"], "c1": v["c1"]} for k, v in byc.items() if v["n"] >= 20],
                       key=lambda x: -x["sterile"])
    rcols = [{"key": "firm", "label": "回収した会社", "label_en": "Firm"}, {"key": "country_ja", "label": "国", "label_en": "Country"},
             {"key": "sterile", "label": "無菌・汚染関連の回収", "label_en": "Sterility recalls", "type": "num", "bar": True},
             {"key": "c1", "label": "最も重いクラスI", "label_en": "Class I", "type": "num"}, {"key": "n", "label": "回収の総数", "label_en": "All recalls", "type": "num"},
             {"key": "last", "label": "最新の回収", "label_en": "Latest"}, {"key": "reason", "label": "最新の無菌関連の理由（英語）", "label_en": "Latest reason"}]
    meth = ("FDAが年度ごとに公表する査察での指摘事項（Form 483、電子ツールで作成されたもの）の医薬品の条項別件数と、openFDAの医薬品回収（米国で流通した医薬品）を使いました。"
            "無菌関連の条項は 21 CFR 211.113(b)、211.42(c)(10)、211.46(b)、211.167(a)、211.94(c)、211.28(a)。"
            "無菌・汚染関連の回収は、回収理由に無菌性・微生物・エンドトキシン・異物などの語が含まれるもの。")
    meth_en = "FDA annual inspectional observations (drugs, by CFR cite) and openFDA drug recalls. Sterility cites: 211.113(b), 211.42(c)(10), 211.46(b), 211.167(a), 211.94(c), 211.28(a)."
    R = [{"id": "recall", "tab": "無菌の回収が多い会社", "tab_en": "Sterility recalls", "title": "無菌性・微生物汚染などを理由とする医薬品回収が多い会社（米国流通品）",
          "title_en": "Most recalls for sterility/contamination", "rows": recs, "columns": rcols, "method": meth, "method_en": meth_en,
          "share_label": "firm", "share_value": "sterile", "trend": oc.trend(recs, "country_ja", 50, "社", "社")},
         {"id": "country", "tab": "国別", "tab_en": "By country", "title": "製造国別 無菌・汚染関連の回収（米国流通品）", "title_en": "By country",
          "rows": countries, "method": meth, "method_en": meth_en, "share_label": "country", "share_value": "sterile",
          "columns": [{"key": "country", "label": "国", "label_en": "Country"}, {"key": "sterile", "label": "無菌・汚染関連の回収", "label_en": "Sterility recalls", "type": "num", "bar": True},
                      {"key": "rate", "label": "回収に占める割合", "label_en": "Share", "type": "num", "fmt": "pct"}, {"key": "c1", "label": "クラスI", "label_en": "Class I", "type": "num"},
                      {"key": "n", "label": "回収の総数", "label_en": "All", "type": "num"}]},
         {"id": "japan", "tab": "日本の会社", "tab_en": "Japan", "title": "日本の会社による米国での医薬品回収", "title_en": "Recalls by Japanese firms",
          "rows": jp or [{"firm": "（該当なし）"}], "columns": rcols, "method": meth, "method_en": meth_en, "share_label": "firm", "share_value": "n"},
         {"id": "cfr", "tab": "指摘の多い条項", "tab_en": "Top citations", "title": "FDAの査察でよく指摘される条項（医薬品、累計）", "title_en": "Most cited regulations (drugs)",
          "rows": top, "method": meth, "method_en": meth_en, "share_label": "cfr", "share_value": "n",
          "columns": [{"key": "cfr", "label": "条項", "label_en": "CFR"}, {"key": "desc", "label": "内容（英語）", "label_en": "Description"},
                      {"key": "n", "label": "指摘の回数（累計）", "label_en": "Citations", "type": "num", "bar": True},
                      {"key": "last", "label": "最新年度", "label_en": "Latest FY", "type": "num"}, {"key": "sterile", "label": "無菌関連", "label_en": "Sterility"}]},
         {"id": "sterile-year", "tab": "無菌の指摘の推移", "tab_en": "Sterility trend", "title": "年度別 医薬品の指摘に占める無菌関連の割合", "title_en": "Sterility share of drug citations by FY",
          "rows": yr, "method": meth, "method_en": meth_en, "share_label": "fy", "share_value": "share",
          "columns": [{"key": "fy", "label": "年度（米国）", "label_en": "FY"}, {"key": "share", "label": "無菌関連の割合", "label_en": "Share", "type": "num", "fmt": "pct", "bar": True},
                      {"key": "sterile", "label": "無菌関連の指摘", "label_en": "Sterility cites", "type": "num"}, {"key": "all", "label": "指摘の総数", "label_en": "All", "type": "num"}]}]
    meta = {"data_period": "%d〜%d年度（米国の会計年度）" % (years[0], years[-1]),
            "stats": [{"label": "無菌・汚染関連の医薬品回収", "label_en": "Sterility recalls", "value": sum(x["sterile"] for x in R_.values()), "unit": "件"},
                      {"label": "無菌関連の指摘（最新年度）", "label_en": "Sterility cites (latest FY)", "value": yr[-1]["sterile"], "unit": "件"},
                      {"label": "日本の会社の回収", "label_en": "Recalls by Japanese firms", "value": sum(x["n"] for x in jp), "unit": "件"}],
            "sources": [{"name": "Inspection Observations", "org": "U.S. FDA", "url": OBS_PAGE, "license": "パブリックドメイン（米国政府の著作物）"},
                        {"name": "openFDA Drug Enforcement", "org": "U.S. FDA", "url": "https://open.fda.gov/data/drugenforcement/", "license": "CC0"}]}
    search = [{"n": x["firm"], "s": x["country_ja"], "k": [["回収", "%d件" % x["n"]], ["無菌関連", "%d件" % x["sterile"]]]} for x in R_.values() if x["n"] >= 2]
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
