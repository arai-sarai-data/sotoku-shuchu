"""その減税、誰のもの？：財務省「租税特別措置の適用実態調査の結果に関する報告書」の
総括表（措置ごとの適用件数・適用総額）と、措置別の高額適用額（第一〜第十順位）から、上位10社への集中度を計算する。"""
import io
import re
import unicodedata
from collections import defaultdict

import pandas as pd

from lib import oc

INDEX = "https://www.mof.go.jp/tax_policy/reference/stm_report/"
RANKS = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]


def norm(s):
    s = unicodedata.normalize("NFKC", str(s))
    return re.sub(r"[\s　]|\(.*?\)|（.*?）|※.*$", "", s)


def years():
    out = []
    for u, text, before in oc.anchors(INDEX, r"stm_report/fy\d{4}/"):
        m = re.search(r"fy(\d{4})", u)
        out.append((int(m.group(1)), u))
    oc.check(out, "報告書の年度ページが見つかりません")
    return sorted(set(out), reverse=True)


def header_text(raw, c, rows=15):
    return "".join(norm(x) for x in raw.iloc[:rows, c].fillna("").astype(str))


def unit(raw):
    """シート上部の『単位：百万円』などから、円への倍率を返す。"""
    t = "".join(norm(x) for x in raw.iloc[:8].fillna("").astype(str).values.ravel())
    m = re.search(r"単位[:：]?(百万円|千円|億円|円)", t)
    return {"百万円": 1e6, "千円": 1e3, "億円": 1e8, "円": 1.0}[m.group(1)] if m else 1e6


def name_col(raw):
    """文字の多い列（措置名）を探す。"""
    best, n = None, 0
    for c in range(min(8, raw.shape[1])):
        k = raw.iloc[:, c].astype(str).map(lambda s: len(norm(s)) >= 6 and not re.fullmatch(r"[\d.,\-]+", norm(s))).sum()
        if k > n:
            best, n = c, k
    return best


def summary(b):
    """総括表：措置名 → (適用件数, 適用総額)。"""
    out = {}
    for sh, raw in pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, dtype=object).items():
        nc = name_col(raw)
        cc = next((c for c in range(raw.shape[1]) if "適用件数" in header_text(raw, c)), None)
        tc = next((c for c in range(raw.shape[1]) if "適用総額" in header_text(raw, c) or ("適用額" in header_text(raw, c) and "総" in header_text(raw, c))), None)
        if nc is None or cc is None or tc is None:
            continue
        cur, mul = "", unit(raw)
        for _, r in raw.iterrows():
            nm = norm(r.iloc[nc]) if pd.notna(r.iloc[nc]) else ""
            if nm and not re.fullmatch(r"[\d.,\-]+", nm):
                cur = nm
            n, t = oc.num(r.iloc[cc]), oc.num(r.iloc[tc])
            t = t * mul if t is not None else None
            if cur and n is not None and t is not None and n > 0 and t > 0 and "合計" not in cur:
                out.setdefault(cur, (n, t))
    return out


def top10(b):
    """高額適用額：措置名 → 上位の適用額のリスト（横に第一〜第十順位が並ぶ形と、縦に並ぶ形の両方に対応）。"""
    out = {}
    for sh, raw in pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, dtype=object).items():
        nc = name_col(raw)
        if nc is None:
            continue
        rank_cols = [c for c in range(raw.shape[1]) if re.search(r"第?(一|二|三|四|五|六|七|八|九|十|\d+)順?位", header_text(raw, c))]
        if len(rank_cols) >= 5:            # 横並び
            cur = ""
            for _, r in raw.iterrows():
                nm = norm(r.iloc[nc]) if pd.notna(r.iloc[nc]) else ""
                if nm and not re.fullmatch(r"[\d.,\-]+", nm):
                    cur = nm
                vals = [oc.num(r.iloc[c]) for c in rank_cols]
                vals = [v * unit(raw) for v in vals if v is not None and v > 0]
                if cur and len(vals) >= 1 and cur not in out:
                    out[cur] = vals[:10]
            continue
        rc = next((c for c in range(raw.shape[1]) if "順位" in header_text(raw, c)), None)
        ac = next((c for c in range(raw.shape[1]) if "適用額" in header_text(raw, c)), None)
        if rc is None or ac is None:
            continue
        cur, mul = "", unit(raw)
        for _, r in raw.iterrows():               # 縦並び
            nm = norm(r.iloc[nc]) if pd.notna(r.iloc[nc]) else ""
            if nm and not re.fullmatch(r"[\d.,\-]+", nm) and not re.search(r"順位", nm):
                cur = nm
            rk = norm(r.iloc[rc]) if pd.notna(r.iloc[rc]) else ""
            v = oc.num(r.iloc[ac])
            v = v * mul if v else v
            if cur and v and re.search(r"^(第?(一|二|三|四|五|六|七|八|九|十|\d{1,2})順?位?)$", rk):
                out.setdefault(cur, [])
                if len(out[cur]) < 10:
                    out[cur].append(v)
    return out


def match(name, pool):
    if name in pool:
        return name
    cands = [k for k in pool if k.startswith(name[:12]) or name.startswith(k[:12])]
    return cands[0] if len(cands) == 1 else None


def run():
    got = None
    for fy, page in years():
        an = oc.anchors(page, r"\.xlsx?$")
        s_url = next((u for u, t, b in an if re.search(r"houkoku0?1", u)), None)
        t_url = next((u for u, t, b in an if re.search(r"houkoku0?4(_a)?\.", u)), None)
        if not s_url or not t_url:
            oc.log("skip", fy, "ファイルなし")
            continue
        S = summary(oc.get(s_url, cache="mof_%d_01.xlsx" % fy))
        T = top10(oc.get(t_url, cache="mof_%d_04.xlsx" % fy))
        oc.log(fy, "総括表の措置", len(S), "高額適用額の措置", len(T))
        got = (fy, page, S, T)
        break
    oc.check(got, "報告書のExcelを読めませんでした")
    fy, page, S, T = got
    rows, bad = [], 0
    for nm, tops in T.items():
        k = match(nm, S)
        if not k:
            continue
        n, total = S[k]
        top = sum(tops)
        if top > total * 1.001 or total <= 0:          # 検算：上位10社の合計は総額を超えない
            bad += 1
            continue
        kind = "税額控除" if "控除" in k else ("特別償却" if "償却" in k else ("準備金" if "準備金" in k else ("所得の特別控除・損金算入" if re.search(r"損金|所得", k) else "その他")))
        rows.append({"measure": k, "kind": kind, "share": top / total, "top": top / 1e8, "total": total / 1e8, "n": int(n),
                     "per_top": top / len(tops) / 1e8, "per_all": total / n / 1e8 if n else None, "gap": (top / len(tops)) / (total / n) if n else None})
    oc.log("集計できた措置", len(rows), "検算が合わず除外", bad)
    oc.check(len(rows) >= 20, "集計できた措置が少なすぎます(%d)" % len(rows))
    big = sorted([r for r in rows if r["total"] >= 10], key=lambda r: -r["share"])
    amt = sorted(rows, key=lambda r: -r["top"])
    kinds = defaultdict(lambda: [0.0, 0.0, 0])
    for r in rows:
        a = kinds[r["kind"]]; a[0] += r["top"]; a[1] += r["total"]; a[2] += 1
    krows = sorted([{"kind": k, "share": v[0] / v[1], "top": v[0], "total": v[1], "n": v[2]} for k, v in kinds.items()], key=lambda r: -r["share"])
    per = "%d年度提出の報告書（%d年度分の申告）" % (fy, fy - 1)
    meth = ("財務省「租税特別措置の適用実態調査の結果に関する報告書」（%s）の総括表（措置ごとの適用件数・適用総額）と、"
            "措置別の高額適用額（第一〜第十順位、単体法人）から、上位10社の適用額の合計÷適用総額を計算しました。"
            "上位10社の合計が総額を超える行（表の読み違いの可能性）は除いています。適用額は、税額控除なら控除額、特別償却なら償却額など、"
            "措置の種類で意味が異なります。" % per)
    meth_en = "From MOF's report on special tax measures (%s): share of each measure's total benefit taken by the top 10 companies." % per
    src = [{"name": "租税特別措置の適用実態調査の結果に関する報告書", "org": "財務省", "url": page, "license": "政府標準利用規約（第2.0版）"}]
    cols = [{"key": "measure", "label": "租税特別措置", "label_en": "Measure"},
            {"key": "share", "label": "上位10社が占める割合", "label_en": "Top-10 share", "type": "num", "fmt": "pct", "bar": True},
            {"key": "top", "label": "上位10社の適用額（億円）", "label_en": "Top 10 (100M JPY)", "type": "num", "fmt": "1"},
            {"key": "total", "label": "適用総額（億円）", "label_en": "Total (100M JPY)", "type": "num", "fmt": "1"},
            {"key": "n", "label": "適用件数", "label_en": "Uses", "type": "num"},
            {"key": "gap", "label": "上位1社あたり÷全体の平均", "label_en": "Top-10 avg ÷ overall avg", "type": "num", "fmt": "0"},
            {"key": "kind", "label": "種類", "label_en": "Type"}]
    R = [{"id": "share", "tab": "上位10社の独占度", "tab_en": "Concentration", "title": "減税の大半を、ごく少数の会社が受けている措置", "title_en": "Tax breaks dominated by 10 companies",
          "desc": "適用総額10億円以上の措置。報告書では企業名は公表されていません。", "rows": big, "columns": cols, "method": meth, "method_en": meth_en,
          "share_label": "measure", "share_value": "share", "trend": oc.trend(big, "kind", 20, "措置", "措置")},
         {"id": "top", "tab": "上位10社の金額", "tab_en": "Top-10 amount", "title": "上位10社への適用額が大きい措置", "title_en": "Largest amounts to top 10",
          "rows": amt, "columns": cols, "method": meth, "method_en": meth_en, "share_label": "measure", "share_value": "top"},
         {"id": "kind", "tab": "種類別", "tab_en": "By type", "title": "措置の種類ごとの集中度", "title_en": "By type", "rows": krows, "method": meth, "method_en": meth_en,
          "share_label": "kind", "share_value": "share",
          "columns": [{"key": "kind", "label": "種類", "label_en": "Type"}, {"key": "share", "label": "上位10社が占める割合", "label_en": "Top-10 share", "type": "num", "fmt": "pct", "bar": True},
                      {"key": "top", "label": "上位10社（億円）", "label_en": "Top 10", "type": "num", "fmt": "1"}, {"key": "total", "label": "総額（億円）", "label_en": "Total", "type": "num", "fmt": "1"},
                      {"key": "n", "label": "措置数", "label_en": "Measures", "type": "num"}]}]
    n50 = sum(1 for r in big if r["share"] >= 0.5)
    meta = {"data_period": per,
            "headline": "適用総額10億円以上の%d措置のうち%d措置で、減税などの適用額の半分以上をわずか10社が受けていました。" % (len(big), n50),
            "headline_en": "In %d of %d major corporate tax breaks, just 10 companies took more than half of the total." % (n50, len(big)),
            "stats": [{"label": "集計した措置", "label_en": "Measures", "value": len(rows), "unit": "措置"},
                      {"label": "上位10社が半分以上を占める措置", "label_en": "Top-10 ≥ 50%", "value": n50, "unit": "措置"}], "sources": src}
    search = [{"n": r["measure"], "s": r["kind"], "k": [["上位10社の割合", "%.0f%%" % (r["share"] * 100)], ["適用総額", "%.1f億円" % r["total"]]]} for r in rows]
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
