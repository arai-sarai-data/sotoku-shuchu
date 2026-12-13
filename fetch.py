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


def cell(raw, i, j):
    try:
        v = raw.iat[i, j]
    except IndexError:
        return ""
    return "" if v is None or (isinstance(v, float) and v != v) else unicodedata.normalize("NFKC", str(v)).strip()


LABEL = {}


def summary(b):
    """総括表：根拠条文の列が埋まった行から次の措置までを1つの措置とし、措置名（複数行）と、
    最新年度の 適用件数・適用法人数・適用総額（千円）を読む。"""
    out = {}
    for sh, raw in pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, dtype=object).items():
        if raw.empty:
            continue
        hdr = next((i for i in range(min(10, len(raw))) if any("措置名" in cell(raw, i, j) for j in range(raw.shape[1]))), None)
        if hdr is None:
            continue
        cc = next(j for j in range(raw.shape[1]) if "根拠条文" in cell(raw, hdr, j))
        nc = next(j for j in range(raw.shape[1]) if "措置名" in cell(raw, hdr, j))
        ycols = [j for j in range(raw.shape[1]) if re.search(r"\d+年度", cell(raw, hdr, j))]
        oc.check(ycols, "総括表の年度の列が見つかりません")
        y0 = ycols[-1]
        LABEL["year"] = cell(raw, hdr, y0)
        cols = {}
        for j in range(y0, min(y0 + 3, raw.shape[1])):
            h = cell(raw, hdr + 1, j)
            if "件数" in h:
                cols["n"] = j
            elif "法人数" in h:
                cols["corp"] = j
            elif "総額" in h:
                cols["total"] = j
                mul = 1e3 if "千円" in h else (1e6 if "百万円" in h else 1.0)
        oc.check(len(cols) == 3, "総括表の列（件数・法人数・総額）が見つかりません: %s" % cols)
        cur, name, got = None, "", False
        for i in range(hdr + 2, len(raw)):
            if cell(raw, i, cc):
                if cur and name:
                    out.setdefault(norm(name), cur)
                name, cur, got = "", None, False
            t = cell(raw, i, nc)
            if t and not got:
                name += t
            n, t2 = oc.num(cell(raw, i, cols["n"])), oc.num(cell(raw, i, cols["total"]))
            if not got and n and t2:
                cur, got = (n, t2 * mul), True
        if cur and name:
            out.setdefault(norm(name), cur)
    return out


def top10(b):
    """高額適用額：4列ずつ横に並んだ措置のブロック（措置名・順位・法人コード・適用額・上位合計金額）を読む。
    法人コードは財務省が付けた匿名の番号（企業名は公表されていない）。"""
    out = {}
    for sh, raw in pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, dtype=object).items():
        if raw.empty:
            continue
        for i in range(len(raw)):
            for j in range(raw.shape[1]):
                if cell(raw, i, j).replace(" ", "").replace("\u3000", "") != "順位":
                    continue
                code_c = next((k for k in range(j, j + 8) if "法人コード" in cell(raw, i, k)), None)
                amt_c = next((k for k in range(j, j + 10) if "適用額" in cell(raw, i, k)), None)
                if code_c is None or amt_c is None:
                    continue
                mul = 1e3 if "千円" in cell(raw, i, amt_c) else 1.0
                name = ""
                for k in range(i - 1, max(-1, i - 8), -1):
                    t = cell(raw, k, code_c)
                    if t and "特別措置" not in t and "法人税関係" not in t:
                        name = t
                        break
                tops, total = [], None
                for k in range(i + 1, min(len(raw), i + 30)):
                    head = cell(raw, k, j)
                    if "上位合計" in head:
                        total = oc.num(cell(raw, k, amt_c))
                        break
                    if head == "第":
                        v = oc.num(cell(raw, k, amt_c))
                        if v is not None:
                            tops.append((cell(raw, k, code_c), v * mul))
                if name and tops:
                    out.setdefault(norm(name), {"tops": tops, "total": (total * mul) if total else sum(v for _, v in tops)})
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
    codes = defaultdict(lambda: {"amt": 0.0, "n": 0, "m": []})
    for nm, tv in T.items():
        k = match(nm, S)
        if not k:
            continue
        n, total = S[k]
        tops = [v for _, v in tv["tops"]]
        top = tv["total"]
        if top > total * 1.001 or total <= 0:          # 検算：上位10社の合計は総額を超えない
            bad += 1
            continue
        kind = "税額控除" if "控除" in k else ("特別償却" if "償却" in k else ("準備金" if "準備金" in k else ("所得の特別控除・損金算入" if re.search(r"損金|所得", k) else "その他")))
        for code, v in tv["tops"]:
            if code:
                c = codes[code]; c["amt"] += v; c["n"] += 1; c["m"].append(k)
        rows.append({"measure": k, "kind": kind, "share": top / total, "top": top / 1e8, "total": total / 1e8, "n": int(n),
                     "per_top": top / len(tops) / 1e8, "per_all": total / n / 1e8 if n else None, "gap": (top / len(tops)) / (total / n) if n else None})
    oc.log("集計できた措置", len(rows), "検算が合わず除外", bad)
    oc.check(len(rows) >= 20, "集計できた措置が少なすぎます(%d)" % len(rows))
    big = sorted([r for r in rows if r["total"] >= 10 and r["n"] > 10], key=lambda r: -r["share"])   # 10社以下の措置は100%になるのが当然なので除く
    amt = sorted(rows, key=lambda r: -r["top"])
    kinds = defaultdict(lambda: [0.0, 0.0, 0])
    for r in rows:
        a = kinds[r["kind"]]; a[0] += r["top"]; a[1] += r["total"]; a[2] += 1
    crows = sorted([{"code": c, "amt": v["amt"] / 1e8, "n": v["n"], "measures": "・".join(v["m"][:6])[:120]} for c, v in codes.items()],
                   key=lambda r: -r["amt"])
    krows = sorted([{"kind": k, "share": v[0] / v[1], "top": v[0], "total": v[1], "n": v[2]} for k, v in kinds.items()], key=lambda r: -r["share"])
    yl = re.sub(r"\s", "", LABEL.get("year", ""))
    yl = ("令和" + yl) if yl and not yl.startswith(("令和", "平成")) else yl
    per = "租税特別措置の適用実態調査（%s分）" % (yl or "最新")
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
          "desc": "適用総額10億円以上で、11件以上適用された措置。報告書では企業名は公表されていません。", "rows": big, "columns": cols, "method": meth, "method_en": meth_en,
          "share_label": "measure", "share_value": "share", "trend": oc.trend(big, "kind", 20, "措置", "措置")},
         {"id": "top", "tab": "上位10社の金額", "tab_en": "Top-10 amount", "title": "上位10社への適用額が大きい措置", "title_en": "Largest amounts to top 10",
          "rows": amt, "columns": cols, "method": meth, "method_en": meth_en, "share_label": "measure", "share_value": "top"},
         {"id": "kind", "tab": "種類別", "tab_en": "By type", "title": "措置の種類ごとの集中度", "title_en": "By type", "rows": krows, "method": meth, "method_en": meth_en,
          "share_label": "kind", "share_value": "share",
          "columns": [{"key": "kind", "label": "種類", "label_en": "Type"}, {"key": "share", "label": "上位10社が占める割合", "label_en": "Top-10 share", "type": "num", "fmt": "pct", "bar": True},
                      {"key": "top", "label": "上位10社（億円）", "label_en": "Top 10", "type": "num", "fmt": "1"}, {"key": "total", "label": "総額（億円）", "label_en": "Total", "type": "num", "fmt": "1"},
                      {"key": "n", "label": "措置数", "label_en": "Measures", "type": "num"}]},
         {"id": "company", "tab": "匿名の会社別", "tab_en": "By anonymous company", "title": "複数の減税で上位に入る会社（財務省の匿名コード）",
          "title_en": "Companies at the top of several tax breaks (anonymous codes)",
          "desc": "法人コードは財務省が付けた匿名の番号で、同じコードは同じ会社です。企業名は公表されていません。異なる種類の措置の適用額を合計しています。",
          "rows": crows, "method": meth, "method_en": meth_en, "share_label": "code", "share_value": "amt",
          "columns": [{"key": "code", "label": "法人コード（匿名）", "label_en": "Anonymous code"},
                      {"key": "amt", "label": "上位に入った措置の適用額合計（億円）", "label_en": "Total (100M JPY)", "type": "num", "fmt": "1", "bar": True},
                      {"key": "n", "label": "上位10社に入った措置の数", "label_en": "Measures", "type": "num"},
                      {"key": "measures", "label": "措置", "label_en": "Measures"}]}]
    n50 = sum(1 for r in big if r["share"] >= 0.5)
    meta = {"data_period": per,
            "headline": "適用総額10億円以上・11件以上適用の%d措置のうち%d措置で、減税などの適用額の半分以上をわずか10社が受けていました。" % (len(big), n50),
            "headline_en": "In %d of %d major corporate tax breaks, just 10 companies took more than half of the total." % (n50, len(big)),
            "stats": [{"label": "集計した措置", "label_en": "Measures", "value": len(rows), "unit": "措置"},
                      {"label": "上位10社が半分以上を占める措置", "label_en": "Top-10 ≥ 50%", "value": n50, "unit": "措置"}], "sources": src}
    search = [{"n": r["measure"], "s": r["kind"], "k": [["上位10社の割合", "%.0f%%" % (r["share"] * 100)], ["適用総額", "%.1f億円" % r["total"]]]} for r in rows]
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
