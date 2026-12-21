# -*- coding: utf-8 -*-
"""
竹耀 開門紅衝刺榜（獨立網站：Streamlit Cloud 主程式設為 kaimen_app.py，與戰情室共用資料檔）

資料來源（全部放在 repo 根目錄，也可以在頁面側邊欄直接上傳測試）：
  kaimen_rules.xlsx     黃金首二日獎金試算（處經理提供的獎金級距表，直接讀表）
  kaimen_forecast.xlsx  預報表：姓名、預報FYC、去年同期FYC、揪團成功
  kaimen_products.xlsx  公司商品加碼表：商品代碼、繳費年期、門檻保費、12工／116/1工加碼%
  history_policies.csv  每日受理明細（auto_rename.py 產生，與戰情室共用）
  history_people.csv    人員名冊（取最新一天的姓名／分隊／職級）
"""
import io
import os
import re
from datetime import date, datetime

import pandas as pd
import streamlit as st

st.set_page_config(page_title="竹耀 開門紅衝刺榜", page_icon="🔥", layout="wide", initial_sidebar_state="collapsed")

ROOT = os.path.dirname(os.path.abspath(__file__))   # 獨立網站：與 app.py 同一層
MY_UNIT = "HC157"

DEFAULT_START = date(2026, 12, 15)   # 開始統計上傳進度
DEFAULT_END = date(2026, 12, 30)     # 黃金首二日最後一天

# 讀不到 kaimen_rules.xlsx 時的備援（= 116年1工 黃金首二日草案）
DEFAULT_RULES = {
    "split": 0.4,
    "tiers": [
        # 門檻FYC, 名稱, 揪團?, 總公司, 營管, 區部＋通訊處, 通訊處加碼, 突破加碼
        (50000, "5萬", False, 1688, 0, 0, 1000, 1000),
        (100000, "10萬", False, 1688, 0, 1312, 2000, 2000),
        (100000, "10萬（揪團成功）", True, 1688, 0, 4312, 3000, 2000),
        (200000, "20萬", False, 1688, 2400, 7912, 0, 4000),
        (300000, "30萬", False, 1688, 3600, 12712, 0, 6000),
        (500000, "50萬", False, 1688, 6000, 22312, 0, 10000),
        (1000000, "100萬", False, 1688, 12000, 46312, 0, 20000),
    ],
}

# ------------------------------------------------------------------ 樣式
CSS = """
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@400;500;700&display=swap" rel="stylesheet">
<style>
html, body, [class*="css"] { font-family: 'Noto Sans TC', sans-serif !important; }
.stApp { background: #F6F4EE; }
[data-testid="stHeader"] { background: transparent; }
.km-hd { background:#1B2A4A; color:#F3E3B5; border-radius:14px; padding:18px 24px; display:flex;
         justify-content:space-between; align-items:center; gap:12px; flex-wrap:wrap; margin-bottom:14px; }
.km-hd h1 { color:#F3E3B5 !important; font-size:26px; margin:0; padding:0; font-weight:700 !important; }
.km-hd .sub { color:#C9B98A; font-size:14px; margin-top:2px; }
.km-hd .ph { background:#C9A227; color:#1B2A4A; border-radius:8px; padding:5px 12px; font-size:14px; font-weight:700; }
.km-kp { display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:12px; margin-bottom:14px; }
@media (max-width:800px){ .km-kp{ grid-template-columns:repeat(2,minmax(0,1fr)); } }
.km-k { background:#fff; border:1px solid #E2DCCB; border-radius:10px; padding:12px 16px; }
.km-k span { color:#6B6A63; font-size:13px; }
.km-k b { display:block; font-size:24px; color:#1B2A4A; font-weight:700; }
.km-k small { color:#8A877C; font-size:12px; }
.km-card { background:#fff; border:1px solid #E2DCCB; border-radius:10px; padding:12px 16px; margin-bottom:12px; }
.km-card h3 { color:#1B2A4A !important; font-size:17px; margin:0 0 6px; }
.km-row { display:grid; grid-template-columns:86px minmax(0,1fr) 56px 96px; gap:10px; align-items:center;
          padding:6px 2px; border-bottom:1px solid #EEE9DC; font-size:14px; color:#1B2A4A; }
.km-row small { display:block; color:#8A877C; font-size:11px; }
.km-bar { position:relative; height:14px; background:#E4E8F0; border-radius:4px; }
.km-bar.tall { height:18px; margin-top:20px; }
.km-tg { position:absolute; top:-21px; font-size:12px; color:#1B2A4A; font-weight:700; white-space:nowrap; }
.km-av { position:absolute; top:0; line-height:18px; font-size:12px; color:#7A5A06; font-weight:700; white-space:nowrap; }
.km-av.in { color:#fff; padding-right:6px; }
.km-bar i { position:absolute; left:0; top:0; bottom:0; background:#C9A227; border-radius:4px; }
.km-bar i.f { background:#8A9BBE; }
.km-bar em { position:absolute; top:-3px; bottom:-3px; width:2px; background:#1B2A4A; }
.km-tag { font-size:12px; padding:2px 6px; border-radius:4px; background:#FAEEDA; color:#633806; text-align:center; white-space:nowrap; }
.km-tag.ok { background:#EAF3DE; color:#27500A; } .km-tag.z { background:#F1EFE8; color:#5F5E5A; }
.km-ly { display:flex; justify-content:space-between; align-items:baseline; padding:7px 0; border-bottom:1px solid #EEE9DC; color:#1B2A4A; font-size:14px; }
.km-ly small { display:block; color:#6B6A63; font-size:12px; }
.km-tot { display:flex; justify-content:space-between; padding:10px 0 4px; font-weight:700; color:#1B2A4A; }
.km-tot b { color:#854F0B; font-size:20px; }
.km-tip { background:#F6F1E1; border-radius:8px; padding:8px 10px; font-size:13px; color:#1B2A4A; margin-top:6px; }
.km-tr { display:grid; grid-template-columns:70px minmax(0,1fr) 48px; gap:8px; align-items:center; padding:4px 0; font-size:13px; color:#1B2A4A; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


def flat(html: str) -> str:
    return re.sub(r"\n\s*", "", html)


def norm(s) -> str:
    """姓名比對用：去空白、統一異體字（艶/艷）。"""
    return str(s).strip().replace(" ", "").replace("　", "").replace("艶", "艷")


def money(x: float) -> str:
    return f"{int(round(x)):,}"


def wan(x: float) -> str:
    v = x / 10000
    return f"{v:,.1f}".rstrip("0").rstrip(".") + " 萬"


def to_num(v) -> float:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return 0.0
    if isinstance(v, str):
        s = v.replace(",", "").replace("元", "").strip()
        m = re.match(r"^([\d.]+)\s*(萬|C)$", s, re.I)   # 10C、20萬 → 單位：萬
        if m:
            return float(m.group(1)) * 10000
        try:
            return float(s)
        except ValueError:
            return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def is_yes(v) -> bool:
    return str(v).strip().upper() in {"Y", "YES", "是", "V", "1", "TRUE", "O", "✓", "成功"}


# ------------------------------------------------------------------ 讀檔
def read_any(src):
    """src 可以是路徑或上傳的檔案；回傳 {工作表名: DataFrame(無表頭)}。"""
    if src is None:
        return {}
    name = src if isinstance(src, str) else src.name
    if isinstance(src, str) and not os.path.exists(src):
        return {}
    data = src if isinstance(src, str) else io.BytesIO(src.getvalue())
    head = open(src, "rb").read(8) if isinstance(src, str) else src.getvalue()[:8]
    if head.startswith(b"\xd0\xcf\x11\xe0") and not name.lower().endswith(".xls"):
        st.error(f"「{os.path.basename(name)}」有密碼保護，請先解密（清空密碼另存新檔）再上傳。")
        return {}
    if name.lower().endswith(".csv"):
        return {"csv": pd.read_csv(data, header=None, dtype=object, encoding="utf-8-sig")}
    return pd.read_excel(data, sheet_name=None, header=None, dtype=object)


def with_header(raw: pd.DataFrame, keys) -> pd.DataFrame:
    """找到第一列含有任一關鍵字的那一列當表頭。"""
    for i in range(min(len(raw), 15)):
        row = [str(x) for x in raw.iloc[i].tolist()]
        if any(k in c for c in row for k in keys):
            df = raw.iloc[i + 1:].copy()
            df.columns = [str(c).strip() for c in raw.iloc[i].tolist()]
            return df.dropna(how="all")
    return pd.DataFrame()


def pick_col(df: pd.DataFrame, *keys, exclude=()):
    for k in keys:
        for c in df.columns:
            if k.lower() in str(c).lower() and not any(e in str(c) for e in exclude):
                return c
    return None


def parse_rules(src) -> tuple[dict, str]:
    sheets = read_any(src)
    for _, raw in sheets.items():
        grid = raw.values.tolist()
        hdr = next((r for r in grid if str(r[0]).replace(" ", "") == "標準FYC"), None)
        if hdr is None:
            continue
        split = DEFAULT_RULES["split"]
        for r in grid:
            for j, c in enumerate(r[:-1]):
                if str(c).strip() == "區部分攤比例":
                    split = to_num(r[j + 1]) or split

        def row(label):
            for r in grid:
                if str(r[0]).strip().startswith(label):
                    return r
            return None

        rows = {k: row(k) for k in ("總公司", "營管", "區部＋通訊處", "通訊處加碼", "突破加碼")}
        if rows["總公司"] is None:
            continue
        tiers = []
        for j in range(1, len(hdr)):
            lab = hdr[j]
            if lab is None or (isinstance(lab, float) and pd.isna(lab)):
                continue
            lab = str(lab).strip()
            thr = to_num(lab.split("（")[0].split("(")[0])
            if not thr:
                continue
            g = lambda k: to_num(rows[k][j]) if rows[k] is not None and j < len(rows[k]) else 0
            tiers.append((thr, lab, "揪團" in lab, g("總公司"), g("營管"), g("區部＋通訊處"),
                          g("通訊處加碼"), g("突破加碼")))
        if tiers:
            title = str(grid[0][0]) if grid and grid[0][0] else "獎金試算"
            return {"split": split, "tiers": tiers, "title": title}, "kaimen_rules.xlsx"
    return dict(DEFAULT_RULES, title="（內建）黃金首二日獎金草案"), "內建預設"


def parse_forecast(src) -> pd.DataFrame:
    cols = ["姓名", "預報FYC", "去年同期FYC", "揪團成功"]
    for _, raw in read_any(src).items():
        df = with_header(raw, ["姓名", "業務員"])
        if df.empty:
            continue
        n = pick_col(df, "姓名", "業務員")
        t = pick_col(df, "預報", "目標")
        if n is None or t is None:
            continue
        ly = pick_col(df, "去年")
        gp = pick_col(df, "揪團")
        tm = pick_col(df, "分隊", "組別")
        ti = pick_col(df, "職級")
        blank = lambda x: "" if pd.isna(x) or str(x).strip() in ("", "nan", "None") else norm(x)
        out = pd.DataFrame({
            "姓名": df[n].map(norm),
            "預報FYC": df[t].map(to_num),
            "去年同期FYC": df[ly].map(to_num) if ly else 0.0,
            "揪團成功": df[gp].map(is_yes) if gp else False,
            "預報分隊": df[tm].map(blank) if tm else "",
            "預報職級": df[ti].map(blank) if ti else "",
        })
        return out[out["姓名"].ne("") & out["姓名"].ne("nan") & out["姓名"].ne("None")]
    return pd.DataFrame(columns=cols)


def norm_period(s) -> str:
    s = str(s).strip().upper().replace("Ｐ", "P")
    if s in ("不限", "全部", "ALL", "-"):
        return "不限"
    if s in ("", "0", "1", "1P", "躉", "躉繳", "NAN"):
        return "躉"
    return s if s.endswith("P") else s + "P"


def split_code(code: str):
    """6PFJ → ('PFJ','6P')；PFK → ('PFK','躉')；2FPE → ('FPE','2P')。"""
    m = re.match(r"^(\d{0,2})(\D.*)$", str(code).strip().upper())
    if not m:
        return str(code).strip().upper(), "躉"
    return m.group(2), norm_period(m.group(1))


def parse_products(src) -> pd.DataFrame:
    """商品加碼表：商品代碼、繳費年期、門檻保費(以上)、12工加碼%、116/1工加碼%。"""
    cols = ["代碼", "說明", "年期", "門檻", "率12", "率1"]
    for _, raw in read_any(src).items():
        df = with_header(raw, ["商品代碼"])
        if df.empty:
            continue
        c = pick_col(df, "商品代碼")
        p = pick_col(df, "年期")
        t = pick_col(df, "門檻")
        r12 = pick_col(df, "12工")
        r1 = pick_col(df, "1工", exclude=("12工",))
        if None in (c, p, t, r1):
            continue
        pct = lambda x: (to_num(str(x).replace("%", "")) / 100) if str(x).strip() not in ("", "nan", "None") else 0.0
        out = pd.DataFrame({
            "代碼": df[c].astype(str).str.strip().str.upper(),
            "說明": df[pick_col(df, "說明", "名稱")].astype(str) if pick_col(df, "說明", "名稱") else "",
            "年期": df[p].map(norm_period),
            "門檻": df[t].map(to_num),
            "率1": df[r1].map(pct),
        })
        # 沒有 12工 欄位時，統計期間內每一件都用 116/1工 比例
        out["率12"] = df[r12].map(pct) if r12 else out["率1"]
        calc = pick_col(df, "計算")
        if calc:  # 「否」＝依保額判斷的保障型商品，報表沒有保額，不計算
            out = out[~df[calc].astype(str).str.strip().isin(["否", "N", "n", "NO"]).values]
        out["門檻"] = out["門檻"].fillna(0)
        return out[out["代碼"].ne("") & out["代碼"].ne("NAN")]
    return pd.DataFrame(columns=cols)


def parse_when(v):
    """支援 115/12/15 下午 08:36:04、2026-12-15、Excel 日期等格式。"""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return pd.NaT
    if isinstance(v, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(v)
    t = str(v).strip()
    m = re.match(r"^(\d{2,4})[/.-](\d{1,2})[/.-](\d{1,2})(?:\s*(上午|下午|AM|PM)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?)?", t, re.I)
    if not m:
        return pd.to_datetime(t, errors="coerce")
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y < 1911:
        y += 1911
    h = int(m.group(5) or 0)
    ap = (m.group(4) or "").upper()
    if ap in ("下午", "PM") and h < 12:
        h += 12
    if ap in ("上午", "AM") and h == 12:
        h = 0
    try:
        return pd.Timestamp(y, mo, d, h, int(m.group(6) or 0), int(m.group(7) or 0))
    except ValueError:
        return pd.NaT


def parse_policies(src) -> pd.DataFrame:
    """受理明細：history_policies.csv 格式，或任何含『姓名』『FYC』欄位的表。"""
    cols = ["date", "name", "code", "fyc"]
    for _, raw in read_any(src).items():
        df = with_header(raw, ["name", "姓名", "業務員"])
        if df.empty:
            continue
        n = pick_col(df, "name", "姓名", "業務員")
        f = pick_col(df, "標準FYC", "fyc", "FYC", exclude=("累計",))
        if n is None or f is None:
            continue
        d = pick_col(df, "date", "上傳日期", "受理日", "日期")
        c = pick_col(df, "code", "險種", "商品代碼")
        u = pick_col(df, "unit", "單位", "通訊處")
        pr = pick_col(df, "實收保費", "prem", "保費", exclude=("年化",))
        out = pd.DataFrame({
            "date": df[d].map(parse_when) if d else pd.NaT,
            "name": df[n].map(norm),
            "code": df[c].astype(str).str.strip().str.upper() if c else "",
            "fyc": df[f].map(to_num),
            "prem": df[pr].map(to_num) if pr else 0.0,
        })
        if u:
            ok = df[u].astype(str).str.contains(f"{MY_UNIT}|竹耀", na=False).values | df[u].isna().values
            out = out[ok]
        return out[out["name"].ne("") & out["name"].ne("nan")]
    return pd.DataFrame(columns=cols)


@st.cache_data(show_spinner=False)
def load_roster(mtime: float) -> pd.DataFrame:
    p = os.path.join(ROOT, "history_people.csv")
    if not os.path.exists(p):
        return pd.DataFrame(columns=["姓名", "分隊", "職級"])
    df = pd.read_csv(p, encoding="utf-8-sig")
    df = df[df["unit"].astype(str) == MY_UNIT]
    last = df["date"].max()
    df = df[df["date"] == last]
    return pd.DataFrame({"姓名": df["name"].map(norm), "分隊": df["team"].map(norm),
                         "職級": df["title"].astype(str)}).drop_duplicates("姓名")


def mtime(*names):
    return sum(os.path.getmtime(os.path.join(ROOT, n)) for n in names if os.path.exists(os.path.join(ROOT, n)))


# ------------------------------------------------------------------ 獎金計算
def tier_bonus(v: float, group_ok: bool, broke: bool, rules: dict):
    """回傳 (級距名稱, 門檻, 明細dict)。v=統計期間 FYC。"""
    split = rules["split"]
    best = None
    for t in rules["tiers"]:
        thr, lab, needs_group = t[0], t[1], t[2]
        if v < thr or (needs_group and not group_ok):
            continue
        total = sum(t[3:8])
        if best is None or thr > best[0] or (thr == best[0] and total > sum(best[3:8])):
            best = t
    zero = {"總公司": 0, "營管": 0, "區部": 0, "通訊處": 0, "通訊處加碼": 0, "突破加碼": 0}
    if best is None:
        return "未達門檻", 0, zero
    thr, lab, _, hq, ops, rd_unit, unit_add, brk = best
    rd = round(rd_unit * split)
    return lab, thr, {"總公司": hq, "營管": ops, "區部": rd, "通訊處": rd_unit - rd,
                      "通訊處加碼": unit_add, "突破加碼": brk if broke else 0}


W1_START = DEFAULT_END  # 由側邊欄覆寫：116/1工 開始日


def product_lines(pol: pd.DataFrame, products: pd.DataFrame) -> pd.DataFrame:
    """逐件比對商品加碼表，回傳符合加碼的保單明細。"""
    if pol.empty or products.empty:
        return pd.DataFrame()
    out = []
    for _, r in pol.iterrows():
        prod, per = split_code(r["code"])
        cand = products[(products["代碼"] == prod) & products["年期"].isin([per, "不限"]) & (products["門檻"] <= r["prem"])]
        if cand.empty:
            continue
        best = cand.sort_values("門檻").iloc[-1]
        d = r["date"].date() if pd.notna(r["date"]) else W1_START
        in_w1 = d >= W1_START or best["率12"] == best["率1"]
        rate = best["率1"] if in_w1 else best["率12"]
        if rate <= 0:
            continue
        out.append({"受理日": r["date"], "險種": r["code"], "實收保費": r["prem"], "工作月": "116/1工" if in_w1 else "12工",
                    "加碼%": rate, "商品加碼": round(r["prem"] * rate)})
    return pd.DataFrame(out)


def product_bonus(pol: pd.DataFrame, products: pd.DataFrame) -> float:
    lines = product_lines(pol, products)
    return float(lines["商品加碼"].sum()) if not lines.empty else 0.0


def person_total(v, group_ok, broke, pol, rules, products):
    lab, thr, d = tier_bonus(v, group_ok, broke, rules)
    prod = product_bonus(pol, products)
    layers = {
        "總公司＋營管＋區部": d["總公司"] + d["營管"] + d["區部"],
        "通訊處獎金＋加碼": d["通訊處"] + d["通訊處加碼"],
        "突破加碼": d["突破加碼"],
        "公司商品加碼": prod,
    }
    return lab, thr, d, layers, sum(layers.values())


def next_step(v, group_ok, last_year, pol, rules, products):
    now = person_total(v, group_ok, v > last_year, pol, rules, products)[4]
    for thr in sorted({t[0] for t in rules["tiers"]}):
        if thr > v:
            gain = person_total(thr, group_ok, thr > last_year, pol, rules, products)[4] - now
            if gain > 0:
                return thr - v, gain, thr
    return None


# ------------------------------------------------------------------ 側邊欄：資料與測試
with st.sidebar:
    st.markdown("### 🔥 開門紅設定")
    start = st.date_input("統計起日", DEFAULT_START)
    end = st.date_input("統計迄日（結算）", DEFAULT_END)
    W1_START = st.date_input("116/1工 開始日（商品加碼改用1工比例）", date(2026, 12, 29))
    sim = st.checkbox("模擬今天日期（測試用）")
    today = st.date_input("模擬日期", date.today(), disabled=not sim) if sim else date.today()
    st.markdown("---")
    st.markdown("**上傳檔案測試**（不上傳就用 repo 裡的檔案）")
    up_pol = st.file_uploader("上傳報表（開門紅上傳明細，或 history_policies.csv）", type=["csv", "xlsx", "xlsm", "xls"])
    up_fc = st.file_uploader("預報表 kaimen_forecast.xlsx", type=["xlsx", "xls", "csv"])
    up_rules = st.file_uploader("獎金試算表 kaimen_rules.xlsx", type=["xlsx", "xls"])
    up_prod = st.file_uploader("商品加碼表 kaimen_products.xlsx", type=["xlsx", "xls", "csv"])

rules, rules_src = parse_rules(up_rules or os.path.join(ROOT, "kaimen_rules.xlsx"))
forecast = parse_forecast(up_fc or os.path.join(ROOT, "kaimen_forecast.xlsx"))
products = parse_products(up_prod or os.path.join(ROOT, "kaimen_products.xlsx"))
def report_path():
    for f in ("kaimen_report.xlsx", "kaimen_report.xlsm", "kaimen_report.xls", "kaimen_report.csv"):
        if os.path.exists(os.path.join(ROOT, f)):
            return os.path.join(ROOT, f)
    return None


# 12/29 之前：「上傳未受理」報表（kaimen_report）；12/29 起：戰情室每日受理資料（history_policies.csv）
accepted = today >= W1_START
if accepted:
    pol_src = up_pol or os.path.join(ROOT, "history_policies.csv")
    cnt_start = W1_START
else:
    pol_src = up_pol or report_path()
    cnt_start = start
policies = parse_policies(pol_src) if pol_src else parse_policies(None)
pol_label = up_pol.name if up_pol else (os.path.basename(pol_src) if pol_src else "尚未放上傳報表")
roster = load_roster(mtime("history_people.csv"))

# 統計期間內的受理
if not policies.empty and policies["date"].notna().any():
    in_rng = policies["date"].dt.date.between(cnt_start, end)
    pol_rng = policies[in_rng | policies["date"].isna()]
    data_day = policies["date"].max()
else:
    pol_rng = policies
    data_day = None

# ------------------------------------------------------------------ 組合每個人
# 開門紅名單以預報表為準（不在預報表的人不列入）；分隊／職級預報表有填就用，沒填就用戰情室名冊
if forecast.empty:
    people = roster.assign(預報FYC=0.0, 去年同期FYC=0.0, 揪團成功=False)
else:
    people = forecast.merge(roster, on="姓名", how="left")
    people["分隊"] = people["預報分隊"].where(people["預報分隊"].ne(""), people["分隊"])
    people["職級"] = people["預報職級"].where(people["預報職級"].ne(""), people["職級"])
people["分隊"] = people["分隊"].fillna("未分隊")
people["職級"] = people["職級"].fillna("")
people["預報FYC"] = people["預報FYC"].fillna(0.0)
people["去年同期FYC"] = people["去年同期FYC"].fillna(0.0)
people["揪團成功"] = people["揪團成功"].fillna(False).astype(bool)
act = pol_rng.groupby("name")["fyc"].sum() if not pol_rng.empty else pd.Series(dtype=float)
extra = sorted(set(act.index) - set(people["姓名"])) if forecast.empty else []
if extra:
    people = pd.concat([people, pd.DataFrame({"姓名": extra, "分隊": "未分隊", "職級": "",
                                              "預報FYC": 0.0, "去年同期FYC": 0.0, "揪團成功": False})])
people["實績FYC"] = people["姓名"].map(act).fillna(0.0)

started = today >= start
rows = []
for _, p in people.iterrows():
    pol = pol_rng[pol_rng["name"] == p["姓名"]] if not pol_rng.empty else pol_rng
    v = p["實績FYC"] if started else p["預報FYC"]
    # 突破：首二日業績高於去年同期；去年同期沒有業績的人，只要有業績就算突破
    broke = v > p["去年同期FYC"]
    lab, thr, d, layers, tot = person_total(v, p["揪團成功"], broke, pol, rules, products)
    rows.append(dict(p, 依據FYC=v, 級距=lab, 突破=broke, 明細=d, 分層=layers, 獎金=tot))
board = pd.DataFrame(rows)

# ------------------------------------------------------------------ 用語（上傳未受理 vs 正式受理）
if accepted:
    W_ACT, W_ACT2 = "首二日受理", "受理"
    W_BONUS, W_BONUS_NOTE = "目前已入袋", "依首二日實際受理計算"
else:
    W_ACT, W_ACT2 = "已上傳（待受理）", "上傳"
    W_BONUS, W_BONUS_NOTE = "預估獎金", "若上傳件於首二日全數受理"

# ------------------------------------------------------------------ 標頭與 KPI
days_total = (end - start).days + 1
days_gone = min(max((today - start).days + 1, 0), days_total)
if not started:
    sub = f"預報收件中 · 距離 {start.month}/{start.day} 開始統計還有 {(start - today).days} 天"
    phase = "預報階段"
elif today < W1_START:
    sub = (f"上傳累積中 · 距離 {W1_START.month}/{W1_START.day} 黃金首二日正式受理還有 {(W1_START - today).days} 天")
    phase = "上傳累積"
elif today <= end:
    sub = f"黃金首二日 {W1_START.month}/{W1_START.day} – {end.month}/{end.day} · 正式受理中"
    phase = "黃金首二日"
else:
    sub = f"統計 {start.month}/{start.day} – {end.month}/{end.day} · 已結算"
    phase = "結算"
if data_day is not None and pd.notna(data_day):
    _d = pd.Timestamp(data_day)
    upd = f"資料更新至 {_d:%m/%d}{'' if (_d.hour, _d.minute) == (0, 0) else f' {_d:%H:%M}'}（{pol_label}）"
else:
    upd = ""
st.markdown(flat(f"""
<div class="km-hd"><div><h1>竹耀 HC157 開門紅衝刺榜</h1><div class="sub">{sub}　{upd}</div></div>
<div class="ph">{phase}</div></div>"""), unsafe_allow_html=True)

T = board["預報FYC"].sum()
A = board["實績FYC"].sum()
n_fc = int((board["預報FYC"] > 0).sum())
n_hit = int(((board["實績FYC"] >= board["預報FYC"]) & (board["預報FYC"] > 0)).sum())
n_tier = int((board["級距"] != "未達門檻").sum())
B = board["獎金"].sum()
if started:
    kp = [("團隊預報 FYC", wan(T), f"{n_fc} 人預報"),
          (f"{W_ACT} FYC", wan(A), f"預報達成率 {A / T:.0%}" if T else "尚無預報"),
          (f"{W_ACT2}已達預報", f"{n_hit} / {n_fc} 人", f"進入獎金級距 {n_tier} 人"),
          (W_BONUS, f"{money(B)} 元", W_BONUS_NOTE)]
else:
    kp = [("團隊預報 FYC", wan(T), f"{n_fc} / {len(roster)} 人已預報"),
          ("平均每人目標", wan(T / n_fc) if n_fc else "–", ""),
          ("達標後進入級距", f"{n_tier} 人", ""),
          ("全員達標可領獎金", f"{money(B)} 元", "以預報 FYC 試算")]
st.markdown('<div class="km-kp">' + "".join(
    f'<div class="km-k"><span>{a}</span><b>{b}</b><small>{c}</small></div>' for a, b, c in kp) + "</div>",
    unsafe_allow_html=True)

if started and not accepted:
    st.markdown(flat(f"""<div style="background:#FFF7E0;border:1px solid #E9D48F;border-radius:10px;padding:10px 14px;
margin-bottom:12px;color:#633806;font-size:14px">📌 {start.month}/{start.day} 起的案件先停在<b>「上傳未受理」</b>，
要到 <b>{W1_START.month}/{W1_START.day}–{end.month}/{end.day} 黃金首二日</b>正式受理才算業績、才計獎金。
以下金額都是<b>「上傳件全數於首二日受理」時的預估</b>。</div>"""), unsafe_allow_html=True)

if forecast.empty:
    st.info("還沒有預報資料：把 kaimen_forecast.xlsx 放進 repo，或從左側上傳預報表。")
if products.empty:
    st.caption("ℹ️ 尚未設定公司商品加碼表（kaimen_products.xlsx），商品加碼暫以 0 元計算。")

# ------------------------------------------------------------------ 主畫面
left, right = st.columns([1.5, 1], gap="medium")

with left:
    teams = ["全處"] + sorted([t for t in board["分隊"].unique() if t != "未分隊"]) + \
            (["未分隊"] if (board["分隊"] == "未分隊").any() else [])
    tm = st.radio("分隊", teams, horizontal=True, label_visibility="collapsed",
                  format_func=lambda t: t if t in ("全處", "未分隊") else f"{t}組")
    view = board if tm == "全處" else board[board["分隊"] == tm]
    if started:
        view = view.assign(_r=view["實績FYC"] / view["預報FYC"].where(view["預報FYC"] > 0)) \
                   .sort_values(["_r", "實績FYC"], ascending=False, na_position="last")
    else:
        view = view.sort_values("預報FYC", ascending=False)
    mx = max(board["預報FYC"].max(), board["實績FYC"].max(), 1) * 1.05
    html = []
    for _, p in view.iterrows():
        t, a = p["預報FYC"], p["實績FYC"]
        nm = f'<span>{p["姓名"]}<small>{p["職級"]}</small></span>'
        if not started:
            tag = f'<span class="km-tag">{money(p["獎金"])} 元</span>' if t else '<span class="km-tag z">未預報</span>'
            html.append(f'<div class="km-row">{nm}<div class="km-bar"><i class="f" style="width:{t / mx * 100:.1f}%"></i></div>'
                        f'<span>{wan(t) if t else "–"}</span>{tag}</div>')
        else:
            pct = f"{a / t:.0%}" if t else "–"
            if t and a >= t:
                tag = f'<span class="km-tag ok">{W_ACT2}達標</span>'
            elif a == 0:
                tag = '<span class="km-tag z">尚未上傳</span>'
            elif t:
                tag = f'<span class="km-tag">差 {wan(t - a)}</span>'
            else:
                tag = '<span class="km-tag z">未預報</span>'
            tp, ap = t / mx * 100, a / mx * 100
            mark = ""
            if t:
                shift = "-100%" if tp > 88 else ("0" if tp < 8 else "-50%")
                mark = (f'<em style="left:{tp:.1f}%"></em>'
                        f'<span class="km-tg" style="left:{tp:.1f}%;transform:translateX({shift})">目標 {wan(t)}</span>')
            if a:
                if ap > 72:
                    av = f'<span class="km-av in" style="right:{100 - ap:.1f}%">{wan(a)}</span>'
                else:
                    # 數字會碰到目標線時，改放在目標線右邊
                    pos = tp if (t and ap < tp and tp - ap < 13) else ap
                    av = f'<span class="km-av" style="left:calc({pos:.1f}% + 6px)">{wan(a)}</span>'
            else:
                av = ""
            html.append(f'<div class="km-row">{nm}<div class="km-bar tall"><i style="width:{ap:.1f}%"></i>{mark}{av}</div>'
                        f'<span>{pct}</span>{tag}</div>')
    title = f"個人進度　<small style='color:#6B6A63;font-weight:400'>金條＝{W_ACT}，深線＝預報目標</small>" if started else "個人預報目標"
    st.markdown(f'<div class="km-card"><h3>{title}</h3>{"".join(html)}</div>', unsafe_allow_html=True)

with right:
    names = view["姓名"].tolist() or board["姓名"].tolist()
    who = st.selectbox("查看個人獎金", names)
    p = board[board["姓名"] == who].iloc[0]
    pol = pol_rng[pol_rng["name"] == who] if not pol_rng.empty else pol_rng
    d, L = p["明細"], p["分層"]
    plines = product_lines(pol, products) if started else pd.DataFrame()
    head = (f'{p["分隊"]}組 · 預報 {wan(p["預報FYC"])} · {W_ACT} {wan(p["實績FYC"])}' if started
            else f'{p["分隊"]}組 · 預報 {wan(p["預報FYC"])} · 以下為達成預報時可領')
    if p["去年同期FYC"] > 0:
        brk_note = f'去年首二日 {money(p["去年同期FYC"])}，' + ("已突破" if p["突破"] else f'還差 {money(p["去年同期FYC"] - p["依據FYC"])} 才突破')
    else:
        brk_note = "去年首二日無業績，有業績即算突破"
    items = [
        ("總公司＋營管＋區部", f'總公司 {money(d["總公司"])}、營管 {money(d["營管"])}、區部 {money(d["區部"])}'),
        ("通訊處獎金＋加碼", f'通訊處分攤 {money(d["通訊處"])}、通訊處加碼 {money(d["通訊處加碼"])}'),
        ("突破加碼", brk_note),
        ("公司商品加碼", (f"{len(plines)} 件符合加碼（共 {len(pol)} 件{W_ACT2}）" if len(pol) else "尚無上傳")
                         if not products.empty else "尚未設定商品加碼表"),
    ]
    ly = "".join(f'<div class="km-ly"><div>{k}<small>{s}</small></div><span>{money(L[k])} 元</span></div>'
                 for k, s in items)
    tip = ""
    nx = next_step(p["依據FYC"], p["揪團成功"], p["去年同期FYC"], pol, rules, products)
    if nx:
        tip = f'<div class="km-tip">再衝 <b>{wan(nx[0])}</b> FYC 到 {wan(nx[2])} 級距，可多領 <b style="color:#854F0B">{money(nx[1])} 元</b></div>'
    elif p["依據FYC"] > 0:
        tip = '<div class="km-tip">已達最高級距，繼續衝刺！</div>'
    st.markdown(flat(f"""
<div class="km-card"><h3>{who} 的獎金</h3><div style="color:#6B6A63;font-size:13px">{head}</div>
<div style="font-size:13px;color:#1B2A4A;margin-top:4px">目前級距：<b>{p["級距"]}</b>{"　揪團成功" if p["揪團成功"] else ""}</div>
{ly}<div class="km-tot"><span>{W_BONUS if started else "達標可領合計"}</span><b>{money(p["獎金"])} 元</b></div>{tip}</div>"""),
        unsafe_allow_html=True)

    ts = board[board["分隊"] != "未分隊"].groupby("分隊")[["預報FYC", "實績FYC"]].sum()
    if not ts.empty:
        if started:
            ts = ts.assign(r=ts["實績FYC"] / ts["預報FYC"].where(ts["預報FYC"] > 0)).sort_values("r", ascending=False)
            tr = "".join(f'<div class="km-tr"><span>{k}組</span><div class="km-bar"><i style="width:{min(r if pd.notna(r) else 0, 1) * 100:.0f}%"></i></div>'
                         f'<span>{"–" if pd.isna(r) else f"{r:.0%}"}</span></div>' for k, r in ts["r"].items())
            st.markdown(f'<div class="km-card"><h3>分隊達成率</h3>{tr}</div>', unsafe_allow_html=True)
        else:
            ts = ts.sort_values("預報FYC", ascending=False)
            m2 = max(ts["預報FYC"].max(), 1)
            tr = "".join(f'<div class="km-tr"><span>{k}組</span><div class="km-bar"><i class="f" style="width:{v / m2 * 100:.0f}%"></i></div>'
                         f'<span>{wan(v)}</span></div>' for k, v in ts["預報FYC"].items())
            st.markdown(f'<div class="km-card"><h3>分隊預報目標</h3>{tr}</div>', unsafe_allow_html=True)

# ------------------------------------------------------------------ 獎金級距表與明細下載
if started and not plines.empty:
    with right:
        with st.expander(f"🎁 {who} 的商品加碼明細（{len(plines)} 件）"):
            show = plines.assign(受理日=plines["受理日"].dt.strftime("%m/%d"),
                                 實收保費=plines["實收保費"].map(money),
                                 **{"加碼%": plines["加碼%"].map(lambda x: f"{x:.1%}"),
                                    "商品加碼": plines["商品加碼"].map(money)})
            st.dataframe(show, hide_index=True, width="stretch")

with st.expander("📋 獎金級距表（依 " + rules_src + "）"):
    tb = pd.DataFrame([{"級距": t[1], "總公司": t[3], "營管": t[4],
                        "區部": round(t[5] * rules["split"]), "通訊處": t[5] - round(t[5] * rules["split"]),
                        "通訊處加碼": t[6], "突破加碼": t[7], "合計(含突破)": sum(t[3:8])} for t in rules["tiers"]])
    st.dataframe(tb, hide_index=True, width="stretch")
    st.caption("合計＝總公司＋營管＋區部獎金＋通訊處獎金＋通訊處加碼＋突破加碼（突破加碼需高於去年同期自己的業績）。")

if not products.empty:
    with st.expander("🎁 公司商品加碼表（依 kaimen_products.xlsx）"):
        pv = products.assign(門檻=products["門檻"].map(lambda x: f"{x / 10000:g}萬以上" if x else "無門檻"),
                             率12=products["率12"].map(lambda x: f"{x:.1%}"),
                             率1=products["率1"].map(lambda x: f"{x:.1%}"))
        pv = pv.rename(columns={"代碼": "商品", "門檻": "門檻保費", "率12": "12工", "率1": "116/1工"})
        if (products["率12"] == products["率1"]).all():
            pv = pv.drop(columns=["12工"])
        st.dataframe(pv, hide_index=True, width="stretch")
        st.caption("商品加碼＝每件實收保費 × 加碼%。依保額判斷的保障型商品（SDG、LTQ 等）報表沒有保額，暫不計算。" + ("" if (products["率12"] == products["率1"]).all() else "受理日在 116/1工 開始日之前用 12工 比例。"))

with st.expander("🧾 全員試算明細（可下載）"):
    out = board[["分隊", "姓名", "職級", "預報FYC", "實績FYC", "去年同期FYC", "揪團成功", "級距", "獎金"]].copy()
    for k in ["總公司＋營管＋區部", "通訊處獎金＋加碼", "突破加碼", "公司商品加碼"]:
        out[k] = board["分層"].map(lambda x: x[k])
    out = out.sort_values(["分隊", "獎金"], ascending=[True, False])
    st.dataframe(out, hide_index=True, width="stretch")
    buf = io.BytesIO()
    out.to_excel(buf, index=False)
    st.download_button("下載 Excel", buf.getvalue(), file_name=f"開門紅試算_{today:%m%d}.xlsx")
