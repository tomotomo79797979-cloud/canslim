import datetime
import json
import math
import os
import sys

import canslim_all as ca

OUT_DIR = "docs"


def clean(v):
    if v is None:
        return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    if isinstance(v, (bool,)):
        return v
    if isinstance(v, (int, float, str)):
        return v
    try:
        return float(v)
    except Exception:
        return str(v)


def mark(j, key, miss):
    if miss:
        return "?"
    return "○" if j[key] else "×"


def build_rows(rows):
    out = []
    for rw in rows:
        x, f, j = rw["x"], rw["f"], rw["j"]
        c_g, a_g = f.get("c"), f.get("a")
        out.append({
            "t": rw["t"], "name": f.get("name"), "sector": f.get("sector"),
            "px": clean(x["px"]),
            "C": mark(j, "C", c_g is None), "A": mark(j, "A", a_g is None), "N": mark(j, "N", False),
            "S": mark(j, "S", x["ud"] is None), "L": mark(j, "L", False),
            "I": mark(j, "I", f.get("inst") is None), "M": mark(j, "M", False),
            "score": j["score"], "rs": clean(rw["rs"]),
            "status": x["status"], "pivot": clean(x["pivot"]), "to_pivot": clean(x["to_pivot"]),
            "entry": clean(x["entry"]), "chase": clean(x["chase"]), "stop": clean(x["stop"]),
            "loss": clean(x["loss"]), "shares": clean(x["shares"]), "overall": j["overall"],
            "cg": "黒字転換" if c_g == "turn" else clean(c_g),
            "ag": "黒字転換" if a_g == "turn" else clean(a_g),
            "sg": clean(f.get("s")), "inst": clean(f.get("inst")),
            "near": clean(x["near"]), "vratio": clean(x["vratio"]),
        })
    return out


PAGE = """<!doctype html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>全市場 CAN SLIM</title>
<style>
:root{--bg:#ffffff;--fg:#1d1d1f;--sub:#6b6b70;--line:#e2e2e6;--head:#2c3e50;--headfg:#fff;--ok:#00712d;--ng:#c00000;--warn:#d97706;--info:#1f497d;--card:#f6f6f8}
@media (prefers-color-scheme:dark){:root{--bg:#16161a;--fg:#ececf0;--sub:#9a9aa3;--line:#33333a;--head:#2b3a4a;--headfg:#fff;--ok:#4cc27a;--ng:#ff6b6b;--warn:#f0a63a;--info:#7fb0ee;--card:#1f1f25}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--fg);font-family:"Meiryo","Hiragino Sans",system-ui,sans-serif;font-size:14px;padding:env(safe-area-inset-top,0) 0 env(safe-area-inset-bottom,0)}
header{padding:14px 14px 6px}
h1{font-size:18px;margin:0 0 4px}
.sub{color:var(--sub);font-size:12px}
.cards{display:flex;flex-wrap:wrap;gap:8px;padding:8px 14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:8px 12px;min-width:140px}
.card b{display:block;font-size:12px;color:var(--sub);font-weight:normal}
.badge{display:inline-block;padding:2px 8px;border-radius:6px;color:#fff;font-weight:bold}
.bar{display:flex;flex-wrap:wrap;gap:8px;padding:6px 14px}
select,input{font:inherit;padding:6px 8px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg)}
.wrap{overflow-x:auto;margin:6px 0;border-top:1px solid var(--line);border-bottom:1px solid var(--line)}
table{border-collapse:collapse;width:max-content;min-width:100%}
th{background:var(--head);color:var(--headfg);font-weight:bold;padding:6px 8px;white-space:nowrap;position:sticky;top:0}
td{padding:6px 8px;border-top:1px solid var(--line);white-space:nowrap;text-align:center}
td.l{text-align:left}
th:first-child,td:first-child{position:sticky;left:0;background:var(--bg);z-index:1}
th:first-child{background:var(--head);z-index:2}
td:first-child a{font-weight:bold;color:var(--info);text-decoration:none}
.ok{color:var(--ok);font-weight:bold}.ng{color:var(--ng);font-weight:bold}.warn{color:var(--warn);font-weight:bold}.info{color:var(--info);font-weight:bold}.mute{color:var(--sub)}
.notes{padding:10px 14px 24px;color:var(--sub);font-size:12px;line-height:1.7}
.notes p{margin:4px 0}
</style>
</head>
<body>
<header>
<h1>全市場 CAN SLIM</h1>
<div class="sub" id="upd"></div>
</header>
<div class="cards" id="cards"></div>
<div class="bar">
<select id="fil"></select>
<input id="q" type="search" placeholder="銘柄・社名で検索">
<span class="sub" id="cnt" style="align-self:center"></span>
</div>
<div class="wrap"><table id="tbl"><thead></thead><tbody></tbody></table></div>
<div class="notes" id="notes"></div>
<script>
const DATA = __DATA__;
const OK = new Set(["◎ 買い可（指値）"]);
const clsOf = (t) => t === "○" ? "ok" : (t === "×" ? "ng" : "mute");
const stClass = (s) => (s === "ブレイク直前" || s === "ブレイク（出来高OK）") ? "ok" : (s === "ブレイク（出来高不足）" ? "warn" : (s === "上がりすぎ" ? "ng" : "mute"));
const ovClass = (s) => s.startsWith("◎") ? "ok" : (s.startsWith("△") || s.startsWith("候補") ? "warn" : (s.startsWith("追わない") ? "ng" : (s.startsWith("○") || s === "監視" ? "info" : "mute")));
const fmt = (v, d) => (v === null || v === undefined) ? "-" : Number(v).toLocaleString("en-US", {minimumFractionDigits: d, maximumFractionDigits: d});
const pct = (v, d, sign) => (v === null || v === undefined) ? "-" : ((sign && v > 0 ? "+" : "") + (v * 100).toFixed(d) + "%");
const cols = [
  ["銘柄", r => r.t, "link"], ["社名", r => r.name || "-", "l"], ["現在値", r => fmt(r.px, 2)],
  ["C", r => r.C, "mk"], ["A", r => r.A, "mk"], ["N", r => r.N, "mk"], ["S", r => r.S, "mk"], ["L", r => r.L, "mk"],
  ["I(参考)", r => r.I, "mk"], ["M", r => r.M, "mk"], ["スコア(6点満点)", r => String(r.score)], ["RS順位", r => fmt(r.rs, 0)],
  ["状態", r => r.status, "st"], ["ブレイク水準(60日高値)", r => fmt(r.pivot, 2)], ["水準まで", r => pct(r.to_pivot, 1, true)],
  ["買い指値", r => fmt(r.entry, 2)], ["追いかけ上限", r => fmt(r.chase, 2)], ["損切り(水平サポート)", r => fmt(r.stop, 2)],
  ["損切り幅", r => pct(r.loss, 1, false)], ["株数の目安(損失$" + DATA.risk_usd + ")", r => fmt(r.shares, 0)],
  ["総合", r => r.overall, "ov"],
  ["四半期EPS前年比", r => typeof r.cg === "string" ? r.cg : pct(r.cg, 0, true)],
  ["年間EPS成長(年率)", r => typeof r.ag === "string" ? r.ag : pct(r.ag, 0, true)],
  ["売上前年比(参考)", r => pct(r.sg, 0, true)], ["機関投資家保有率", r => pct(r.inst, 0, false)], ["52週高値比", r => pct(r.near, 0, false)]
];
const thead = document.querySelector("#tbl thead"), tbody = document.querySelector("#tbl tbody");
const tr = document.createElement("tr");
cols.forEach(c => { const th = document.createElement("th"); th.textContent = c[0]; tr.appendChild(th); });
thead.appendChild(tr);

document.getElementById("upd").textContent = "更新: " + DATA.updated + "（株価の最終日 " + DATA.last_date + "）";
const cards = document.getElementById("cards");
function addCard(label, node) { const d = document.createElement("div"); d.className = "card"; const b = document.createElement("b"); b.textContent = label; d.appendChild(b); d.appendChild(node); cards.appendChild(d); }
const m = document.createElement("span"); m.className = "badge"; m.style.background = DATA.m_ok ? "#00712d" : "#757575"; m.textContent = DATA.m_text;
addCard("M（市場の方向）", m);
const nx = document.createElement("span"); nx.textContent = "NASDAQ100 " + fmt(DATA.n_close, 0) + " / 買いライン " + fmt(DATA.n_up, 0) + " / 売りライン " + fmt(DATA.n_lo, 0); addCard("NASDAQ100（SMA200±3.5%）", nx);
const vx = document.createElement("span"); vx.textContent = DATA.vix_now === null ? "-" : "VIX " + DATA.vix_now.toFixed(1) + "（5日前比 " + (DATA.vix_chg >= 0 ? "+" : "") + DATA.vix_chg.toFixed(1) + "）"; addCard("市場の心理", vx);
const pl = document.createElement("span"); pl.textContent = DATA.pool_n + "銘柄 → " + DATA.n_pass + "銘柄を判定"; addCard("足切り", pl);

const fil = document.getElementById("fil"), q = document.getElementById("q"), cnt = document.getElementById("cnt");
const counts = {}; DATA.rows.forEach(r => counts[r.overall] = (counts[r.overall] || 0) + 1);
const o0 = document.createElement("option"); o0.value = ""; o0.textContent = "総合: すべて（" + DATA.rows.length + "）"; fil.appendChild(o0);
DATA.order.forEach(k => { if (counts[k]) { const o = document.createElement("option"); o.value = k; o.textContent = k + "（" + counts[k] + "）"; fil.appendChild(o); } });
if (counts["◎ 買い可（指値）"]) fil.value = "◎ 買い可（指値）";

function render() {
  tbody.textContent = "";
  const f = fil.value, s = q.value.trim().toLowerCase();
  let n = 0;
  DATA.rows.forEach(r => {
    if (f && r.overall !== f) return;
    if (s && !(r.t.toLowerCase().includes(s) || (r.name || "").toLowerCase().includes(s))) return;
    n++;
    const row = document.createElement("tr");
    cols.forEach(c => {
      const td = document.createElement("td"), v = c[1](r), kind = c[2];
      if (kind === "link") { const a = document.createElement("a"); a.textContent = v; a.href = "https://finance.yahoo.com/quote/" + encodeURIComponent(v); a.target = "_blank"; a.rel = "noopener"; td.appendChild(a); }
      else { td.textContent = v; if (kind === "l") td.className = "l"; if (kind === "mk") td.className = clsOf(v); if (kind === "st") td.className = stClass(v); if (kind === "ov") td.className = ovClass(v); }
      row.appendChild(td);
    });
    tbody.appendChild(row);
  });
  cnt.textContent = n + "件";
}
fil.addEventListener("change", render); q.addEventListener("input", render); render();

const notes = document.getElementById("notes");
DATA.notes.forEach(t => { const p = document.createElement("p"); p.textContent = t; notes.appendChild(p); });
</script>
</body>
</html>
"""


def main():
    res = ca.run_screen([])
    if res is None or not res["rows"]:
        print("結果が作れなかったため、ページは更新しません。")
        sys.exit(1)
    jst = datetime.timezone(datetime.timedelta(hours=9))
    notes = [
        "しくみ: CAN SLIMの基本は「ブレイク買い」（ベースの上限を出来高を伴って抜けた所で買う）です。追いかけ上限（水準の+5%）を超えたら買わず、水準まで押してきたら指値で拾います。",
        f"◎ 買い可（指値）: C・A・N・S・Lがすべて○（Lは RS{ca.RS_PCT}以上）、市場（M）が上昇、ブレイク直前またはブレイク直後（出来高OK）。損切りは買い指値から-{ca.MAX_STOP * 100:.0f}%以内に収めてあります。",
        f"足切り: 米国の全上場銘柄から、株価{ca.MIN_PRICE:.0f}ドル以上・50日平均の売買代金{ca.MIN_DOLLAR_VOL / 1e6:.0f}百万ドル以上・52週高値の{ca.S1_NEAR * 100:.0f}%以上・RS{ca.RS_PCT}以上でNASDAQ100より強い銘柄を選び、決算（C・A）を取得して判定します。",
        f"ブレイク水準はブレイク日より前の{ca.BASE_DAYS}営業日の高値（ブレイク後も動かさず、水準から+{ca.CHASE_MAX * 100:.0f}%を超えて離れたら次のベースの水準に切り替え、ブレイク前は今日を除く直前の高値）、買い指値は水準の+{ca.ENTRY_OFFSET * 100:.1f}%、損切りは直近{ca.SWING_DAYS}営業日の安値のすぐ下（水平サポート。買い指値から-{ca.MAX_STOP * 100:.0f}%を超えて遠い場合は-{ca.MAX_STOP * 100:.0f}%）です。移動平均線は使っていません。",
        "I（機関投資家）は保有率が" + f"{ca.I_MIN * 100:.0f}〜{ca.I_MAX * 100:.0f}%のとき○の参考表示で、判定には使いません（増減は無料データでは分かりません）。「?」は決算データを取得できなかった項目です。",
        "データはYahoo FinanceとSECの無料データで、誤りや欠けがありえます。売買の推奨ではありません。発注前に必ずチャートで確認してください。",
    ]
    data = {
        "updated": datetime.datetime.now(jst).strftime("%Y/%m/%d %H:%M JST"),
        "last_date": res["last_date"], "m_ok": res["m_ok"], "m_text": res["m_text"],
        "n_close": clean(res["n_close"]), "n_up": clean(res["n_up"]), "n_lo": clean(res["n_lo"]),
        "vix_now": clean(res["vix_now"]), "vix_chg": clean(res["vix_chg"]),
        "pool_n": res["pool_n"], "n_pass": res["n_pass"], "risk_usd": ca.RISK_USD,
        "order": list(ca.ORDER.keys()), "rows": build_rows(res["rows"]), "notes": notes,
    }
    os.makedirs(OUT_DIR, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    with open(os.path.join(OUT_DIR, "index.html"), "w", encoding="utf-8") as f:
        f.write(PAGE.replace("__DATA__", payload))
    counts = {}
    for r in res["rows"]:
        counts[r["j"]["overall"]] = counts.get(r["j"]["overall"], 0) + 1
    print(f"docs/index.html を作りました。（{res['secs']:.0f}秒）　内訳: {counts}")


if __name__ == "__main__":
    main()
