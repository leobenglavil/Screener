"""Turns the latest shortlist into a phone-friendly web page (site/index.html)."""
import json
from pathlib import Path
import pandas as pd

latest = max(Path("results").glob("shortlist_*.xlsx"), key=lambda p: p.stat().st_mtime)
short = pd.read_excel(latest, sheet_name="Shortlist")
every = pd.read_excel(latest, sheet_name="All_Stocks")
rows = json.loads(short.to_json(orient="records", date_format="iso"))
info = {"date": str(pd.to_datetime(every["Latest date"]).max().date()), "scanned": len(every)}

PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="apple-mobile-web-app-capable" content="yes">
<title>Volume Screener</title><style>
:root{color-scheme:light dark;--bg:#f3f5f8;--card:#fff;--text:#17202a;--dim:#667}
@media(prefers-color-scheme:dark){:root{--bg:#10141a;--card:#1b222c;--text:#eef;--dim:#9ab}}
body{margin:0;padding:12px;font:15px system-ui,sans-serif;background:var(--bg);color:var(--text)}
input,select{font:inherit;padding:10px;width:100%;box-sizing:border-box;margin-bottom:8px}
.c{background:var(--card);border-radius:10px;padding:12px;margin-bottom:8px}
.t{display:flex;justify-content:space-between;font-weight:700}.d{color:var(--dim);margin-top:4px}
a{color:inherit}</style></head><body>
<h2>Volume Screener</h2><p class="d" id="info"></p>
<input id="q" placeholder="Search symbol">
<select id="s"><option value="Spike day ratio">Sort: volume ratio</option>
<option value="Spike day price change %">Sort: spike day price change</option>
<option value="Avg volume">Sort: average volume</option></select>
<div id="list"></div><script>
const rows=__ROWS__, info=__INFO__;
const $=id=>document.getElementById(id);
function show(){
 const q=$("q").value.toUpperCase(), k=$("s").value;
 const found=rows.filter(r=>String(r.Symbol).includes(q)).sort((a,b)=>b[k]-a[k]);
 $("info").textContent=`Data up to ${info.date} · ${found.length} shortlisted of ${info.scanned}`;
 $("list").innerHTML=found.map(r=>`<div class="c"><div class="t">
 <a href="https://www.tradingview.com/chart/?symbol=NSE:${encodeURIComponent(String(r.Symbol).replace(/[&-]/g,"_"))}" target="_blank">${String(r.Symbol).replace(/&/g,"&amp;")}${r["New since last run"]?" 🆕":""}</a>
 <span>${r["Spike day ratio"]}x</span></div>
 <div class="d">Close ₹${r.Close} · spike day +${Number(r["Spike day price change %"]).toFixed(1)}%</div>
 <div class="d">Spike ${String(r["Last spike date"]).slice(0,10)} · since then ${r["Price change since spike %"].toFixed(1)}%</div>
 <div class="d">Avg volume ${Number(r["Avg volume"]).toLocaleString("en-IN")} · above 50-day avg: ${r["Above 50-day average?"]}</div></div>`).join("")||"<p>No matches.</p>";
}
$("q").oninput=$("s").onchange=show; show();
</script></body></html>"""

Path("site").mkdir(exist_ok=True)
Path("site/index.html").write_text(
    PAGE.replace("__ROWS__", json.dumps(rows).replace("<", "\\u003c")).replace("__INFO__", json.dumps(info)),
    encoding="utf-8")
print("Page created: site/index.html")
