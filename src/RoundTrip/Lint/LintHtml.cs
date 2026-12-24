using System.Net;
using System.Text;

static class LintHtml
{
    public static string Render(LintReport report)
    {
        static string H(string text)=>WebUtility.HtmlEncode(text);
        var html=new StringBuilder("""
<!doctype html>
<html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Word source review</title>
<style>
*{box-sizing:border-box}body{font:16px/1.55 system-ui;color:#183345;background:#f3f6f7;margin:0}
main{margin:auto;max-width:950px;padding:36px 20px}h1{font-size:clamp(24px,4vw,38px);margin:.2em 0}
header{border-top:5px solid #17665e;padding:20px 0}small{color:#45606d;letter-spacing:.06em}
table{width:100%;border-collapse:collapse;background:white;margin-bottom:20px}
th,td{padding:6px 10px;text-align:left;border-bottom:1px solid #dbe4e7}
td:nth-child(3),th:nth-child(3){text-align:right;font-variant-numeric:tabular-nums}
caption{text-align:left;font-weight:650;padding:6px 0}
td button{color:#17665e;padding:2px 6px;font-weight:600}
@media(max-width:550px){th,td{padding:4px;font-size:14px}td:last-child{overflow-wrap:anywhere}}
nav{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:24px}
button,input{padding:10px 15px;border:1px solid #aabcc4;border-radius:6px;background:white;font:inherit}
input{flex:1;min-width:150px}button{cursor:pointer}button[aria-pressed=true]{background:#183345;color:white}
details{background:white;margin:14px 0;border-radius:9px;border:1px solid #dbe4e7}
summary{padding:18px;font-weight:650;cursor:pointer}article{padding:17px 22px;border-top:1px solid #e2e9eb}
article details{border:0;margin:0 0 8px}
article summary{padding:4px 0}article summary:hover{text-decoration:underline}
article details div{padding:8px 14px;background:#f3f6f7;border-radius:6px}
b{color:#23627b}.Error b{color:#a42133}.Warning b{color:#895006}
blockquote{border-left:3px solid #c8d7dd;padding-left:14px;margin:10px 0;color:#455969}
p{margin:7px 0}h1,article,summary{overflow-wrap:anywhere}strong{color:#166056}
@media print{nav{display:none}article{break-inside:avoid}body{background:white}}
#inventory div{overflow:auto;padding:0 14px}
#inventory input{width:100%}
#inventory td{vertical-align:top;overflow-wrap:anywhere;min-width:95px}
#inventory td details{margin:0;border:0}
#inventory td summary{padding:0}
#inventory li{min-width:150px}
</style>
<main><header><small>ROUNDTRIP / WORD SOURCE REVIEW</small>
""");
        html.Append($"<h1>{H(report.Document)}</h1><p>{H(report.Summary)}</p><p>{H(report.LayoutSummary)}</p></header>");
        html.Append($"<p>{H(report.Statistics.Summary)}</p>");
        if(report.TableInventory.Count>0)
        {
            html.Append($"<section id='inventory'><details><summary>Table inventory ({report.TableInventory.Count})</summary><div>");
            html.Append("<p>Stored captions may be out of date. Heading numbers are inferred. Expand a merge count for grid coordinates.</p>");
            html.Append("<input id='lookup' type='search' aria-label='Search table inventory' placeholder='Find a caption, heading or location'>");
            html.Append("<table><thead><tr><th>Stored caption</th><th>Section and location</th><th>Images</th><th>Merged regions</th></tr></thead><tbody>");
            foreach(var t in report.TableInventory)
            {
                html.Append($"<tr><td>{H(t.Name)}</td><td>{H(t.Section)}<br><small>{H(t.Location)}</small></td><td>{t.Images}</td><td>");
                if(t.MergedRegions.Count==0) html.Append("0");
                else
                {
                    html.Append($"<details><summary>{t.MergedRegions.Count} · {t.Spans}</summary><ol>");
                    foreach(var m in t.MergedRegions)
                        html.Append($"<li>{m.Type} · row {m.Row}, column {m.Column} · height {m.Rows} × {m.Span}</li>");
                    html.Append("</ol></details>");
                }
                html.Append("</td></tr>");
            }
            html.Append("</tbody></table></div></details></section>");
        }
        if(report.Findings.Count > 0)
        {
            html.Append("<table><caption>Findings by code · Entire document</caption><thead><tr><th>Severity</th><th>Code</th><th>Count</th><th>Finding</th></tr></thead><tbody>");
            foreach(var row in report.CountsByCode)
                html.Append($"<tr class='{row.Severity}'><td><b>{row.Severity}</b></td><td><button data-level='{row.Severity}' aria-label='Show {row.Severity} {row.Code}'>{row.Code}</button></td><td>{row.Count}</td><td>{H(row.Title)}</td></tr>");
            html.Append("</tbody></table><p>Select a code to show matching findings. Select All to clear filters.</p>");
        }
        html.Append("<nav aria-label='Filter findings'>");
        foreach(var label in new[]{"All","Error","Warning","Info"})
            html.Append($"<button aria-pressed='{(label=="All"?"true":"false")}'>{label}</button>");
        html.Append("<input type='search' aria-label='Search findings' placeholder='Search sections, codes or text'></nav>");
        html.Append("<p>Section numbers are inferred. Use the heading titles and excerpts to locate the text in Word. Select a finding title for help.</p>");
        foreach(var group in report.Findings.GroupBy(f=>f.Section))
        {
            html.Append($"<details open><summary>{H(group.Key)}</summary>");
            foreach(var f in group)
            {
                html.Append($"<article class='{f.Severity}' data-code='{f.Code}'><details><summary>{H(f.Title)} <b>{f.Severity} · {f.Code}</b></summary>");
                html.Append($"<div><p>{H(f.Rule.Explanation)}</p><p><strong>What to do</strong> — {H(f.Rule.Action)}</p>");
                html.Append($"<p><strong>Conversion</strong> — {H(f.Rule.Impact)}</p></div></details><strong>{H(f.Location)}</strong>");
                if(f.Excerpt!="") html.Append($"<blockquote>{H(f.Excerpt)}</blockquote>");
                html.Append($"<p>{H(f.Guidance())}</p><p>{H(f.Issue)}</p><p><strong>Next step</strong> &nbsp;{H(f.Fix)}</p></article>");
            }
            html.Append("</details>");
        }
        return html.Append("""
<p id="count" role="status"></p>
<script>
const buttons=document.querySelectorAll('nav button'), search=document.querySelector('nav input');
const lookup=document.getElementById('lookup');
if(lookup)lookup.oninput=()=>{
 const normalize=s=>s.toLowerCase().replace(/[‐‑–]/g,'-').replace(/\s+/g,' ').trim();
 const term=normalize(lookup.value);
 for(const row of document.querySelectorAll('#inventory tbody tr'))
  row.hidden=!normalize(row.textContent).includes(term);
};
function filter(){
 const level=document.querySelector('[aria-pressed=true]').textContent;
 const term=search.value.trim().toLowerCase();
 const exact=/^docx[0-9]{3}$/.test(term);
 let count=0;
 for(const group of document.querySelectorAll('main > details')){
  let shown=0;
  for(const row of group.querySelectorAll('article')){
   row.hidden=(level!=='All' && level!==row.className) ||
    (exact ? row.dataset.code.toLowerCase()!==term :
     !!term && !(group.querySelector('summary').textContent+' '+row.textContent).toLowerCase().includes(term));
   if(!row.hidden)shown++;
  }
  group.hidden=!shown;
  if(shown && search.value.trim())group.open=true;
  count+=shown;
 }
 document.getElementById('count').textContent=count+(count===1?' finding shown':' findings shown');
}
for(const button of buttons)button.onclick=()=>{
 if(button.textContent==='All')search.value='';
 for(const b of buttons)b.setAttribute('aria-pressed',String(b===button));
 filter();
};
for(const code of document.querySelectorAll('button[data-level]'))code.onclick=()=>{
 search.value=code.textContent;
 for(const b of buttons)b.setAttribute('aria-pressed',String(b.textContent===code.dataset.level));
 filter();
 search.focus();
};
search.oninput=filter;filter();
</script></main></html>
""").ToString();
    }
}
