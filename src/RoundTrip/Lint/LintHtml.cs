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
</style>
<main><header><small>ROUNDTRIP / WORD SOURCE REVIEW</small>
""");
        html.Append($"<h1>{H(report.Document)}</h1><p>{H(report.Summary)}</p></header>");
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
                html.Append($"<article class='{f.Severity}'><details><summary>{H(f.Title)} <b>{f.Severity} · {f.Code}</b></summary>");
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
const buttons=document.querySelectorAll('button'), search=document.querySelector('input');
function filter(){
 const level=document.querySelector('[aria-pressed=true]').textContent;
 let count=0;
 for(const group of document.querySelectorAll('main > details')){
  let shown=0;
  for(const row of group.querySelectorAll('article')){
   const text=group.querySelector('summary').textContent+' '+row.textContent;
   row.hidden=(level!=='All' && level!==row.className)||!text.toLowerCase().includes(search.value.toLowerCase());
   if(!row.hidden)shown++;
  }
  group.hidden=!shown;
  if(shown && search.value.trim())group.open=true;
  count+=shown;
 }
 document.getElementById('count').textContent=count+(count===1?' finding shown':' findings shown');
}
for(const button of buttons)button.onclick=()=>{
 for(const b of buttons)b.setAttribute('aria-pressed',String(b===button));
 filter();
};
search.oninput=filter;filter();
</script></main></html>
""").ToString();
    }
}
