"""The review page and the report. Both are plain local HTML files."""
import html, json
from collections import Counter
from gemini import jpeg

CSS = """:root{color-scheme:light dark}body{font:17px/1.5 system-ui,sans-serif;max-width:60rem;margin:auto;padding:1rem}
.card{border:1px solid #888;border-radius:8px;padding:1rem;margin:1.2rem 0}.card.done{border:3px solid #18794e}.card.todo:not(.done){border:3px dashed #b54708}.card{scroll-margin-top:9rem}
img{max-width:100%;max-height:26rem;background:#fff}textarea{width:100%;box-sizing:border-box;font:inherit;min-height:5rem}
button{font:inherit;padding:.5rem 1rem}header.bar{position:sticky;top:0;background:Canvas;padding:.6rem 0;border-bottom:1px solid #888;z-index:1}
label{margin-right:1.5rem}.warn{font-weight:bold}code{overflow-wrap:anywhere}h2{font-size:1.2rem;margin:.2rem 0}
.slide{position:relative;container-type:inline-size;width:100%;max-width:44rem;overflow:hidden;border:1px solid #888}
.slide>*{position:absolute;box-sizing:border-box;display:flex;flex-direction:column}.slide img{width:100%;height:100%;max-height:none;background:none}
.slide p{margin:0;line-height:1.15;white-space:pre-wrap}
table{border-collapse:collapse}td,th{border:1px solid #888;padding:.3rem .7rem;text-align:left}"""

JS = """const D=JSON.parse(document.getElementById('data').textContent),K='acc-review-'+D.id,S=JSON.parse(localStorage.getItem(K)||'{}');
const L=document.getElementById('list');function el(t,p,x){const e=document.createElement(t);Object.assign(e,p||{});(x||[]).forEach(c=>e.append(c));return e}
function count(){const n=D.items.filter(i=>(S[i.key]||{}).ok).length;document.getElementById('count').textContent=n+' of '+D.items.length+' approved'}
function keep(){localStorage.setItem(K,JSON.stringify(S));count()}
const B=[];function sketch(k){const b=el('div',{className:'slide'});b.style.aspectRatio=k.ratio;b.style.background=k.back;b.setAttribute('role','img');b.setAttribute('aria-label','Simplified preview of the slide');
k.shapes.forEach(s=>{const d=el('div');Object.assign(d.style,{left:s.x+'%',top:s.y+'%',width:s.w+'%',height:s.h+'%'});
if(s.img)d.append(el('img',{src:'data:image/jpeg;base64,'+s.img,alt:''}));else if(s.kind=='cxnSp')d.style.outline='1px solid #888';
else if(s.kind!='sp'){d.style.border='1px dashed #888';d.style.color='#555';d.style.fontSize='2cqw';d.textContent=s.label||'Picture (no preview)'}
else{d.style.background=s.fill||'none';if(s.line)d.style.border='1px solid #888';d.style.padding='.5cqw 1cqw';d.style.justifyContent={ctr:'center',b:'flex-end'}[s.anchor]||'flex-start';
s.paras.forEach(p=>{const t=el('p',{textContent:p.text?(p.bullet?'\u2022 ':'')+p.text:'\u00a0'});Object.assign(t.style,{color:p.color,fontSize:p.size+'cqw',fontWeight:p.bold?'bold':'normal',textAlign:{ctr:'center',r:'right'}[p.align]||'left'});d.append(t)})}
b.append(d)});return b}
D.items.forEach((i,n)=>{const s=S[i.key]||(S[i.key]={alt:i.alt,dec:i.decorative,ok:false}),isT=i.what=='title';
if(!s.ok&&!s.dec&&!s.alt.trim()){s.alt=i.alt;s.dec=i.decorative}
const ta=el('textarea',{id:'t'+n,value:s.alt}),dec=el('input',{type:'checkbox',checked:s.dec}),ok=el('input',{type:'checkbox',checked:s.ok}),msg=el('span',{});msg.setAttribute('role','status');
const card=el('section',{className:'card'+(s.ok?' done':'')});
function edit(){s.bulk=false;s.alt=ta.value;s.dec=dec.checked;s.ok=ok.checked=false;card.className='card';msg.textContent='';keep()}
ta.oninput=edit;dec.onchange=edit;ok.onchange=()=>{if(ok.checked&&!s.dec&&!ta.value.trim()){ok.checked=false;msg.textContent=isT?'Type a title first.':'Type a description or mark it decorative first.';return}
s.bulk=false;s.alt=ta.value;s.ok=ok.checked;card.className='card'+(s.ok?' done':'');msg.textContent='';keep()};
card.append(el('h2',{textContent:(n+1)+'. '+(isT?'Slide needs a title':'Describe this '+i.what)}),el('p',{textContent:'Used in: '+i.where.join('; ')}));
if(i.img)card.append(el('img',{src:'data:image/jpeg;base64,'+i.img,alt:i.alt||'Not described yet'}));else if(i.sketch)card.append(sketch(i.sketch),el('p',{textContent:'Simplified preview. '+(isT?'If the title is already on the slide, use the same words and that text becomes the title.':'Some drawings may be missing, so open the slide in PowerPoint to see it properly.')}));
else card.append(el('p',{className:'warn',textContent:"No preview. Open the slide in PowerPoint to see it."}));
card.append(el('details',{open:isT},[el('summary',{textContent:'Slide text'}),el('p',{textContent:(i.title?i.title+' | ':'')+i.text})]));
if(i.note)card.append(el('p',{className:i.unsure?'warn':'',textContent:i.note}));
card.append(el('label',{htmlFor:'t'+n,textContent:isT?'Slide title':'Description'}),ta);
if(!isT)card.append(el('label',{},[dec,' Decorative (adds no information)']));card.append(el('label',{},[ok,' Approve']),msg);L.append(card);
B.push(on=>{if(on){if(s.ok)return 0;if(!s.dec&&(i.unsure||!s.alt.trim())){msg.textContent='Not approved: this one needs a person to check it.';card.classList.add('todo');return 0}s.ok=s.bulk=true}else{if(!s.bulk)return 0;s.ok=s.bulk=false}
ok.checked=s.ok;card.className='card'+(s.ok?' done':'');msg.textContent='';return 1})});count();
const say=t=>document.getElementById('bulkmsg').textContent=t,undo=document.getElementById('undo');
document.getElementById('all').onclick=()=>{const n=B.reduce((a,f)=>a+f(true),0);keep();const left=D.items.filter(i=>!S[i.key].ok).length;undo.hidden=!D.items.some(i=>S[i.key].bulk);
say('Approved '+n+'. '+(left?left+' still need a person: ':'Nothing left to check.'));if(left){const c=document.querySelector('.card:not(.done)');c.id='next';document.getElementById('bulkmsg').append(el('a',{href:'#next',textContent:'go to the first one'}))}};
undo.onclick=()=>{const n=B.reduce((a,f)=>a+f(false),0);keep();undo.hidden=true;say('Took back '+n+' approvals.')};undo.hidden=!D.items.some(i=>S[i.key].bulk);
document.getElementById('save').onclick=()=>{const o={};D.items.forEach(i=>{const s=S[i.key];if(s.ok)o[i.key]={alt:s.dec?'':s.alt.trim(),decorative:s.dec,bulk:!!s.bulk}});
if(!Object.keys(o).length){document.getElementById('count').textContent='Nothing saved yet: tick the Approve box under each item first, then press Save answers.';return}
const a=el('a',{href:URL.createObjectURL(new Blob([JSON.stringify({acc_answers:1,review:D.id,answers:o},null,1)],{type:'application/json'})),download:'alt_text_answers.json'});document.body.append(a);a.click();a.remove()};"""


def page(title, body):
    return (f"<!DOCTYPE html><html lang=en><head><meta charset=utf-8><meta name=viewport content='width=device-width'>"
            f"<title>{html.escape(title)}</title><style>{CSS}</style></head><body>{body}</body></html>")


def review(path, groups, library, run_id, command):
    items = []
    for key, its in groups.items():
        it, lib = its[0], library.get(key, {})
        note = ""
        if lib.get("status") == "draft":
            note = "Drafted by AI. Compare it with the picture before approving."
            if lib.get("decorative"):
                note = "The AI thinks this adds no information, but it is sometimes wrong. If you agree, tick Decorative. If not, describe it."
            elif lib.get("unsure"):
                note = "The AI wasn't sure about this one. Check it carefully. " + note
        elif it["suggestion"]:
            note = "Suggested from text already in the deck. Check it before approving."
        sketch = it.get("sketch")
        if sketch:
            sketch = dict(sketch, shapes=[{**{k: v for k, v in x.items() if k != "image"},
                                           "img": jpeg(x["image"], 500) if x.get("image") else ""} for x in sketch["shapes"]])
        items.append(dict(key=key, sketch=sketch, what=it["what"], img=jpeg(it["image"], 900) if it["image"] else "",
                          where=[f"{x['deck']}, slide {x['slide']}" for x in its], title=it["title"], text=it["text"],
                          alt=lib.get("alt") or it["suggestion"], decorative=False,
                          note=note, unsure=bool(lib.get("unsure") or lib.get("decorative"))))
    data = json.dumps(dict(id=run_id, items=items)).replace("<", "\\u003c")
    path.write_text(page("Review descriptions", f"""<h1>Review descriptions</h1>
<p>Check each one, fix it if needed, then tick Approve. Your work is remembered in this browser. When you finish (or want to stop), press Save answers, then run:</p>
<p><code>{html.escape(command)}</code></p>
<header class=bar><button id=all>&#10003; Approve all</button> <button id=undo hidden>Undo approve all</button> <button id=save>Save answers</button> <span id=count role=status></span>
<div id=bulkmsg role=status></div></header>
<p>Approve all skips blank items and any the AI wasn't sure about. AI descriptions can be wrong, so at least check diagrams, formulas and circuits.</p>
<main id=list></main><script type="application/json" id=data>{data}</script><script>{JS}</script>"""), encoding="utf-8")


def report(path, decks, skipped, problem):
    e = html.escape
    rows, parts = "", ""
    for d in decks:
        left = len(d["todo"]) + len(d["items"])
        rows += (f"<tr><td>{e(d['name'])}<td>{d['slides']}<td>{len(d['fixed'])}<td>{len(d['items'])}<td>{len(d['todo'])}"
                 f"<td>{'Needs a person' if left else 'Nothing left that this tool can find'}</tr>")
        counts = Counter((i["slide"], i["what"]) for i in d["items"])
        waiting = [(n, "Slide needs a title" if w == "title" else f"{c} {w}{'s' * (c > 1)} waiting for an approved description")
                   for (n, w), c in counts.items()]
        def ul(xs):
            return "<ul>" + "".join(f"<li>{'Slide %d: ' % n if n else ''}{e(m)}</li>" for n, m in sorted(xs, key=lambda x: x[0])) + "</ul>" if xs else "<p>None.</p>"
        parts += (f"<h2>{e(d['name'])}</h2><h3>Still needs a person</h3>{ul(d['todo'] + waiting)}"
                  f"<details><summary>What was fixed ({len(d['fixed'])})</summary>{ul(d['fixed'])}</details>")
    if skipped:
        parts += "<h2>Skipped files</h2><ul>" + "".join(f"<li>{e(n)}: {e(w)}</li>" for n, w in skipped) + "</ul>"
    path.write_text(page("Accessibility report", f"""<h1>Accessibility report</h1>
{f'<p class=warn>{e(problem)}</p>' if problem else ''}
<p>This tool can't confirm that a deck is fully accessible. Before sharing an ACC_ file, open it in PowerPoint and use Review &gt; Check Accessibility.</p>
<table><tr><th>Deck<th>Slides<th>Fixes made<th>Waiting for review<th>Other things to check<th>Status</tr>{rows}</table>{parts}"""), encoding="utf-8")
