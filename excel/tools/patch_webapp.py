# -*- coding: utf-8 -*-
"""Inject the S/U/N/A audit checklists (LCP, LIP, SIM Checker, SIM Instructor, Ground School,
Simulator Service) into the offline web app (index.html). Data comes from build_checklists.py so the
Excel files and the web app stay identical. Idempotent: re-running replaces the injected block."""
import json, os, re, sys, time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_checklists as B  # noqa: E402

ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))
IDX = os.path.join(ROOT, "index.html")
SW = os.path.join(ROOT, "sw.js")

DEFS = [
    ("LCP", B.LCP, "Line Checker AUDIT Checklist (LCP)", [["FLTNO", "FLT NO."], ["AUDITEES", "AUDITEE (LCP)"]], [], []),
    ("LIP", B.LIP, "Line Instructor AUDIT Checklist (LIP)", [["FLTNO", "FLT NO."], ["AUDITEES", "AUDITEE (LIP)"]], [], []),
    ("SCP", B.SIM, "SIM Checker AUDIT Checklist", [["PLACE", "PLACE"], ["AUDITEES", "AUDITEE (SIM LCP)"]], [["PLACE", "PLACE"]], ["FLTNO", "ROUTE"]),
    ("SIP", B.SIMI, "SIM Instructor AUDIT Checklist", [["PLACE", "PLACE"], ["AUDITEES", "AUDITEE (SIM LIP)"]], [["PLACE", "PLACE"]], ["FLTNO", "ROUTE"]),
    ("GS", B.GS, "Ground School AUDIT Checklist", [["PLACE", "PLACE"], ["SUBJECT", "SUBJECT"]], [["PLACE", "PLACE"], ["SUBJECT", "SUBJECT"]], ["FLTNO", "ROUTE"]),
    ("SVC", B.SVC, "Simulator Service AUDIT Checklist", [["ORG", "Organization"], ["AUDITEES", "AUDITEE"]], [["ORG", "Organization"]], ["FLTNO", "ROUTE"]),
]


def data():
    out = {}
    for key, cfg, name, cover, extra, hide in DEFS:
        out[key] = dict(
            name=name, title=cfg["title"].upper() if key in ("LCP", "LIP", "SCP", "SIP") else cfg["title"],
            code=cfg["code"], spi=bool(cfg.get("spi")), secComments=cfg.get("section_comments", True),
            cover=cover, extra=extra, hide=hide,
            sections=[dict(name=t, items=[list(it) for it in items]) for t, items in cfg["sections"]],
        )
    return out


JS = r"""
/*__SU_BEGIN__*/
/* ---------- S/U/N/A 체크리스트 (LCP·LIP·SIM Checker·SIM Instructor·Ground School·Simulator Service) ---------- */
const SU = __SU_DATA__;
Object.entries(SU).forEach(([k,t])=>{TPLS[k]={name:t.name,prefix:k}});
const SUOPT=[['S','Satisfactory'],['U','Unsatisfactory'],['N/A','Non-Applicable']];
const DEF_TPL={t_lsa:'TEM',t_lcp:'LCP',t_lip:'LIP',t_scp:'SCP',t_sip:'SIP',t_gs:'GS',t_esp:'SVC'};
function suOf(a){const t=tplOf(a);return t&&SU[t]?SU[t]:null}
function spiOf(a){return tplOf(a)==='TEM'?META.spi:META.spi.filter(x=>x.no!=='3.11')}
function suItems(s){return s.sections.flatMap((x,si)=>x.items.map(it=>({no:it[0],title:it[1],iref:it[2],eref:it[3],si})))}
function suTouched(a,no){return !!((a.s||{})[no]||((a.c||{})[no]||'').trim())}
function recCount(a){const s=suOf(a);return s?suItems(s).filter(it=>suTouched(a,it.no)).length:META.items.filter(x=>isTouched(x.id,a)).length}
function suTally(a,s,si){const its=si==null?suItems(s):suItems(s).filter(x=>x.si===si),o={n:its.length,S:0,U:0,NA:0};
  its.forEach(it=>{const v=(a.s||{})[it.no];if(v==='S')o.S++;else if(v==='U')o.U++;else if(v==='N/A')o.NA++});o.none=o.n-o.S-o.U-o.NA;return o}
function renderSU(v,a,si){
  const s=suOf(a),sec=s.sections[si];a.s=a.s||{};a.sc=a.sc||{};
  v.innerHTML=`<h2>${si+1}. ${esc(sec.name)}</h2><div class="legend"><span><b>S</b> Satisfactory</span><span><b>U</b> Unsatisfactory</span><span><b>N/A</b> Non-Applicable</span></div>
  <p class="hint">버튼을 한 번 누르면 선택, 다시 누르면 해제됩니다. 관찰 사실·근거는 Remarks에 적습니다.</p>`+
  sec.items.map(([no,title,ir,er])=>`<div class="card ${suTouched(a,no)?'touched':''}" data-su="${esc(no)}">
    <div class="ihead"><span class="ino">${esc(no)}</span><span class="ititle" style="white-space:pre-line">${esc(title)}</span></div>
    ${(ir||er)?`<div class="refl">${ir?`<span><b>Internal</b> ${esc(ir).replace(/\n/g,' · ')}</span>`:''}${er?`<span><b>External</b> ${esc(er).replace(/\n/g,' · ')}</span>`:''}</div>`:''}
    <div class="grp"><div class="seg"><span class="lbl">Result</span><div class="opts">${SUOPT.map(([c,l])=>`<button class="opt su-${c==='N/A'?'NA':c} ${a.s[no]===c?'on':''}" data-v="${c}">${c}<small>${l}</small></button>`).join('')}</div></div></div>
    <textarea data-c placeholder="Remarks / 관찰 사실 · 근거">${esc(a.c[no]||'')}</textarea></div>`).join('')+
  (s.secComments?`<div class="card"><div class="ititle">Any Comments or Recommended Practices</div><textarea data-sc rows="4">${esc(a.sc[si]||'')}</textarea></div>`:'');
  v.querySelectorAll('[data-su]').forEach(cd=>{const no=cd.dataset.su,mark=()=>cd.classList.toggle('touched',suTouched(a,no));
    cd.querySelectorAll('.opt').forEach(b=>b.onclick=()=>{a.s[no]=a.s[no]===b.dataset.v?'':b.dataset.v;
      cd.querySelectorAll('.opt').forEach(o=>o.classList.toggle('on',a.s[no]===o.dataset.v));mark();touch()});
    cd.querySelector('[data-c]').oninput=e=>{a.c[no]=e.target.value;mark();touch()}});
  const sc=v.querySelector('[data-sc]');if(sc)sc.oninput=e=>{a.sc[si]=e.target.value;touch()};
}
function renderSUSum(v,a){
  const s=suOf(a),T=suTally(a,s),us=suItems(s).filter(it=>(a.s||{})[it.no]==='U');
  v.innerHTML=`<h2>결과 요약</h2><p class="hint">체크리스트에 기록한 결과입니다. 마지막으로 <b>Word 저장</b>을 누르면 체크리스트 파일이 만들어집니다.</p>
  <div class="card refs"><table><thead><tr><th>Section</th><th>Items</th><th>S</th><th>U</th><th>N/A</th><th>미평가</th></tr></thead><tbody>
  ${s.sections.map((x,i)=>{const t=suTally(a,s,i);return `<tr><td colspan="1" style="width:auto;color:var(--ink)">${i+1}. ${esc(x.name)}</td><td>${t.n}</td><td>${t.S}</td><td style="color:var(--accent);font-weight:700">${t.U||''}</td><td>${t.NA}</td><td>${t.none}</td></tr>`}).join('')}
  <tr><td style="width:auto;font-weight:700;color:var(--ink)">TOTAL</td><td><b>${T.n}</b></td><td><b>${T.S}</b></td><td style="color:var(--accent)"><b>${T.U}</b></td><td><b>${T.NA}</b></td><td><b>${T.none}</b></td></tr></tbody></table></div>
  ${T.none?`<div class="note warn" style="margin-bottom:12px">아직 평가하지 않은 항목이 ${T.none}개 있습니다.</div>`:''}
  <h2 style="font-size:16px;margin-top:16px">Unsatisfactory (U) 항목</h2>
  <div class="card digest">${us.length?us.map(it=>`<div class="d"><b>${esc(it.no)}</b> ${esc(it.title)}${(a.c[it.no]||'').trim()?`<div style="color:#3b444b;white-space:pre-wrap">${esc(a.c[it.no])}</div>`:''}</div>`).join(''):'<div class="empty">U로 평가한 항목이 없습니다.</div>'}</div>
  ${s.spi?(()=>{const L=spiOf(a),r=L.filter(x=>a.spi[x.n]),low=r.filter(x=>+a.spi[x.n]<=2);
    return `<h2 style="font-size:16px;margin-top:16px">안전성과지표</h2><div class="card digest"><div class="d">평가 ${r.length} / ${L.length}건${r.length?' · 평균 Rating '+(r.reduce((p,x)=>p+ +a.spi[x.n],0)/r.length).toFixed(1):''}</div>
    ${low.map(x=>`<div class="d"><b>${esc(x.no)}</b> ${esc(x.desc)} — Rating ${esc(a.spi[x.n])}</div>`).join('')}</div>`})():''}`;
}
/* Word (docx) — S/U/N/A 체크리스트 */
const WF='<w:rFonts w:ascii="Noto Sans CJK KR" w:hAnsi="Noto Sans CJK KR" w:eastAsia="Noto Sans CJK KR"/>';
const WMAR='<w:tcMar><w:top w:w="60" w:type="dxa"/><w:start w:w="77" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:end w:w="77" w:type="dxa"/></w:tcMar>';
function wr(t,o){o=o||{};return `<w:r><w:rPr>${WF}${o.b?'<w:b/>':'<w:b w:val="0"/>'}<w:color w:val="${o.c||'292F36'}"/><w:sz w:val="${o.sz||16}"/></w:rPr><w:t xml:space="preserve">${xt(t)}</w:t></w:r>`}
function wp(runs,o){o=o||{};return `<w:p><w:pPr>${o.style?`<w:pStyle w:val="${o.style}"/>`:''}${o.keep?'<w:keepNext/>':''}${o.style?'':`<w:spacing w:after="${o.after||0}" w:before="${o.before||0}" w:line="252" w:lineRule="auto"/>`}${o.jc?`<w:jc w:val="${o.jc}"/>`:''}</w:pPr>${runs}</w:p>`}
function wc(w,content,o){o=o||{};return `<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="${w}"/>${o.span?`<w:gridSpan w:val="${o.span}"/>`:''}${o.vm?`<w:vMerge${o.vm==='r'?' w:val="restart"':''}/>`:''}${o.fill?`<w:shd w:val="clear" w:color="auto" w:fill="${o.fill}"/>`:''}<w:vAlign w:val="${o.va||'center'}"/>${WMAR}</w:tcPr>${content||wp('')}</w:tc>`}
function wtr(cells,o){o=o||{};return `<w:tr><w:trPr>${o.h?`<w:trHeight w:val="${o.h}" w:hRule="atLeast"/>`:''}<w:cantSplit/>${o.hdr?'<w:tblHeader/>':''}</w:trPr>${cells}</w:tr>`}
function wtbl(ws,rows){const b='w:val="single" w:sz="5" w:color="8B9399"';return `<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="${ws.reduce((p,x)=>p+x,0)}"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top ${b}/><w:left ${b}/><w:bottom ${b}/><w:right ${b}/><w:insideH ${b}/><w:insideV ${b}/></w:tblBorders></w:tblPr><w:tblGrid>${ws.map(w=>`<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`}
const HF='EAE8DF';
function hc(w,t,o){return wc(w,wp(wr(t,{b:1}),{jc:'center'}),Object.assign({fill:HF},o||{}))}
function gv(a,k){let v=(a.g[k]||'').trim();if(k==='DATE'&&(a.g.DATE2||'').trim()&&a.g.DATE2!==a.g.DATE)v=v+' ~ '+a.g.DATE2.trim();return v}
function buildSUDoc(a,s){
  const head=DOC.slice(0,DOC.indexOf('<w:body>')+8),sect=DOC.slice(DOC.lastIndexOf('<w:sectPr'));
  let b='';
  b+=wp(`<w:r><w:t xml:space="preserve">${xt(s.title)}</w:t></w:r>`,{style:'Title',jc:'center'});
  b+=wp(wr('Flight Operations Quality Assurance',{b:1,c:'1F3749',sz:20}),{jc:'center',after:120});
  b+=wp(wr('원본 양식: '+s.title+' Rev.1  (Date of Issue: 30 DEC 2025 / Date of Revision: 20 JUN 2026)  ·  '+s.code,{c:'67737A'}),{jc:'center',after:160});
  b+=wp(`<w:r><w:t>General / 심사 기본정보</w:t></w:r>`,{style:'Heading1'});
  const F=[['AUDITNO','AUDIT NO.'],['DATE','DATE'],['AUDITOR','AUDITOR']].concat(s.cover,[['AUDITDIVISION','AUDIT DIVISION'],['AUDITAREA','AUDIT AREA']]);
  let rows='';for(let i=0;i<F.length;i+=2){const p=F[i],q=F[i+1];
    rows+=wtr(hc(1500,p[1])+wc(3418,wp(wr(gv(a,p[0])||' ',{sz:18})))+(q?hc(1500,q[1])+wc(3417,wp(wr(gv(a,q[0])||' ',{sz:18}))):wc(4917,wp(''),{span:2})),{h:470})}
  b+=wtbl([1500,3418,1500,3417],rows);
  const T=suTally(a,s);
  b+=wp(wr('S: Satisfactory   |   U: Unsatisfactory   |   N/A: Non-Applicable          결과: S '+T.S+' · U '+T.U+' · N/A '+T.NA+(T.none?' · 미평가 '+T.none:'')+' / 총 '+T.n+'개 항목',{c:'67737A'}),{before:120,after:60});
  const W=[700,4255,500,500,560,1660,1660],box=(on,c)=>(on?'■ ':'□ ')+c;
  s.sections.forEach((sec,si)=>{
    b+=wp(`<w:r><w:t xml:space="preserve">${xt((si+1)+'. '+sec.name)}</w:t></w:r>`,{style:'Heading1'});
    let r=wtr(hc(W[0],'No.')+hc(W[1],'Audit Item(s)')+hc(W[2],'S')+hc(W[3],'U')+hc(W[4],'N/A')+hc(W[5],'Internal Ref.')+hc(W[6],'External Ref.'),{hdr:1});
    sec.items.forEach(([no,title,ir,er])=>{const v=(a.s||{})[no]||'',rm=(a.c[no]||'').trim();
      r+=wtr(wc(W[0],wp(wr(no,{b:1}),{jc:'center'}),{fill:'F4F3EF'})+wc(W[1],wp(wr(title)))+
        ['S','U','N/A'].map((c,j)=>wc(W[2+j],wp(wr(v===c?'■':'□',{b:v===c,sz:20,c:v===c?(c==='U'?'C8102E':'1F3749'):'8B9399'}),{jc:'center'}))).join('')+
        wc(W[5],wp(wr(ir||'',{sz:14})))+wc(W[6],wp(wr(er||'',{sz:14}))));
      if(rm)r+=wtr(wc(W[0],wp(''),{fill:'F4F3EF'})+wc(W.slice(1).reduce((p,x)=>p+x,0),wp(wr('Remarks: ',{b:1,c:'67737A'})+wr(rm)),{span:6}))});
    b+=wtbl(W,r);
    if(s.secComments){const cm=((a.sc||{})[si]||'').trim();
      b+=wp('',{after:80});
      b+=wtbl([9835],wtr(wc(9835,wp(wr('Any Comments or Recommended Practices',{b:1})),{fill:HF}))+wtr(wc(9835,wp(wr(cm||' ')),{va:'top'}),{h:cm?400:900}))}
  });
  if(s.spi){
    b+=wp(`<w:r><w:t>안전성과지표 이행사항 확인</w:t></w:r>`,{style:'Heading1'});
    b+=wp(wr('Rating Criteria — 1 Poor (Observed performance had safety implications) · 2 Marginal (barely adequate) · 3 Good (effective) · 4 Outstanding (truly noteworthy)',{c:'67737A'}),{after:80});
    const L=spiOf(a),SW=[800,2600,5235,1200];
    SPI_SECS.forEach((nm,k)=>{const xs=L.filter(x=>x.sec===k);if(!xs.length)return;
      b+=wp(wr((k+1)+'. '+nm,{b:1,sz:18}),{before:120,after:60,keep:1});
      let r=wtr(hc(SW[0],'No.')+hc(SW[1],'지표명')+hc(SW[2],'내용')+hc(SW[3],'Rating'),{hdr:1});
      xs.forEach((x,i)=>{const first=i===0||xs[i-1].no!==x.no,more=i+1<xs.length&&xs[i+1].no===x.no,vm=first&&more?'r':(!first?'c':''),v=a.spi[x.n],rt=RATE.find(q=>q[0]===v);
        r+=wtr(wc(SW[0],first?wp(wr(x.no,{b:1}),{jc:'center'}):wp(''),{fill:'F4F3EF',vm})+wc(SW[1],first?wp(wr(x.ind.map(t=>t.trim()).join('\n'))):wp(''),{vm})+
          wc(SW[2],wp(wr(x.desc)))+wc(SW[3],wp(wr(rt?v+' · '+rt[1]:' ',{b:!!rt}),{jc:'center'})))});
      b+=wtbl(SW,r)})}
  b+=wp(wr('The End of Audit',{b:1,sz:28}),{jc:'center',before:360});
  return head+b+sect;
}
function suFooter(s){const dec=new TextDecoder(),f=FILES.find(x=>x[0]==='word/footer1.xml');
  return new TextEncoder().encode(dec.decode(b64(f[1])).replace(/운항품질 통합 Audit 양식 \(검토용\)[^<]*Page /,xt(s.title)+' Rev.1  |  '+xt(s.code)+'   •   Page '))}
/*__SU_END__*/
"""

CSS = """/*__SU_CSS__*/.refl{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px;font-size:12px;color:var(--sub)}.refl span{background:#f1f0eb;border-radius:8px;padding:3px 8px}.refl b{color:var(--ink);margin-right:4px}
.opt.su-S.on{background:var(--ok);border-color:var(--ok)}.opt.su-U.on{background:var(--accent);border-color:var(--accent)}.opt.su-NA.on{background:#5f6b73;border-color:#5f6b73}.opt.su-S.on small,.opt.su-U.on small,.opt.su-NA.on small{color:#f3f3f3}
/*__SU_CSS_END__*/
"""


def sub(s, old, new, count=1):
    if new in s:
        return s
    assert s.count(old) == count, (old[:90], s.count(old))
    return s.replace(old, new)


def main():
    s = open(IDX, encoding="utf-8").read()
    js = JS.replace("__SU_DATA__", json.dumps(data(), ensure_ascii=False))
    # JS block (re-runnable)
    if "/*__SU_BEGIN__*/" in s:
        s = re.sub(r"\n/\*__SU_BEGIN__\*/.*?/\*__SU_END__\*/\n", lambda m: js, s, flags=re.S)
    else:
        s = sub(s, "\n/* ---------- config (관리자 관리 목록) ---------- */", js + "\n/* ---------- config (관리자 관리 목록) ---------- */")
    if "/*__SU_CSS__*/" in s:
        s = re.sub(r"/\*__SU_CSS__\*/.*?/\*__SU_CSS_END__\*/\n", lambda m: CSS, s, flags=re.S)
    else:
        s = sub(s, "</style>\n</head>", CSS + "</style>\n</head>")

    # template resolution + tabs
    s = sub(s, "function tplOf(a){return a&&a.tpl&&TPLS[a.tpl]?a.tpl:''}",
            "function tplOf(a){if(!a)return '';const t=a.tpl||((typeById(a.typeId)||{}).tpl)||'';return TPLS[t]?t:''}")
    s = sub(s, "function tabsNow(){const t=tplOf(A());return [{key:'gen',label:'기본정보'}].concat(t==='TEM'?TEM_TABS:[])}",
            "function tabsNow(){const t=tplOf(A()),s=SU[t],g=[{key:'gen',label:'기본정보'}];if(t==='TEM')return g.concat(TEM_TABS);\n"
            "  if(s)return g.concat(s.sections.map((x,i)=>({key:'q'+i,label:(i+1)+'. '+(x.name.length>26?x.name.slice(0,24)+'…':x.name),qsec:i})),s.spi?[{key:'spi',label:'안전성과지표'}]:[],[{key:'qsum',label:'결과 요약'}]);return g}")
    # default types → link templates; migrate stored configs
    for tid, tpl in [("t_lcp", "LCP"), ("t_lip", "LIP"), ("t_scp", "SCP"), ("t_sip", "SIP"), ("t_gs", "GS"), ("t_esp", "SVC")]:
        s = re.sub(r"(\{id:'%s',[^}]*?tpl:)''" % tid, r"\1'%s'" % tpl, s)
    s = sub(s, "o.types.forEach(t=>{if(t.code==null)t.code='';if(t.leg==null)t.leg=false});",
            "o.types.forEach(t=>{if(t.code==null)t.code='';if(t.leg==null)t.leg=false;if(!t.tpl&&!t.tplOff&&DEF_TPL[t.id])t.tpl=DEF_TPL[t.id]});")
    s = sub(s, "v.querySelectorAll('[data-tt]').forEach(el=>el.onchange=()=>{CFG.types[+el.dataset.tt].tpl=el.value;saveCfg()});",
            "v.querySelectorAll('[data-tt]').forEach(el=>el.onchange=()=>{const t=CFG.types[+el.dataset.tt];t.tpl=el.value;t.tplOff=!el.value;saveCfg()});")
    # storage
    s = sub(s, "function blank(){return {id:uid('a'),created:new Date().toISOString(),tpl:'',typeId:'',aud:[],audx:'',g:{},b:{},r:{},n:{},c:{},spi:{},x:{}}}",
            "function blank(){return {id:uid('a'),created:new Date().toISOString(),tpl:'',typeId:'',aud:[],audx:'',g:{},b:{},r:{},n:{},c:{},spi:{},x:{},s:{},sc:{}}}")
    s = sub(s, "for(const id of DB.order){const a=DB.audits[id];a.n=a.n||{};a.aud=a.aud||[];if(a.audx==null)a.audx='';",
            "for(const id of DB.order){const a=DB.audits[id];a.n=a.n||{};a.s=a.s||{};a.sc=a.sc||{};a.aud=a.aud||[];if(a.audx==null)a.audx='';")
    # general tab: template-specific fields
    s = sub(s, "  <div class=\"card gen\">${INFO_FIELDS.map(([k,l])=>",
            "  <div class=\"card gen\">${INFO_FIELDS.filter(([k])=>!(suOf(a)&&suOf(a).hide.includes(k))).concat(suOf(a)?suOf(a).extra:[]).map(([k,l])=>")
    # counts
    s = sub(s, "    if(t.sec!==undefined)n=itemsOf(t.sec).filter(x=>isTouched(x.id)).length;",
            "    if(t.sec!==undefined)n=itemsOf(t.sec).filter(x=>isTouched(x.id)).length;\n"
            "    else if(t.qsec!==undefined){const a=A();n=suOf(a).sections[t.qsec].items.filter(it=>(a.s||{})[it[0]]).length}")
    # render branches
    s = sub(s, "  else if(t.sec!==undefined){\n    const s=SECS[t.sec];",
            "  else if(t.qsec!==undefined){renderSU(v,a,t.qsec)}\n  else if(t.key==='qsum'){renderSUSum(v,a)}\n  else if(t.sec!==undefined){\n    const s=SECS[t.sec];")
    s = sub(s, "    v.innerHTML=`<h2>4. 안전성과지표 이행사항 확인</h2>",
            "    const isT=tplOf(a)==='TEM',SL=spiOf(a);\n    v.innerHTML=`<h2>${isT?'4. ':''}안전성과지표 이행사항 확인</h2>")
    s = sub(s, "SPI_SECS.map((nm,si)=>`<h2 style=\"font-size:16px;margin-top:16px\">4.${si+1}. ${esc(nm)}</h2>`+\n      META.spi.filter(x=>x.sec===si)",
            "SPI_SECS.map((nm,si)=>`<h2 style=\"font-size:16px;margin-top:16px\">${isT?'4.':''}${si+1}. ${esc(nm)}</h2>`+\n      SL.filter(x=>x.sec===si)")
    # list counts
    s = sub(s, "$('#alist').innerHTML=DB.order.map(id=>{const a=DB.audits[id],n=META.items.filter(x=>isTouched(x.id,a)).length,t=typeById(a.typeId);",
            "$('#alist').innerHTML=DB.order.map(id=>{const a=DB.audits[id],n=recCount(a),t=typeById(a.typeId);")
    # word export
    s = sub(s, "    const entries=FILES.map(([n,d])=>[n,b64(d)]);\n    entries.splice(1,0,['word/document.xml',enc.encode(buildDoc(a))]);",
            "    const su=suOf(a),entries=FILES.map(([n,d])=>[n,su&&n==='word/footer1.xml'?suFooter(su):b64(d)]);\n"
            "    entries.splice(1,0,['word/document.xml',enc.encode(su?buildSUDoc(a,su):buildDoc(a))]);")
    open(IDX, "w", encoding="utf-8").write(s)

    w = open(SW, encoding="utf-8").read()
    w = re.sub(r"const CACHE='audit-checklist-\d+';", "const CACHE='audit-checklist-%s';" % time.strftime("%Y%m%d%H%M%S"), w)
    open(SW, "w", encoding="utf-8").write(w)
    print("patched", IDX)


if __name__ == "__main__":
    main()
