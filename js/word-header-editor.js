window.createWordHeaderEditor = function (ui) {
    const {Book,W,R,REL,all,child,val,on,element,run,field,parse,xml,resolve} = WordStories;
    const stories = new WeakMap(), bookLoads = new WeakMap();
    let state = null, request = 0, previewRequest = 0, previousTab = 'home';
    const editor = document.createElement('div');
    editor.className = 'word-story-editor'; editor.hidden = true;
    const label = document.createElement('span'), canvas = document.createElement('div');
    label.className = 'word-story-label';canvas.className='word-story-content';
    editor.append(label,canvas); document.body.append(editor);
    const root = document.getElementById('docscroll'), real=document.getElementById('docpage');
    const faith=document.getElementById('docfaith');
    const pageElements = () => Array.from(faith.querySelectorAll('.docx-wrapper > section.docx'));
    const title = k => k==='header'?'Header':'Footer';
    const token = WordStories.uid;
    const fail = e => ui.toast(e?.message || String(e));
    function pages(d) {
        if(d.view==='layout')return pageElements().map((node,index)=>({node,index,section:+node.dataset.wordSection||0}));
        const h=ui.pageHeight(), gap=ui.pageGap(), count=Math.max(1,Math.round((real.offsetHeight+gap)/(h+gap)));
        return Array.from({length:count},(_,index)=>({node:real,index,section:0}));
    }
    function box(p) {
        const spread=document.querySelector('#vwsp .spg[data-k="'+p.index+'"]');
        const target=spread?.firstElementChild || p.node;
        const rect=(spread||target).getBoundingClientRect(), z=rect.width/(target.offsetWidth||1);
        const stacked=!spread && p.node===real, h=stacked?ui.pageHeight()*z:rect.height;
        const top=rect.top+(stacked?p.index*(ui.pageHeight()+ui.pageGap())*z:0);
        const css=getComputedStyle(target);
        return {left:rect.left,right:rect.right,top,bottom:top+h,height:h,z,
            width:rect.width,pl:(parseFloat(css.paddingLeft)||0)*z,pr:(parseFloat(css.paddingRight)||0)*z};
    }
    function currentPage(d) {
        if(document.querySelector('#vwsp .spg'))return window.spIdx?.()||0;
        const list=pages(d), top=root.getBoundingClientRect().top+Math.min(140,root.clientHeight/3);
        return list.findLast(p=>box(p).top<=top)?.index||0;
    }
    function pageNumber(b,p,list) {
        let n=0,prev=-1;
        for(let i=0;i<=p.index;i++){
            const s=list[i].section, fmt=child(b.secs[s],'pgNumType'), start=val(fmt,'start');
            n=s!==prev && start!=null ? Number(start):n+1;prev=s;
        }
        return n;
    }
    function variant(b,p,list) {
        if(on(child(b.secs[p.section],'titlePg')) && (!p.index||list[p.index-1].section!==p.section))return 'first';
        return b.even && pageNumber(b,p,list)%2===0?'even':'default';
    }
    async function book(d,original) {
        if(stories.has(d))return stories.get(d);
        if(!bookLoads.has(d))bookLoads.set(d,(async()=>{
            await ui.need();
            const source=original || (d.view==='layout'?d.file:await ui.baseBlob(d));
            const b=await Book.open(source);b.base=source;stories.set(d,b);return b;
        })().finally(()=>bookLoads.delete(d)));
        return bookLoads.get(d);
    }
    function markSources(model, b) {
        for(const rel of b.rels.documentElement.children){
            if(!/\/(header|footer)$/.test(rel.getAttribute('Type')))continue;
            const id=rel.getAttribute('Id'),part=model.findPartByRelId(id,model.documentPart);
            const node=part?.rootElement.children.find(n=>n.type==='paragraph'||n.type==='table');
            if(node)node.cssStyle={...node.cssStyle,'$data-word-story-source':b.pathFor(id)};
        }
    }
    async function prepare(d,model){
        const b=await book(d,d.layoutBase||d.file),body=model.documentPart.body;
        const props=body.children.filter(n=>n.sectionProps).map(n=>n.sectionProps).concat(body.props);
        let section=0;
        function tagParagraphs(n){
            if(['drawing','vmlPicture','deleted'].includes(n.type))return;
            if(n.type==='paragraph')n.cssStyle={...n.cssStyle,'$data-word-source-section':section};
            n.children?.forEach(tagParagraphs);
        }
        for(const n of body.children){tagParagraphs(n);if(n.sectionProps)section++;}
        markSources(model,b);
        props.forEach((prop,i)=>{
            if(!prop||!b.secs[i])return;
            prop.titlePage=on(child(b.secs[i],'titlePg'));
            for(const k of ['header','footer']){
                const variants=['default'];
                if(prop.titlePage)variants.push('first');
                if(b.even)variants.push('even');
                prop[k+'Refs']=variants.map(type=>({type,id:b.partId(i,k,type)||''}));
            }
        });
        return {model,props};
    }
    function snapshot() { return state && {d:state.d,index:state.p.index,kind:state.kind}; }
    function same(s) {return s && state && state.d===s.d && state.p.index===s.index && state.kind===s.kind && ui.doc()===s.d;}
    function canEdit(){return !!state && ui.doc()===state.d && state.d.editing;}
    const histories=new WeakMap();
    function history(d){
        if(!histories.has(d))histories.set(d,{undo:[],redo:[],latest:false,pending:Promise.resolve()});
        return histories.get(d);
    }
    function checkpoint(typing=null){
        const h=history(state.d), now=performance.now();
        if(!typing || h.typing!==typing || now-h.time>850){
            h.undo.push({data:state.b.capture(),where:snapshot()});
            if(h.undo.length>60)h.undo.shift();
        }
        h.typing=typing;h.time=now;h.latest=true;h.redo.length=0;
    }
    function step(direction,event){
        const d=ui.doc(), h=d && histories.get(d);
        if(!d?.editing || (!state && !h?.latest) || document.querySelector('dialog[open]'))return;
        if(!state && !h?.[direction].length)return;
        event.preventDefault();event.stopImmediatePropagation();
        if(!h)return;
        h.pending=h.pending.then(async()=>{
            if(ui.doc()!==d || !d.editing)return;
            const from=h[direction], entry=from.pop();if(!entry)return;
            const b=stories.get(d), other=direction==='undo'?h.redo:h.undo;
            other.push({data:b.capture(),where:snapshot()||entry.where});h.typing=null;
            ++previewRequest;await b.restore(entry.data);b.paintEpoch=(b.paintEpoch||0)+1;
            if(ui.doc()!==d)return;
            ui.dirty();
            if(state){await open(entry.where.kind,entry.where.index);repaint(d);}
            else await refreshPreview(d);
        }).catch(fail);
    }
    window.addEventListener('keydown',e=>{
        if(!(e.ctrlKey||e.metaKey)||e.altKey||e.target.closest?.('input,textarea,select'))return;
        const k=e.key.toLowerCase();
        if(k==='z'||k==='y')step(k==='z'&&!e.shiftKey?'undo':'redo',e);
    },true);
    window.addEventListener('beforeinput',e=>{
        if(editor.contains(e.target)&&['historyUndo','historyRedo'].includes(e.inputType))step(e.inputType==='historyUndo'?'undo':'redo',e);
    },true);
    window.addEventListener('click',e=>{
        const b=e.target.closest?.('#doctools [data-c="undo"],#doctools [data-c="redo"]');
        if(b)step(b.dataset.c,e);
    },true);
    function change(typing=null) {
        if(!canEdit())return false;
        checkpoint(typing);
        if(!state.part.path){
            const tmp=state.part,n=state.b.create(state.b.owner(state.p.section,state.kind,state.v),state.kind,state.v,null);
            n.doc=tmp.doc;n.rels=tmp.rels;n.editedChoices=tmp.editedChoices;state.part=n;
        }
        state.part.dirty=true;state.part.revision=(state.part.revision||0)+1;
        const choice=state.caret?.el._paragraph?.closest('Choice');if(choice)state.part.editedChoices.add(choice);
        changed();return true;
    }
    function metadata(key,d=state.d,b=state.b) {
        const props={Author:'creator','Document Title':'title',Title:'title',Subject:'subject',Keywords:'keywords',Comments:'description',Category:'category',Status:'contentStatus','Publish Date':'Publish Date',Company:'Company',Manager:'Manager'};
        if(key==='File Name')return d.name;
        if(key==='File Path')return d.path||d.name;
        return b.meta[props[key]||key] || (key==='Document Title'||key==='Title'?d.name.replace(/\.docx$/i,''):'['+key+']');
    }
    function fieldCode(name) {
        return ({Author:'AUTHOR','File Name':'FILENAME','File Path':'FILENAME \\p','Document Title':'TITLE',Title:'TITLE',Subject:'SUBJECT',Keywords:'KEYWORDS',Comments:'COMMENTS'})[name]||'DOCPROPERTY "'+name+'"';
    }
    function activeNumber(){const n=pageNumber(state.b,state.p,state.list);return ui.formatNumber(n,val(child(state.b.secs[state.p.section],'pgNumType'),'fmt'));}
    function guideName(kind,p) {
        const v=variant(state.b,p,state.list);
        const prefix=v==='first'?'First Page ':v==='even'?'Even Page ':state.b.even?'Odd Page ':'';
        return prefix+title(kind)+' -Section '+(p.section+1)+'-';
    }
    function drawGuides(){
        if(!state)return;
        const {list,d}=state;
        const scale=d.view==='layout'?1/(box(state.p).z||1):1;
        document.getElementById('docs').style.setProperty('--word-guide-scale',String(scale));
        function attach(host,p,kind,top,left=0,width=null){
            let guide=host.querySelector(':scope > .word-story-guide[data-page="'+p.index+'"][data-kind="'+kind+'"]');
            if(!guide){
                guide=document.createElement('button');guide.type='button';guide.tabIndex=-1;guide.className='word-story-guide';
                guide.contentEditable='false';guide.dataset.page=p.index;guide.dataset.kind=kind;host.append(guide);
            }
            guide.setAttribute('aria-label',guideName(kind,p));guide.style.top=top+'px';
            guide.style.left=left+'px';guide.style.width=width===null?'100%':width+'px';
        }
        for(const p of list){
            const spread=document.querySelector('#vwsp .spg[data-k="'+p.index+'"]');
            if(d.view==='layout'){
                for(const host of [p.node,spread?.firstElementChild].filter(Boolean)){
                    const style=getComputedStyle(host),header=host.querySelector(':scope > header'),footer=host.querySelector(':scope > footer');
                    attach(host,p,'header',Math.max(parseFloat(style.paddingTop)||0,header?header.offsetTop+header.offsetHeight:0));
                    attach(host,p,'footer',footer?.offsetTop??host.offsetHeight-(parseFloat(style.paddingBottom)||0));
                }
            }else{
                const g=box(p),css=getComputedStyle(real),sc=root.getBoundingClientRect();
                const head=(parseFloat(css.paddingTop)||0)*g.z,foot=(parseFloat(css.paddingBottom)||0)*g.z;
                if(spread){attach(spread,p,'header',head);attach(spread,p,'footer',spread.offsetHeight-foot);}
                else{
                    if(getComputedStyle(root).position==='static')root.style.position='relative';
                    const left=g.left-sc.left+root.scrollLeft,top=g.top-sc.top+root.scrollTop;
                    attach(root,p,'header',top+head,left,g.width);attach(root,p,'footer',top+g.height-foot,left,g.width);
                }
            }
        }
    }
    function nativeRegion(host){
        if(state.kind==='header'){
            const frame=host.querySelector(':scope > .fx-frame');
            if(frame?.children.length>1)return frame.lastElementChild;
        }
        return host.querySelector(':scope > '+state.kind);
    }
    function position(){
        if(!state || editor.hidden)return;
        if(ui.doc()!==state.d || !state.p.node.isConnected || document.getElementById('docs').hidden){close(false);return;}
        const r=box(state.p), sc=(document.getElementById('vwsp')||root).getBoundingClientRect(), mar=child(state.b.secs[state.p.section],'pgMar');
        const distance=Number(val(mar,state.kind)??720)/15*r.z;
        const host=document.querySelector('#vwsp .spg[data-k="'+state.p.index+'"] > section') || state.p.node;
        const native=state.native && nativeRegion(host)?.getBoundingClientRect();
        const frame=canvas.classList.contains('word-frame-content') && state.p.node.querySelector(':scope > .fx-frame');
        editor.style.width=Math.max(80,(native?.width || r.width-r.pl-r.pr)/r.z)+'px'; editor.style.zoom=String(r.z);
        editor.style.left=(native?.left ?? (r.left+r.pl))/r.z+'px';
        const top=native?.top ?? (state.kind==='header'?r.top+(frame?(frame.offsetTop+3)*r.z:distance):r.bottom-distance-editor.offsetHeight*r.z);
        editor.style.top=top/r.z+'px';
        editor.style.visibility=r.right<=sc.left || r.left>=sc.right || top+editor.offsetHeight*r.z<sc.top || top>=sc.bottom?'hidden':'visible';
        editor.style.clipPath='inset('+Math.max(0,(sc.top-top)/r.z)+'px 0 '+Math.max(0,(top+editor.offsetHeight*r.z-sc.bottom)/r.z)+'px 0)';
    }
    function updateControls(){
        if(!state)return;
        const {b,p,kind,v,list}=state,s=b.secs[p.section],m=child(s,'pgMar');
        editor.classList.toggle('word-story-readonly',!canEdit() && state.d.view==='layout');
        ui.sync({editing:canEdit(),kind,first:on(child(s,'titlePg')),even:b.even,show:!state.hideBody,
            linked:p.section>0 && !b.ref(p.section,kind,v),previous:p.section>0,next:list.some(n=>n.section>p.section),
            header:Number(val(m,'header')??720)/1440,footer:Number(val(m,'footer')??720)/1440});
        label.textContent=(v==='first'?'First Page ':v==='even'?'Even Page ':'')+title(kind)+' · Section '+(p.section+1);
    }
    function focusToken(el,end=true){
        if(!el || !canEdit())return;
        el.focus({preventScroll:true});const r=document.createRange();r.selectNodeContents(el);r.collapse(!end);const s=getSelection();s.removeAllRanges();s.addRange(r);
    }
    function mirrorText(text,value){
        const before=text.textContent;
        if(!before||before===value||!state.part.path)return;
        const labels=all(state.part.doc,'t').filter(t=>!!t.closest('Fallback')===!!text.closest('Fallback') && t.textContent===before);
        const index=labels.indexOf(text);
        if(index<0)return;
        for(const p of state.list){
            const id=state.b.partId(p.section,state.kind,variant(state.b,p,state.list));
            if(state.b.pathFor(id)!==state.part.path)continue;
            const spread=document.querySelector('#vwsp .spg[data-k="'+p.index+'"] >section');
            for(const host of [p.node,spread].filter(Boolean)){
                const story=host.querySelector(':scope > '+state.kind);
                if(story?.querySelector('[data-word-story-source]')?.dataset.wordStorySource!==state.part.path)continue;
                const frame=state.kind==='header' && host.querySelector(':scope > .fx-frame');
                for(const region of [story,frame].filter(Boolean)){
                    const nodes=[],walker=document.createTreeWalker(region,NodeFilter.SHOW_TEXT);let n;
                    while(n=walker.nextNode())if(n.data===before)nodes.push(n);
                    if(nodes.length===labels.length)nodes[index].data=value;
                }
            }
        }
    }
    function editingSpan(text,paragraph) {
        const span=document.createElement('span');
        span.className='word-story-text';span.contentEditable=canEdit()?'plaintext-only':'false';span.textContent=text?.textContent||'';
        span._text=text;span._paragraph=paragraph;
        const r=text?.parentElement, rp=r&&child(r,'rPr');
        if(rp){if(on(child(rp,'b')))span.style.fontWeight='bold';if(on(child(rp,'i')))span.style.fontStyle='italic';
            const sz=val(child(rp,'sz'));if(+sz)span.style.fontSize=+sz/2+'pt';
            const color=val(child(rp,'color'));if(/^[0-9a-f]{6}$/i.test(color))span.style.color='#'+color;
            const font=val(child(rp,'rFonts'),'ascii');if(font)span.style.fontFamily=font;
        }
        span.oninput=()=>{
            rememberCaret(span);
            if(!change(span))return;
            if(!span._text){const r=run(state.part.doc,'');paragraph.append(r);span._text=child(r,'t');}
            mirrorText(span._text,span.textContent);
            span._text.textContent=span.textContent;span._text.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');rememberCaret(span);
        };
        return span;
    }
    function rememberCaret(el){
        if(!state||!el)return;
        const sel=getSelection();let start=el.textContent.length,end=start;
        if(sel.rangeCount && el.contains(sel.anchorNode) && el.contains(sel.focusNode)){
            const r=sel.getRangeAt(0); start=r.startOffset;end=r.endOffset;
        }
        state.caret={el,start,end};
    }
    function useImportedLayout(){
        if(state.d.view!=='layout'||!state.part.path)return false;
        const native=state.p.node.querySelector(':scope > '+state.kind);
        if(native?.querySelector('[data-word-story-source]')?.dataset.wordStorySource!==state.part.path)return false;
        if((+native.dataset.storyRevision||0)!==(state.part.revision||0) || (+native.dataset.storyEpoch||0)!==(state.b.paintEpoch||0))return false;
        const region=nativeRegion(state.p.node);if(!region)return false;
        const copy=region.cloneNode(true), tokens=Array.from(canvas.querySelectorAll('.word-story-text')).filter(el=>el._text && el.textContent);
        if(!tokens.length && !copy.querySelector('img,svg,table'))return false;
        const walk=document.createTreeWalker(copy,NodeFilter.SHOW_TEXT), matches=[];let node;
        while(node=walk.nextNode()){
            if(!node.data || node.parentElement?.closest('style,script'))continue;
            let offset=0, list=[];
            while(matches.length+list.length<tokens.length){
                const token=tokens[matches.length+list.length];
                if(!node.data.startsWith(token.textContent,offset))break;
                list.push(token);offset+=token.textContent.length;
            }
            if(list.length && offset===node.length){matches.push(...list);node._editableRuns=list;}
        }
        if(matches.length!==tokens.length)return false;
        const editableNodes=[];walk.currentNode=copy;
        while(node=walk.nextNode())if(node._editableRuns)editableNodes.push(node);
        for(const t of editableNodes){
            for(const token of t._editableRuns)token.removeAttribute('style');
            t.replaceWith(...t._editableRuns);
        }
        const sourceStyle=getComputedStyle(region);
        for(const prop of ['font-family','font-size','font-weight','line-height','letter-spacing','color','text-align'])
            copy.style.setProperty(prop,sourceStyle.getPropertyValue(prop));
        copy.querySelectorAll('[id]').forEach(el=>el.removeAttribute('id'));copy.contentEditable='false';
        Object.assign(copy.style,{position:'relative',left:'auto',right:'auto',top:'auto',bottom:'auto',margin:'0',minHeight:'0'});
        copy.querySelectorAll('p').forEach(p=>p.classList.add('word-story-line'));
        const last=tokens.at(-1);
        if(last?.contentEditable==='false' && canEdit())last.after(editingSpan(null,last._paragraph));
        if(!last && canEdit()){
            const p=all(state.part.doc,'p').at(-1);if(!p)return false;
            (Array.from(copy.querySelectorAll('p')).at(-1)||copy).append(editingSpan(null,p));
        }
        canvas.classList.remove('word-frame-content');canvas.classList.add('docx','word-native-story');canvas.replaceChildren(copy);
        return true;
    }
    function renderEditor(){
        if(!state)return;
        canvas.replaceChildren();canvas.classList.remove('docx','word-native-story');state.caret=null;
        const doc=state.part.doc;
        const ps=all(doc,'p').filter(p=>{
            const fallback=p.closest('Fallback');
            const choice=fallback?.parentElement.querySelector('Choice');
            return !choice || !all(choice,'txbxContent').length;
        });
        const frame=state.kind==='header' && state.p.node.querySelector(':scope > .fx-frame');
        const shapeText=ps.filter(p=>p.closest('txbxContent')),frameStyle=!!frame && shapeText.length>0;
        canvas.classList.toggle('word-frame-content',frameStyle);
        const content=document.createElement('div');canvas.append(content);
        if(frameStyle){
            const bar=frame.lastElementChild;
            for(const [source,before] of [[bar?.firstElementChild,true],[bar?.lastElementChild,false]]){
                if(!source)continue;const logo=source.cloneNode(true);logo.removeAttribute('id');logo.contentEditable='false';
                if(before)canvas.prepend(logo);else canvas.append(logo);
            }
        }
        for(const p of ps){
            if(frameStyle && !p.closest('txbxContent') && !Array.from(p.children).some(n=>n.localName==='r' && Array.from(n.children).some(x=>['t','instrText','tab','ptab'].includes(x.localName))))continue;
            const line=document.createElement('div');line.className='word-story-line';
            const props=child(p,'pPr'),align=val(props&&child(props,'jc'));
            const fill=val(props && child(props,'shd'),'fill');
            if(/^[a-f\d]{6}$/i.test(fill))line.style.backgroundColor='#'+fill;
            if(props && child(props,'pBdr'))line.style.border='1px solid #4472c4';
            if(align)line.style.textAlign=align==='both'?'justify':align;
            let instr='',inField=false,display=false;
            for(const r of all(p,'r').filter(r=>r.closest('p')===p)){
                for(const x of r.children){
                    if(x.localName==='fldChar'){
                        const f=val(x,'fldCharType');
                        if(f==='begin'){instr='';inField=true;display=false;}else if(f==='separate')display=true;else if(f==='end')inField=display=false;
                    }else if(x.localName==='instrText')instr+=x.textContent;
                    else if(x.localName==='t' && (!inField||display)){
                        const el=editingSpan(x,p);const code=x.closest('fldSimple')?.getAttributeNS(W,'instr')||instr;
                        if(inField||x.closest('fldSimple')){el.contentEditable='false';el.title=code;const f=WordStories.pageField(code);
                            if(f)el.textContent=WordStories.pageFieldValue(f.name,f.format,pageNumber(state.b,state.p,state.list),state.list.length,
                                state.list.filter(p=>p.section===state.p.section).length,val(child(state.b.secs[state.p.section],'pgNumType'),'fmt'),ui.formatNumber);
                            el.classList.add('word-story-field');}
                        line.append(el);
                    }else if(x.localName==='br')line.append(document.createElement('br'));
                    else if(x.localName==='tab'||x.localName==='ptab'){const gap=document.createElement('span');gap.className='word-story-tab';gap.textContent='\t';line.append(gap);}
                    else if(x.localName==='drawing'||x.localName==='pict'){
                        if(x.querySelector('shape[path="m 0,0 l 100,0 0,100 x e"]'))line.classList.add('word-story-facet');
                        const blip=x.getElementsByTagNameNS('*','blip')[0]||x.getElementsByTagNameNS('*','imagedata')[0];
                        const id=blip?.getAttributeNS(R,'embed')||blip?.getAttributeNS(R,'id');
                        const ref=Array.from(state.part.rels.documentElement.children).find(n=>n.getAttribute('Id')===id);
                        if(ref && ref.getAttribute('TargetMode')!=='External'){
                            const img=document.createElement('img'),path=resolve(state.part.path,ref.getAttribute('Target'));img.alt='';line.append(img);
                            const bytes=state.b.files.get(path);const source=bytes?Promise.resolve(new Blob([bytes])):state.b.zip.file(path)?.async('blob');
                            source?.then(blob=>{if(img.isConnected){const url=URL.createObjectURL(blob);img.onload=img.onerror=()=>URL.revokeObjectURL(url);img.src=url;}}).catch(()=>{});
                        }
                    }
                }
            }
            if(!line.children.length||line.lastElementChild?.contentEditable==='false'||!line.lastElementChild?.classList.contains('word-story-text'))line.append(editingSpan(null,p));
            const tabStops=props && child(props,'tabs');
            if(tabStops && all(tabStops,'tab').some(n=>val(n)==='center') && all(tabStops,'tab').some(n=>val(n)==='right') && line.querySelectorAll('.word-story-tab').length===2){
                const nodes=Array.from(line.childNodes);line.replaceChildren();line.classList.add('word-story-columns');
                let cell=line.appendChild(document.createElement('div'));
                for(const n of nodes){if(n.classList?.contains('word-story-tab'))cell=line.appendChild(document.createElement('div'));else cell.append(n);}
            }
            content.append(line);
        }
        state.native=useImportedLayout();updateControls();position();
    }
    const selectionEvent=()=>{const sel=getSelection(), el=sel.anchorNode?.parentElement?.closest('.word-story-text');if(el && canvas.contains(el))rememberCaret(el);};
    document.addEventListener('selectionchange',selectionEvent);
    canvas.addEventListener('focusin',e=>{if(e.target.classList.contains('word-story-text'))rememberCaret(e.target);});
    function insert(create,alreadyChanged=false){
        if(!alreadyChanged && !change())return;
        const doc=state.part.doc,c=state.caret,el=c?.el||canvas.querySelector('.word-story-line:last-child .word-story-text:last-child');
        const p=el?._paragraph||all(doc,'p').at(-1)||doc.documentElement.appendChild(element(doc,'p'));
        const t=el?._text,r=t?.parentElement;
        const items=create(doc), values=Array.isArray(items)?items:[items];
        if(r && r.parentElement===p && el.contentEditable!=='false'){
            const right=r.cloneNode(false),s=t.textContent, start=c?c.start:s.length,end=c?c.end:start;
            const props=child(r,'rPr');if(props)right.append(props.cloneNode(true));
            if(end<s.length){const tail=t.cloneNode(false);tail.textContent=s.slice(end);right.append(tail);}
            while(t.nextSibling)right.append(t.nextSibling);t.textContent=s.slice(0,start);
            r.after(...values,right);
        }else p.append(...values);
        renderEditor();focusToken(canvas.querySelector('.word-story-line:last-child .word-story-text:last-child'));
    }
    function insertText(s){insert(doc=>String(s).split(/\r?\n/).flatMap((line,i)=>{if(!i)return [run(doc,line)];const br=element(doc,'r');br.append(element(doc,'br'));return [br,run(doc,line)];}));}
    function insertField(code,value){insert(doc=>field(doc,code,String(value)));}
    canvas.addEventListener('keydown',e=>{if(e.key==='Enter' && canEdit()){e.preventDefault();insert(doc=>{const r=element(doc,'r');r.append(element(doc,'br'));return r;});}});
    async function open(kind,index,scroll=false){
        const d=ui.doc();if(!d||d.kind!=='docx')return;
        if(scroll && document.getElementById('vwsp') && index!=null)window.spGo?.(index);
        const ticket=++request, b=await book(d);if(ticket!==request||ui.doc()!==d)return;
        const list=pages(d);const p=list[Math.max(0,Math.min(index??currentPage(d),list.length-1))];if(!p)return;
        const v=variant(b,p,list), loaded=await b.part(p.section,kind,v);if(ticket!==request||ui.doc()!==d)return;
        const part=loaded||{path:null,doc:parse('<w:'+(kind==='header'?'hdr':'ftr')+' xmlns:w="'+W+'"><w:p/></w:'+(kind==='header'?'hdr':'ftr')+'>'),rels:parse('<Relationships xmlns="'+REL+'"/>')};
        part.editedChoices ||= new Set();
        if(!state)previousTab=ui.selected();
        const hideBody=state?.hideBody||false;
        state={d,b,p,v,kind,part,list,hideBody};document.getElementById('docs').classList.add('word-story-mode');drawGuides();editor.hidden=false;ui.tab(true);renderEditor();
        focusToken(canvas.querySelector('.word-story-text[contenteditable="plaintext-only"]'));
        if(scroll && !document.getElementById('vwsp')){const g=box(p),sc=root.getBoundingClientRect();root.scrollTop+=(kind==='header'?g.top-sc.top-16:g.bottom-sc.bottom+16);position();}
    }
    function close(refresh=true){
        ++request;const old=state;if(!old)return;state=null;editor.hidden=true;canvas.replaceChildren();
        document.getElementById('docs').classList.remove('word-hide-body','word-story-mode');
        document.querySelectorAll('.word-story-guide').forEach(n=>n.remove());ui.tab(false,previousTab);
        clearTimeout(paintTimer);
        if(refresh && old.b.dirty)refreshPreview(old.d).catch(fail);
    }
    function choose(kind,index,scroll){return open(kind,index,scroll).catch(fail);}
    async function share(){
        if(!canEdit()||state.b.secs.length<2)return;
        const {b,p,kind,v}=state;
        checkpoint();b.share(p.section,kind,v);changed();await open(kind,p.index);
    }
    function navigate(delta){
        if(!state)return;
        const wanted=state.p.section+delta;
        const list=state.list.filter(p=>p.section===wanted);
        const target=list.find(p=>variant(state.b,p,state.list)===state.v)||list[0];if(target)choose(state.kind,target.index,true);
    }
    function setOption(key,value){
        if(!state)return;
        if(key==='show'){state.hideBody=!value;document.getElementById('docs').classList.toggle('word-hide-body',!value);return;}
        if(!canEdit())return;
        checkpoint();const {b,p}=state;
        if(key==='first')b.set(p.section,'titlePg',value?{val:'1'}:null);
        if(key==='even')b.setEven(value);
        if(key==='header'||key==='footer')b.set(p.section,'pgMar',{[key]:Math.round(value*1440)});
        changed();choose(state.kind,p.index);
    }
    async function link(){if(!canEdit())return;checkpoint();const {b,p,v,kind}=state;await b.link(p.section,kind,v);changed();await open(kind,p.index);}
    async function removeNumbers(){
        if(!canEdit())return;
        const saved=snapshot(), b=state.b, parts=new Set();
        for(const [i,sec] of b.secs.entries())for(const ref of sec.children){
            const kind=({headerReference:'header',footerReference:'footer'})[ref.localName];
            if(kind)parts.add(await b.part(i,kind,val(ref,'type')));
        }
        if(!same(saved)||!canEdit())return;
        let changed=false;
        for(const part of parts){
            if(!part)continue;
            const remove=n=>{if(!changed)checkpoint();n.remove();part.dirty=changed=true;part.revision=(part.revision||0)+1;};
            for(const control of all(part.doc,'sdt')){
                const gallery=all(control,'docPartGallery')[0];
                if(/^page numbers?(?:$|\s|\()/i.test(val(gallery)||''))remove(control);
            }
            for(const f of all(part.doc,'fldSimple'))if(/^\s*PAGE\b/i.test(val(f,'instr')))remove(f);
            for(const p of all(part.doc,'p')){
                let group=null,code='';
                for(const r of Array.from(p.children)){
                    const flag=val(child(r,'fldChar'),'fldCharType');
                    if(flag==='begin'){group=[];code='';}
                    if(group){group.push(r);code+=child(r,'instrText')?.textContent||'';
                        if(flag==='end'){if(/^\s*PAGE\b/i.test(code))group.forEach(remove);group=null;}
                    }
                }
            }
        }
        if(changed){ui.dirty();repaint(saved.d);renderEditor();}
    }
    function setNumberFormat(format,start){
        if(!canEdit())return;
        checkpoint();state.b.set(state.p.section,'pgNumType',{fmt:format,start});changed();renderEditor();
    }
    function template(item){
        if(!change())return;
        const doc=state.part.doc,k=state.kind==='header'?'h':'f',a=item.a, p=element(doc,'p'),pr=element(doc,'pPr'),dec=a[k+'st'];
        if(dec==='frame'){const border=element(doc,'pBdr');for(const side of ['top','left','bottom','right'])border.append(element(doc,side,{val:'single',sz:8,color:'4472C4'}));pr.append(border);}
        if(dec==='band')pr.append(element(doc,'shd',{val:'clear',fill:'4472C4'}));
        const tw=Math.round((box(state.p).width-box(state.p).pl-box(state.p).pr)/box(state.p).z*15);
        const tabs=element(doc,'tabs');tabs.append(element(doc,'tab',{val:'center',pos:Math.round(tw/2)}),element(doc,'tab',{val:'right',pos:tw}));pr.append(tabs);p.append(pr);
        const values=[a[k+'l']||'',a[k+'c']||'',a[k+'r']||''];
        if(a.pf)values[{l:0,c:1,r:2}[a.pp]??1]=({p:'Page {page}',n:'{page}',pof:'Page {page} of {pages}'})[a.pf];
        if(dec==='facet'){
            const decoration=element(doc,'r'), pict=element(doc,'pict'),triangle=doc.createElementNS('urn:schemas-microsoft-com:vml','v:shape');
            triangle.setAttribute('coordsize','100,100');triangle.setAttribute('path','m 0,0 l 100,0 0,100 x e');
            triangle.setAttribute('fillcolor','#4472C4');triangle.setAttribute('stroked','f');
            triangle.setAttribute('style','position:absolute;width:50pt;height:30pt;z-index:-1;mso-position-horizontal-relative:text;mso-position-vertical-relative:text');
            pict.append(triangle);decoration.append(pict);p.append(decoration);if(!values.some(Boolean))values[0]=' {page}';
        }
        values.forEach((v,i)=>{if(i){const r=element(doc,'r');r.append(element(doc,'tab'));p.append(r);}
            for(const text of v.split(/(\{page\}|\{pages\}|\{title\}|\{date\})/i).filter(Boolean)){
                const f={'{page}':['PAGE',activeNumber()],'{pages}':['NUMPAGES',state.list.length],'{title}':['TITLE',metadata('Document Title')],'{date}':['DATE',new Date().toLocaleDateString()]}[text.toLowerCase()];
                if(f)p.append(...field(doc,f[0],String(f[1])));else p.append(run(doc,text));
            }
        });
        if(dec==='band'||dec==='facet')for(const r of all(p,'r')){const rp=element(doc,'rPr');rp.append(element(doc,'color',{val:'FFFFFF'}));r.prepend(rp);}
        doc.documentElement.replaceChildren(p);renderEditor();focusToken(canvas.querySelector('.word-story-text'));
    }
    function clear(){if(change()){state.part.doc.documentElement.replaceChildren(element(state.part.doc,'p'));renderEditor();}}
    async function picture(file){
        const saved=snapshot();if(!canEdit())return;
        const img=new Image(),url=URL.createObjectURL(file);
        try{img.src=url;await img.decode();if(!same(saved)||!canEdit())return;
            const c=document.createElement('canvas');const scale=Math.min(1,1600/Math.max(img.width,img.height));c.width=Math.max(1,Math.round(img.width*scale));c.height=Math.max(1,Math.round(img.height*scale));c.getContext('2d').drawImage(img,0,0,c.width,c.height);
            const blob=await new Promise(resolve=>c.toBlob(resolve,'image/png'));const bytes=new Uint8Array(await blob.arrayBuffer());
            if(!same(saved)||!change())return;
            const path='word/media/hf-'+token()+'.png', id='rId'+token(),part=state.part;
            const r=part.rels.createElementNS(REL,'Relationship');r.setAttribute('Id',id);r.setAttribute('Type',R+'/image');r.setAttribute('Target','/'+path);part.rels.documentElement.append(r);
            state.b.files.set(path,bytes);state.b.overrides.set(path,'image/png');
            const ratio=Math.min(1,288/c.width,80/c.height);img.width=Math.max(1,Math.round(c.width*ratio));img.height=Math.max(1,Math.round(c.height*ratio));
            const drawing=ui.pictureXml(img,c.toDataURL('image/png'),id);
            insert(doc=>doc.importNode(drawing,true),true);
        }finally{URL.revokeObjectURL(url);}
    }
    function number(place,align,design){
        function numberRuns(doc){
            const t=document.createElement('template');t.innerHTML=design?.h('[[PAGE]]','[[NUMPAGES]]')||'[[PAGE]]';
            const walker=document.createTreeWalker(t.content,NodeFilter.SHOW_TEXT), result=[];
            let node;
            while(node=walker.nextNode())for(const piece of node.data.split(/(\[\[(?:PAGE|NUMPAGES)\]\])/).filter(Boolean)){
                const rs=piece==='[[PAGE]]'?field(doc,'PAGE',activeNumber()):piece==='[[NUMPAGES]]'?field(doc,'NUMPAGES',state.list.length):[run(doc,piece)];
                if(node.parentElement?.closest('b'))for(const r of rs){
                    const rp=element(doc,'rPr');rp.append(element(doc,'b'));
                    const size=parseFloat(node.parentElement.style.fontSize);if(size)rp.append(element(doc,'sz',{val:size*2}));
                    if(design?.lg)rp.append(element(doc,'color',{val:'1F5F7A'}));r.prepend(rp);
                }
                result.push(...rs);
            }
            return result;
        }
        if(!canEdit())return;
        if(place==='current'){insert(numberRuns);return;}
        const saved=snapshot(),kind=place==='bottom'?'footer':'header';
        open(kind,saved.index).then(()=>{if(!same({...saved,kind})||!change())return;const doc=state.part.doc,p=element(doc,'p'),pr=element(doc,'pPr');
            if(place==='margin')pr.append(element(doc,'framePr',{hAnchor:'page',vAnchor:'margin',xAlign:align==='right'?'right':'left',yAlign:({top:'top',bot:'bottom'})[design?.y]||'center',wrap:'none'}));
            if(design?.line){const border=element(doc,'pBdr');border.append(element(doc,place==='bottom'?'top':'bottom',{val:'single',sz:6,color:'BFBFBF'}));pr.append(border);}
            pr.append(element(doc,'jc',{val:align}));p.append(pr,...numberRuns(doc));
            const block=element(doc,'sdt'), properties=element(doc,'sdtPr'),object=element(doc,'docPartObj'), content=element(doc,'sdtContent');
            object.append(element(doc,'docPartGallery',{val:'Page Numbers ('+({top:'Top of Page',bottom:'Bottom of Page',margin:'Page Margins'})[place]+')'}));
            properties.append(object);content.append(p);block.append(properties,content);doc.documentElement.append(block);renderEditor();
        }).catch(fail);
    }
    function alignment(align,relative,leader){insert(doc=>{const r=element(doc,'r');r.append(element(doc,'ptab',{alignment:align,relativeTo:relative,leader}));return r;});}
    async function apply(d,blob){const b=stories.get(d);return b?b.apply(blob):blob;}
    const painted=new WeakMap();
    let paintTimer=0;
    function repaint(d){
        ++previewRequest;
        clearTimeout(paintTimer);
        paintTimer=setTimeout(()=>refreshPreview(d).catch(fail),160);
    }
    function changed(){ui.dirty();repaint(state.d);}
    async function refreshPreview(d,imported){
        const b=stories.get(d);if(!b||(!imported&&!b.dirty)||ui.doc()!==d)return;
        const ticket=++previewRequest, list=pages(d), groups=new Map(), updates=[];
        const sectionTotals=new Map();for(const p of list)sectionTotals.set(p.section,(sectionTotals.get(p.section)||0)+1);
        const valid=()=>ticket===previewRequest && ui.doc()===d;
        for(const p of list){
            const v=variant(b,p,list),number=pageNumber(b,p,list);
            const sec=b.secs[p.section],num=ui.formatNumber(number,val(child(sec,'pgNumType'),'fmt'));
            const ids=['header','footer'].map(kind=>b.partId(p.section,kind,v));
            let keys=painted.get(p.node);if(!keys)painted.set(p.node,keys=new Map());
            const due=[];
            for(const [i,kind] of ['header','footer'].entries()){
                const path=b.pathFor(ids[i])||'', part=b.parts.get(path);
                const slot=p.index+kind, key=JSON.stringify([path,part?.revision||0,b.paintEpoch||0,val(child(sec,'pgMar'),kind),num]);
                const native=p.node.querySelector(':scope > '+kind);
                if(imported&&!b.dirty && (native ? native.querySelector('[data-word-story-source]')?.dataset.wordStorySource===path : !path)){
                    keys.set(slot,key);continue;
                }
                if(keys.get(slot)!==key)due.push({kind,slot,key});
            }
            if(!due.length)continue;
            const groupKey=JSON.stringify([p.section,...ids]);
            if(!groups.has(groupKey))groups.set(groupKey,{index:groups.size,section:p.section,ids});
            updates.push({p,num,keys,due,group:groups.get(groupKey)});
        }
        if(!updates.length)return;
        let model,props;
        if(imported&&!b.dirty)({model,props}=imported);
        else{
            const bytes=await ui.markFields(await (await b.apply(b.base,true)).arrayBuffer());
            if(!valid())return;
            model=await docx.parseAsync(bytes,{experimental:true});markSources(model,b);
            const body=model.documentPart.body;
            props=body.children.filter(n=>n.sectionProps).map(n=>n.sectionProps).concat(body.props);
        }
        if(!valid())return;
        const samples=Array.from(groups.values(),({section,ids:[h,f]})=>({...props[section],titlePage:false,
            headerRefs:h?[{type:'default',id:h}]:[],footerRefs:f?[{type:'default',id:f}]:[]}));
        const opt={className:'docx',inWrapper:true,breakPages:false,ignoreLastRenderedPageBreak:true,experimental:true,useBase64URL:true,renderHeaders:true,renderFooters:true};
        // Render one sample per distinct pair, independently of the body layout.
        const body=model.documentPart.body;body.props=samples.at(-1);
        body.children=samples.map((s,i)=>({type:'paragraph',children:[],sectionProps:i<samples.length-1?s:null}));
        const container=document.createElement('div');
        await docx.renderDocument(model,container,document.createElement('div'),opt);
        if(!valid())return;
        ui.repairDrawings(container,d.wordDrawingInfo||{});ui.shareImages(container,d);
        const rendered=container.querySelectorAll('.docx-wrapper>section');
        for(const {p,num,keys,due,group} of updates){
            const sample=rendered[group.index];if(!sample)continue;
            for(const {kind,slot,key} of due){
                const fresh=sample.querySelector(':scope > '+kind)?.cloneNode(true);
                if(fresh){
                    const path=b.pathFor(b.partId(p.section,kind,variant(b,p,list)));
                    fresh.dataset.storyRevision=b.parts.get(path)?.revision||0;fresh.dataset.storyEpoch=b.paintEpoch||0;
                    fresh.contentEditable='false';
                    ui.fillFields(fresh,pageNumber(b,p,list),list.length,sectionTotals.get(p.section),val(child(b.secs[p.section],'pgNumType'),'fmt'));
                }
                if(d.view==='layout'){
                    if(kind==='header'){p.node.querySelector(':scope > .fx-frame')?.remove();p.node.style.paddingTop=sample.style.paddingTop;}
                    p.node.querySelector(':scope > '+kind)?.remove();
                    if(fresh){if(kind==='header')p.node.prepend(fresh);else p.node.append(fresh);}
                }else{
                    root.querySelector('.word-story-preview[data-page="'+p.index+'"][data-kind="'+kind+'"]')?.remove();
                    if(fresh){
                        if(getComputedStyle(root).position==='static')root.style.position='relative';
                        const overlay=document.createElement('div');overlay.className='docx word-story-preview';
                        overlay.dataset.page=p.index;overlay.dataset.kind=kind;
                        overlay.append(fresh);root.append(overlay);fresh.style.margin='0';fresh.style.minHeight='0';
                    }
                }
                keys.set(slot,key);
            }
        }
        if(d.view==='layout'){
            ui.fixFrames();
            for(const {p,due} of updates){
                const spread=document.querySelector('#vwsp .spg[data-k="'+p.index+'"] >section');
                if(!spread)continue;
                for(const {kind} of due){
                    spread.querySelector(':scope > '+kind)?.remove();
                    const fresh=p.node.querySelector(':scope > '+kind)?.cloneNode(true);
                    if(fresh){if(kind==='header')spread.prepend(fresh);else spread.append(fresh);}
                    if(kind==='header'){
                        spread.querySelector(':scope > .fx-frame')?.remove();
                        const frame=p.node.querySelector(':scope > .fx-frame');if(frame)spread.append(frame.cloneNode(true));
                        spread.style.paddingTop=p.node.style.paddingTop;
                    }
                }
            }
        }else {positionPreviews();syncSpreadPreviews();}
        if(state){
            if(!state.native && state.d===d && !document.querySelector('dialog[open]') && !canvas.contains(document.activeElement))renderEditor();
            drawGuides();position();
        }
        window.pgRailRebuild?.();
    }
    function syncSpreadPreviews(){
        if(!document.getElementById('vwsp') || ui.doc()?.view==='layout')return;
        document.querySelectorAll('#vwsp .word-story-preview').forEach(n=>n.remove());
        for(const overlay of root.querySelectorAll('.word-story-preview')){
            const pg=document.querySelector('#vwsp .spg[data-k="'+overlay.dataset.page+'"]');
            if(!pg)continue;
            const b=stories.get(ui.doc()), kind=overlay.dataset.kind, copy=overlay.cloneNode(true);
            const z=pg.getBoundingClientRect().width/(real.offsetWidth||pg.firstElementChild?.offsetWidth||1);
            const css=getComputedStyle(pg.firstElementChild),offset=Number(val(child(b.secs[0],'pgMar'),kind)??720)/15;
            Object.assign(copy.style,{left:css.paddingLeft,right:css.paddingRight,width:'auto',zoom:String(z),top:'auto',bottom:'auto'});
            copy.style[kind==='header'?'top':'bottom']=offset+'px';pg.append(copy);
        }
    }
    function positionPreviews(){
        const d=ui.doc(),b=stories.get(d);if(!b||d.view==='layout')return;
        const list=pages(d),sc=root.getBoundingClientRect();
        for(const n of root.querySelectorAll('.word-story-preview')){
            const p=list[+n.dataset.page];if(!p){n.remove();continue;}
            const g=box(p),k=n.dataset.kind,offset=Number(val(child(b.secs[p.section],'pgMar'),k)??720)/15;
            n.style.zoom=g.z;n.style.left=(g.left+g.pl-sc.left+root.scrollLeft)/g.z+'px';n.style.width=(g.width-g.pl-g.pr)/g.z+'px';
            n.style.top=((k==='header'?g.top:g.bottom)-sc.top+root.scrollTop)/g.z+(k==='header'?offset:-offset-n.offsetHeight)+'px';
        }
    }
    function hit(e){
        if(e.target.closest('#tbmove,.dtbox,.tbx'))return null;
        const guide=e.target.closest('.word-story-guide');if(state && guide)return {index:+guide.dataset.page,kind:guide.dataset.kind};
        const d=ui.doc();if(!d || d.kind!=='docx'||!e.target.closest('#docfaith,#docpage,#vwsp,.word-story-preview'))return null;
        const spread=e.target.closest('#vwsp .spg');const list=pages(d);
        const page=spread?list[+spread.dataset.k]:d.view==='layout'?list.find(p=>p.node===e.target.closest('section.docx')):list.find(p=>e.clientY>=box(p).top&&e.clientY<=box(p).bottom);
        if(!page)return null;
        const host=spread?.querySelector('section.docx')||page.node;
        const native=e.target.closest('header,footer');if(native && host.contains(native))return {index:page.index,kind:native.localName};
        const g=spread?spread.getBoundingClientRect():box(page),css=getComputedStyle(host);
        const z=g.width/(host.offsetWidth||1);
        if(e.clientY>=g.top && e.clientY-g.top<Math.max(16,parseFloat(css.paddingTop)||0)*z)return {index:page.index,kind:'header'};
        if(e.clientY<=g.bottom && g.bottom-e.clientY<Math.max(16,parseFloat(css.paddingBottom)||0)*z)return {index:page.index,kind:'footer'};
        return null;
    }
    for(const event of ['pointerdown','mousedown','click'])document.addEventListener(event,e=>{
        if(e.button!==0||editor.contains(e.target))return;
        const target=hit(e);
        if(target){
            if(!state && (event!=='click'||e.detail<3))return;
            e.stopImmediatePropagation();e.preventDefault();
            if(event==='click')choose(target.kind,target.index);
        }
        else if(event==='click'&&state&&e.target.closest('#docfaith article,#docpage,#vwsp article'))close();
    },true);
    document.addEventListener('keydown',e=>{if(state && e.key==='Escape'&&!document.querySelector('dialog[open]')&&!ui.popup()){e.preventDefault();close();}});
    document.addEventListener('transitionend',e=>{if(state && e.target.matches('#vwsp .sprow'))position();});
    root.addEventListener('scroll',position,{passive:true});window.addEventListener('resize',()=>{position();positionPreviews();drawGuides();});
    new ResizeObserver(()=>{position();positionPreviews();}).observe(real);
    const refreshMode=()=>{if(state && ui.doc()===state.d)renderEditor();};
    document.getElementById('docedit').addEventListener('click',()=>queueMicrotask(refreshMode));
    return {bodyChanged(d){const h=histories.get(d);if(h){h.latest=false;h.typing=null;h.redo.length=0;}},open:choose,close,navigate,link,share,sections:()=>state?.b.secs.length||0,setOption,number,alignment,template,clear,removeNumbers,setNumberFormat,insertField,insertText,picture,metadata,fieldCode,apply,
        prepare,spreadRendered(){syncSpreadPreviews();if(state){drawGuides();position();}},count:()=>state?.list.length||0,snapshot,same,canEdit,refreshPreview,active:()=>!!state,kind:()=>state?.kind,page:()=>state?.p.index,
        format:()=>{const n=child(state.b.secs[state.p.section],'pgNumType');return {format:val(n,'fmt')||'decimal',start:val(n,'start')};},
        selection:()=>getSelection()?.toString()||state?.caret?.el.textContent.slice(state.caret.start,state.caret.end)||'',
        switchDoc(){if(ui.doc())painted.delete(real);close(false);++request;++previewRequest;root.querySelectorAll('.word-story-preview').forEach(n=>n.remove());},
        converted(d){if(state?.d===d)close(false);stories.delete(d);histories.delete(d);painted.delete(real);++request;++previewRequest;root.querySelectorAll('.word-story-preview').forEach(n=>n.remove());},
        restore(d,imported){if(imported||stories.get(d)?.dirty)return refreshPreview(d,imported).catch(fail);}
    };
};
