/* Header/footer parts are edited independently of the main document story. */
window.WordStories = (() => {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
    const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
    const parse = text => new DOMParser().parseFromString(text, 'application/xml');
    const xml = node => new XMLSerializer().serializeToString(node);
    const all = (n, name) => Array.from(n.getElementsByTagNameNS(W, name));
    const child = (n, name) => Array.from(n.children).find(x => x.namespaceURI === W && x.localName === name);
    const val = (n, k = 'val') => n?.getAttributeNS(W, k);
    const on = n => !!n && !/^(false|0|off)$/i.test(val(n) || '');
    const rid = n => n.getAttributeNS(R, 'id');
    const sections = doc => all(doc, 'sectPr').filter(s => ['body','pPr'].includes(s.parentNode.localName) && !s.closest('sectPrChange,pPrChange'));
    const resolve = (base, target) => decodeURI(new URL(target, 'https://package.invalid/' + base).pathname.slice(1));
    const relPath = path => path.replace(/([^/]+)$/, '_rels/$1.rels');
    const uid = () => Array.from(crypto.getRandomValues(new Uint8Array(16)), byte => byte.toString(16).padStart(2, '0')).join('');
    const emptyRels = '<Relationships xmlns="' + REL + '"/>';
    const read = async (z, name, fallback) => parse(z.file(name) ? await z.file(name).async('string') : fallback);
    function element(doc, tag, attrs = {}) {
        const n = doc.createElementNS(W, 'w:' + tag);
        for (const [k,v] of Object.entries(attrs)) n.setAttributeNS(W, 'w:' + k, v);
        return n;
    }
    function run(doc, value) {
        const r = element(doc,'r'), t = element(doc,'t');
        t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
        t.textContent = value; r.append(t); return r;
    }
    function pageField(code){
        const match=/^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(code);
        if(!match)return null;
        const format=/\\\*\s+(ROMAN|roman|ALPHABETIC|alphabetic|Arabic)\b/.exec(code)?.[1]||'';
        return {name:match[1].toUpperCase(),format};
    }
    function pageFieldValue(name,format,page,total,sectionTotal,sectionFormat,formatter){
        const style={ROMAN:'upperRoman',roman:'lowerRoman',ALPHABETIC:'upperLetter',alphabetic:'lowerLetter',Arabic:'decimal'}[format]||(name==='PAGE'?sectionFormat:'decimal');
        return formatter(name==='PAGE'?page:name==='NUMPAGES'?total:sectionTotal,style);
    }
    function field(doc, code, cached) {
        const runs = [], flag = type => { const r = element(doc,'r'); r.append(element(doc,'fldChar',type==='begin'?{fldCharType:type,dirty:'true'}:{fldCharType:type})); return r; };
        const instruction = element(doc,'r'), text = element(doc,'instrText');
        text.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
        text.textContent = ' ' + code + ' '; instruction.append(text);
        runs.push(flag('begin'),instruction,flag('separate'),run(doc,cached),flag('end')); return runs;
    }
    const sectOrder = 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange'.split(' ');
    function addProp(sec, node) {
        const next = Array.from(sec.children).find(c => sectOrder.indexOf(c.localName) > sectOrder.indexOf(node.localName));
        sec.insertBefore(node, next || null); return node;
    }
    class Book {
        static async open(blob) {
            const b = new Book();
            b.zip = await JSZip.loadAsync(blob);
            b.doc = await read(b.zip,'word/document.xml');
            b.secs = sections(b.doc);
            if (!b.secs.length) b.secs.push(all(b.doc,'body')[0].appendChild(element(b.doc,'sectPr')));
            b.rels = await read(b.zip,'word/_rels/document.xml.rels',emptyRels);
            b.settingsPath = b.pathFor(Array.from(b.rels.documentElement.children).find(r => r.getAttribute('Type') === R+'/settings')?.getAttribute('Id')) || 'word/settings.xml';
            b.settings = await read(b.zip,b.settingsPath,'<w:settings xmlns:w="'+W+'"/>');
            b.meta = {};
            for (const path of ['docProps/core.xml','docProps/app.xml','docProps/custom.xml']) {
                if (!b.zip.file(path)) continue;
                const data = await read(b.zip,path);
                for (const x of data.documentElement.children) b.meta[x.getAttribute('name') || x.localName] = x.textContent;
            }
            return b;
        }
        parts = new Map(); files = new Map(); newRels = new Map(); overrides = new Map(); changed = new Map(); settingsChanged = false;
        get dirty() { return this.settingsChanged || this.changed.size > 0 || Array.from(this.parts.values()).some(p => p.dirty); }
        capture() {
            const parts=new Map();
            for(const [path,p] of this.parts)if(p.dirty){
                const choices=Array.from(p.doc.getElementsByTagNameNS('*','Choice'));
                parts.set(path,{doc:xml(p.doc),rels:xml(p.rels),choices:Array.from(p.editedChoices||[],n=>choices.indexOf(n))});
            }
            return {sections:this.secs.map(xml),relationships:xml(this.rels),settings:xml(this.settings),settingsChanged:this.settingsChanged,
                parts, files:new Map(this.files), overrides:new Map(this.overrides), newIds:[...this.newRels.keys()],
                changed:new Map(Array.from(this.changed,([i,tags])=>[i,new Set(tags)]))};
        }
        async restore(saved) {
            // Keep changed section properties in the write set when undo crosses a Save.
            const touched=new Map([...this.changed].map(([i,tags])=>[i,new Set(tags)]));
            this.secs=this.secs.map((old,i)=>{
                const n=this.doc.importNode(parse(saved.sections[i]).documentElement,true);old.replaceWith(n);return n;
            });
            this.rels=parse(saved.relationships);this.settings=parse(saved.settings);this.settingsChanged ||= saved.settingsChanged;
            this.newRels=new Map(Array.from(this.rels.documentElement.children)
                .filter(r=>saved.newIds.includes(r.getAttribute('Id'))).map(r=>[r.getAttribute('Id'),r]));
            this.changed=touched;for(const [i,tags] of saved.changed)for(const tag of tags)this.touch(i,tag);
            this.files=new Map(saved.files);this.overrides=new Map(saved.overrides);
            for(const [path,p] of Array.from(this.parts))if(p.dirty&&!saved.parts.has(path)){
                this.parts.delete(path);
                if(this.zip.file(path))this.parts.set(path,{path,doc:await read(this.zip,path),rels:await read(this.zip,relPath(path),emptyRels),dirty:true});
            }
            for(const [path,p] of saved.parts){
                const doc=parse(p.doc),choices=Array.from(doc.getElementsByTagNameNS('*','Choice'));
                this.parts.set(path,{path,doc,rels:parse(p.rels),dirty:true,editedChoices:new Set(p.choices.map(i=>choices[i]).filter(Boolean))});
            }
        }
        pathFor(id) {
            const r = Array.from(this.rels.documentElement.children).find(r => r.getAttribute('Id') === id);
            return r && resolve('word/document.xml',r.getAttribute('Target'));
        }
        relationship(path, type) {
            const id = 'rIdHF'+uid();
            const r = this.rels.createElementNS(REL,'Relationship');
            r.setAttribute('Id',id); r.setAttribute('Type',R+'/'+type); r.setAttribute('Target','/'+path);
            this.rels.documentElement.append(r); this.newRels.set(id,r); return id;
        }
        ref(i,k,v) { return Array.from(this.secs[i].children).find(n=>n.localName===k+'Reference' && val(n,'type')===v); }
        owner(i,k,v) { while(i>0 && !this.ref(i,k,v)) i--; return i; }
        partId(i,k,v) { const ref=this.ref(this.owner(i,k,v),k,v); return ref ? rid(ref) : null; }
        touch(i,tag) { if (!this.changed.has(i)) this.changed.set(i,new Set()); this.changed.get(i).add(tag); }
        async part(i,k,v) {
            const id=this.partId(i,k,v), path=this.pathFor(id);
            if (!path) return null;
            if (!this.parts.has(path)) this.parts.set(path,{path, doc:await read(this.zip,path), rels:await read(this.zip,relPath(path),emptyRels), dirty:false});
            return this.parts.get(path);
        }
        create(i,k,v,source) {
            let j=1,path; do {path='word/'+k+j+'.xml';j++;} while(this.zip.file(path)||this.parts.has(path));
            const doc=source ? parse(xml(source.doc)) : parse('<w:'+(k==='header'?'hdr':'ftr')+' xmlns:w="'+W+'"><w:p/></w:'+(k==='header'?'hdr':'ftr')+'>');
            const p={path,doc,rels:parse(source?xml(source.rels):emptyRels),dirty:true};
            if(source) for(const r of p.rels.documentElement.children) if(r.getAttribute('TargetMode')!=='External') r.setAttribute('Target','/'+resolve(source.path,r.getAttribute('Target')));
            this.parts.set(path,p); this.overrides.set(path,mime+k+'+xml');
            this.ref(i,k,v)?.remove();
            const tag=k+'Reference', ref=element(this.doc,tag,{type:v});
            ref.setAttributeNS(R,'r:id',this.relationship(path,k));addProp(this.secs[i],ref);this.touch(i,tag);return p;
        }
        
        share(i,k,v){
            const id=this.partId(i,k,v),tag=k+'Reference';
            for(let j=0;j<this.secs.length;j++){
                const existing=this.ref(j,k,v);
                if(existing){existing.remove();this.touch(j,tag);}
            }
            if(id){const ref=element(this.doc,tag,{type:v});ref.setAttributeNS(R,'r:id',id);addProp(this.secs[0],ref);this.touch(0,tag);}
        }
        async link(i,k,v) {
            if (!i) return;
            const ref=this.ref(i,k,v);
            if(ref){ref.remove(); this.touch(i,k+'Reference');}
            else this.create(i,k,v,await this.part(i-1,k,v));
        }
        set(i,tag,attrs) {
            let n=child(this.secs[i],tag);
            if(attrs===null) n?.remove();
            else { if(!n)n=addProp(this.secs[i],element(this.doc,tag)); for(const [k,v] of Object.entries(attrs)) {if(v===null)n.removeAttributeNS(W,k);else n.setAttributeNS(W,'w:'+k,v);} }
            this.touch(i,tag);
        }
        get even(){return on(child(this.settings.documentElement,'evenAndOddHeaders'));}
        setEven(flag) {
            const root=this.settings.documentElement;child(root,'evenAndOddHeaders')?.remove();
            if(flag)root.append(element(this.settings,'evenAndOddHeaders'));this.settingsChanged=true;
            if(!Array.from(this.rels.documentElement.children).some(r=>r.getAttribute('Type')===R+'/settings'))this.relationship(this.settingsPath,'settings');
            this.overrides.set(this.settingsPath,mime+'settings+xml');
        }
        async apply(blob,preview=false) {
            if(!this.dirty)return blob;
            const z=await JSZip.loadAsync(blob), doc=await read(z,'word/document.xml'), secs=sections(doc);
            if(!secs.length)secs.push(all(doc,'body')[0].appendChild(element(doc,'sectPr')));
            for(const [i,tags] of this.changed){
                if(!secs[i])throw Error('The section being edited is no longer in this document.');
                for(const tag of tags){
                    if(tag==='pgMar'){const old=child(secs[i],tag)||addProp(secs[i],element(doc,tag)); for(const k of ['header','footer']){const v=val(child(this.secs[i],tag),k);if(v!==null && v!==undefined)old.setAttributeNS(W,'w:'+k,v);}continue;}
                    Array.from(secs[i].children).filter(n=>n.localName===tag).forEach(n=>n.remove());
                    for(const n of this.secs[i].children)if(n.localName===tag)addProp(secs[i],doc.importNode(n,true));
                }
            }
            if(this.changed.size)z.file('word/document.xml',xml(doc));
            const rels=await read(z,'word/_rels/document.xml.rels',emptyRels), types=await read(z,'[Content_Types].xml');
            for(const [id,r] of this.newRels)if(!Array.from(rels.documentElement.children).some(x=>x.getAttribute('Id')===id))rels.documentElement.append(rels.importNode(r,true));
            for(const [path,mime] of this.overrides)if(!Array.from(types.documentElement.children).some(x=>x.getAttribute('PartName')==='/'+path)){
                const n=types.createElementNS(CT,'Override');n.setAttribute('PartName','/'+path);n.setAttribute('ContentType',mime);types.documentElement.append(n);
            }
            for(const p of this.parts.values())if(p.dirty){
                // Keep the equivalent VML text boxes readable in older Word renderers.
                for(const choice of p.editedChoices||[]){
                    const fallback=choice.parentElement?.querySelector('Fallback');if(!fallback)continue;
                    const original=all(choice,'txbxContent'),compat=all(fallback,'txbxContent');
                    if(original.length===compat.length)original.forEach((box,i)=>compat[i].replaceChildren(...Array.from(box.childNodes,n=>n.cloneNode(true))));
                }
                z.file(p.path,xml(p.doc));
                if(p.rels.documentElement.children.length)z.file(relPath(p.path),xml(p.rels));
            }
            for(const [path,bytes] of this.files)z.file(path,bytes);
            if(this.settingsChanged)z.file(this.settingsPath,xml(this.settings));
            z.file('word/_rels/document.xml.rels',xml(rels));z.file('[Content_Types].xml',xml(types));
            return z.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',compression:preview?'STORE':'DEFLATE'});
        }
    }
    function editorSectionStarts(root, pageStep) {
        const starts = new Map([[0, 0]]);
        if (!root || !pageStep) return starts;
        for (const b of root.querySelectorAll('.pbrk[data-story-section], .sbrk[data-story-section]')) {
            const idx = Number(b.dataset.storySection);
            if (!Number.isInteger(idx)) continue;
            const page = Math.max(0, Math.floor((b.offsetTop + b.offsetHeight) / pageStep));
            starts.set(page, idx + 1);
        }
        return starts;
    }
    return {Book,W,R,REL,all,child,val,on,element,run,field,xml,parse,resolve,sections,relPath,uid,pageField,pageFieldValue,editorSectionStarts};
})();
