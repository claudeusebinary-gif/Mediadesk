window.buildWordHeaderRibbon = function (ui) {
    const {tools,icons,big,small,group,column,menu,escape:esc}=ui;
    const strip=tools.querySelector('.rtabs'), tab=document.createElement('button'), pane=document.createElement('div');
    tab.type='button';tab.dataset.p='headerfooter';tab.textContent='Header & Footer';tab.setAttribute('role','tab');
    pane.dataset.p=tab.dataset.p;pane.className='rpane wd wins word-hf-pane';tab.hidden=pane.hidden=true;
    strip.insertBefore(tab,strip.querySelector('.sp'));tools.querySelector('.rpane').parentElement.append(pane);
    const controls={},editControls=[];
    let api;
    function editable(node){editControls.push(node);return node;}
    function option(key,name,edit=true){
        const l=document.createElement('label'),i=document.createElement('input');l.className='word-hf-option';i.type='checkbox';i.onchange=()=>api.setOption(key,i.checked);
        controls[key]=i;l.append(i,' '+name);if(edit)editable(i);return l;
    }
    function distance(k,text){
        const l=document.createElement('label'),i=document.createElement('input');l.className='word-hf-position';l.append(ui.icon(k==='header'?icons.hdr:icons.ftr),text);
        i.type='number';i.min='0';i.max='22';i.step='.05';i.setAttribute('aria-label',text+' (inches)');
        i.onchange=()=>{if(i.value!=='' && i.checkValidity())api.setOption(k,i.valueAsNumber);else i.reportValidity();};
        controls[k]=editable(i);l.append(i,'″');return l;
    }
    function dialog(name,items,ok) {
        const saved=api.snapshot(),d=document.createElement('dialog');d.className='sdlg word-hf-dialog';d.setAttribute('aria-label',name);
        const f=document.createElement('form'),title=document.createElement('h3');title.textContent=name;f.append(title);
        const inputs={};
        for(const [k,caption,values,initial] of items){
            const l=document.createElement('label'),i=document.createElement(Array.isArray(values)?'select':'input'); l.append(caption);
            if(Array.isArray(values))for(const item of values)i.add(new Option(Array.isArray(item)?item[1]:item,Array.isArray(item)?item[0]:item));
            else {i.type=values;if(values==='number'){i.min='1';i.max='32767';}}
            if(initial!=null)i.value=initial;i.name=k;inputs[k]=i;l.append(i);f.append(l);
        }
        const actions=document.createElement('div');actions.className='act';
        const cancel=document.createElement('button'),submit=document.createElement('button');cancel.type='button';cancel.textContent='Cancel';cancel.onclick=()=>d.close();
        submit.type='submit';submit.className='primary';submit.textContent='OK';actions.append(cancel,submit);f.append(actions);d.append(f);
        f.onsubmit=e=>{e.preventDefault();if(!f.reportValidity())return;d.close();if(api.same(saved))Promise.resolve(ok(Object.fromEntries(Object.entries(inputs).map(([k,i])=>[k,i.value])))).catch(ui.error);};
        d.onclose=()=>d.remove();document.body.append(d);d.showModal();Object.values(inputs)[0]?.focus();
        return inputs;
    }
    function storage(k){try {return JSON.parse(localStorage.getItem('word-hf-gallery-'+k)||'[]');}catch{return [];}}
    function gallery(kind,anchor){
        const k=kind.toLowerCase(),picked=api.selection(), saved=storage(k);
        const withKind=async fn=>{if(api.kind()!==k)await api.open(k,api.page());if(api.kind()===k)fn();};
        ui.gallery(anchor,kind,{
            saved:saved.map(item=>({n:item.name,t:{l:esc(item.text)},a:{[k[0]+'l']:item.text}})),
            pick:z=>withKind(()=>api.template(z)),edit:()=>api.open(k,api.page(),true),
            remove:()=>withKind(()=>api.clear()),
            share:api.sections()>1?()=>withKind(()=>api.share()):null,
            save:picked?()=>dialog('Save Selection to '+kind+' Gallery',[['name','Name','text',picked.slice(0,32)]],({name})=>{
                if(name.trim()){saved.push({name:name.trim(),text:picked});localStorage.setItem('word-hf-gallery-'+k,JSON.stringify(saved));}
            }):null
        });
    }
    function properties(anchor,expanded=false){
        const names=expanded?['Title','Subject','Author','Category','Keywords','Comments','Company','Manager']:['Author','File Name','File Path','Document Title'];
        const items=names.map(n=>[n,()=>api.insertField(api.fieldCode(n),api.metadata(n))]);
        if(!expanded)items.push(['Document Property  ›',()=>properties(anchor,true)],['Field…',fieldDialog]);
        menu(anchor,items);
    }
    function fieldDialog(){
        dialog('Insert Field',[['field','Field',['PAGE','NUMPAGES','AUTHOR','TITLE','SUBJECT','FILENAME','DATE'],'PAGE']],({field})=>{
            if(field==='PAGE')api.number('current','left');
            else if(field==='NUMPAGES')api.insertField(field,api.count());
            else if(field==='DATE')api.insertField(field,new Date().toLocaleDateString());
            else api.insertField(field,api.metadata(({AUTHOR:'Author',TITLE:'Title',SUBJECT:'Subject',FILENAME:'File Name'})[field]));
        });
    }
    function quick(anchor){
        const picked=api.selection(), saved=api.snapshot();
        const use=q=>{
            if(!api.same(saved))return;
            const fragment=document.createElement('template');fragment.innerHTML=q.h;
            fragment.content.querySelectorAll('br').forEach(br=>br.replaceWith('\n'));
            const lines=Array.from(fragment.content.childNodes,n=>n.textContent);
            api.insertText(lines.join('\n'));
        };
        const author=api.metadata('Author'), entries=ui.quickParts();
        if(author && author!=='[Author]'){
            const initials=author.split(/\s+/).filter(Boolean).map(w=>w[0]).join('');
            entries.unshift(...[...new Set([initials,author])].map(n=>({n,h:esc(n)})));
        }
        ui.quickMenu(anchor,{selection:picked, entries, insert:use,
            property:n=>api.insertField(api.fieldCode(n),api.metadata(n)), field:fieldDialog,
            organize:()=>ui.organize(use),
            save:()=>dialog('Save Quick Part',[['name','Name','text',picked.slice(0,32)]],({name})=>{
                if(name.trim())ui.saveQuick(name.trim(),esc(picked));
            })});

    }
    function numberFormat(){
        const current=api.format();
        const inputs=dialog('Format Page Numbers',[['format','Number format',[['decimal','1, 2, 3'],['lowerRoman','i, ii, iii'],['upperRoman','I, II, III'],['lowerLetter','a, b, c'],['upperLetter','A, B, C']],current.format],
            ['mode','Page numbering',[['continue','Continue from previous section'],['start','Start at']],current.start==null?'continue':'start'],['start','Start at','number',current.start??1]],
            ({format,mode,start})=>api.setNumberFormat(format,mode==='start'?Number(start)||1:null));
        inputs.mode.onchange=()=>inputs.start.disabled=inputs.mode.value==='continue';inputs.mode.onchange();
    }
    function alignment(){dialog('Insert Alignment Tab',[['alignment','Alignment',['left','center','right'],'center'],['relative','Relative to',['margin','indent'],'margin'],
        ['leader','Leader',[['none','None'],['dot','Dots'],['hyphen','Hyphens'],['underscore','Underline'],['middleDot','Middle dots']],'none']],v=>api.alignment(v.alignment,v.relative,v.leader));}
    function date(){
        const saved=api.snapshot();ui.date((text,auto,i,lang)=>{
            if(!api.same(saved))return;
            if(!auto)return api.insertText(text);
            const dayFirst=!/^en-(US|PH)$/i.test(lang);
            const num=dayFirst?'d/M/yyyy':'M/d/yyyy';
            const formats=[num,'dddd, MMMM d, yyyy','MMMM d, yyyy',dayFirst?'d/M/yy':'M/d/yy','yyyy-MM-dd','d-MMM-yy','MM.dd.yyyy','MMM d, yy','d MMMM yyyy','MMMM yy','MMM-yy',num+' h:mm am/pm',num+' h:mm:ss am/pm','h:mm am/pm','h:mm:ss am/pm','HH:mm','HH:mm:ss'];
            api.insertField((i>=13?'TIME':'DATE')+' \\@ "'+formats[i]+'"',text);
        });
    }
    function pictures(){const saved=api.snapshot(),f=document.createElement('input');f.type='file';f.accept='image/*';f.onchange=()=>{if(api.same(saved)&&f.files[0])api.picture(f.files[0]).catch(ui.error);};f.click();}
    function online(){dialog('Online Pictures',[['url','Picture web address','url','']],async ({url})=>{
        const saved=api.snapshot();if(!/^https?:\/\//i.test(url))throw Error('Enter an HTTP or HTTPS picture address.');
        const response=await fetch(url,{credentials:'omit'});if(!response.ok)throw Error('Could not download that picture.');
        const image=await response.blob();if(!image.type.startsWith('image/'))throw Error('That address did not return an image.');
        if(api.same(saved))await api.picture(image);
    });}
    const arrow=(dir)=>'<rect x="3" y="3" width="15" height="18" rx="1" fill="#fff" stroke="#687786"/><path d="M6 7h9M6 10h6" stroke="#86a5cd"/><path d="'+(dir==='left'?'M21 16H9m4-4-4 4 4 4':'M8 16h12m-4-4 4 4-4 4')+'" stroke="#3774b9" stroke-width="2"/>';
    const nav=(k,name,ic,fn)=>controls[k]=small(ic,name,false,fn);
    const large=(icon,a,b,chev,fn)=>big(null,icon,a,b,chev,fn);
    const groups=[
        group('Header & Footer',[editable(large(icons.hdr,'Header','',true,function(){gallery('Header',this);})),editable(large(icons.ftr,'Footer','',true,function(){gallery('Footer',this);})),
            editable(large(icons.pgn,'Page','Number',true,function(){ui.numberMenu(this,api,numberFormat);} ))]),
        group('Insert',[editable(large(icons.date,'Date &','Time',false,date)),editable(large(icons.obj,'Document','Info',true,function(){properties(this);})),
            editable(large(icons.qp,'Quick','Parts',true,function(){quick(this);})),editable(large(icons.image,'Pictures','',false,pictures)),editable(large(icons.image+'<circle cx="18" cy="17" r="5" fill="white" stroke="#3b6fd6"/><path d="M13 17h10m-5-5q-4 5 0 10 4-5 0-10" stroke="#3b6fd6" stroke-width="1"/>','Online','Pictures',false,online))]),
        group('Navigation',[(controls.gotoHeader=large(icons.hdr,'Go to','Header',false,()=>api.open('header',api.page(),true))),(controls.gotoFooter=large(icons.ftr,'Go to','Footer',false,()=>api.open('footer',api.page(),true))),
            column([nav('previous','Previous',arrow('left'),()=>api.navigate(-1)),nav('next','Next',arrow('right'),()=>api.navigate(1)),nav('link','Link to Previous',icons.link,()=>api.link().catch(ui.error))])]),
        group('Options',[column([option('first','Different First Page'),option('even','Different Odd & Even Pages'),option('show','Show Document Text',false)])]),
        group('Position',[column([distance('header','Header from Top'),distance('footer','Footer from Bottom'),editable(small(icons.fi||icons.obj,'Insert Alignment Tab',false,alignment))])]),
        group('Close',[large('<path d="m5 4 14 16M19 4 5 20" stroke="#d9534f" stroke-width="2"/>','Close Header','and Footer',false,()=>api.close())])
    ];
    groups.forEach(g=>{g.classList.add('keep');pane.append(g);});
    pane.addEventListener('mousedown',e=>{if(e.target.closest('button'))e.preventDefault();});
    pane.addEventListener('wheel',e=>{if(pane.scrollWidth>pane.clientWidth && Math.abs(e.deltaY)>Math.abs(e.deltaX)){pane.scrollLeft+=e.deltaY;e.preventDefault();}},{passive:false});
    api=createWordHeaderEditor({...ui,selected:()=>strip.querySelector('.on[data-p]')?.dataset.p||'home',popup:ui.popup,
        tab:(show,back)=>{if(show){tab.hidden=false;tab.click();}else {if(tab.classList.contains('on'))(strip.querySelector('[data-p="'+back+'"]:not([hidden])')||strip.querySelector('[data-p="home"]')).click();tab.hidden=true;pane.hidden=true;ui.closePopup();}},
        sync:s=>{for(const n of editControls)n.disabled=!s.editing;
            controls.gotoHeader.disabled=s.kind==='header';controls.gotoFooter.disabled=s.kind==='footer';
            controls.previous.disabled=!s.previous;controls.next.disabled=!s.next;controls.link.disabled=!s.previous||!s.editing;
            controls.link.classList.toggle('on',s.linked);controls.link.setAttribute('aria-pressed',s.linked);
            for(const k of ['first','even','show'])controls[k].checked=s[k];
            for(const k of ['header','footer'])controls[k].value=Number(s[k].toFixed(3));
        }});
    strip.addEventListener('click',e=>{const b=e.target.closest('button[data-p]');if(b && b!==tab && api.active())api.close();});
    api.gallery=gallery;
    return api;
};
