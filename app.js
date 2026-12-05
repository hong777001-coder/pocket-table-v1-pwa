
'use strict';const $=x=>document.getElementById(x),enc=new TextEncoder(),dec=new TextDecoder(),NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main',RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships',get=(n,k)=>Array.from(n.getElementsByTagNameNS('*',k)),child=(n,k)=>Array.from(n.children).find(x=>x.localName===k),parse=b=>{let d=new DOMParser().parseFromString(dec.decode(b),'application/xml');if(get(d,'parsererror').length)throw Error('XML 格式错误');return d};
const tab=Uint32Array.from({length:256},(_,n)=>{for(let i=0;i<8;i++)n=n&1?0xedb88320^(n>>>1):n>>>1;return n>>>0}),crc=b=>{let c=0xffffffff;for(let v of b)c=tab[(c^v)&255]^(c>>>8);return(c^0xffffffff)>>>0};
async function unzip(buf){let a=new Uint8Array(buf),d=new DataView(buf),end=-1;for(let i=a.length-22;i>=Math.max(0,a.length-65557);i--)if(d.getUint32(i,true)===0x06054b50&&i+22+d.getUint16(i+20,true)===a.length){end=i;break}if(end<0)throw Error('不是有效的 XLSX');let count=d.getUint16(end+10,true),p=d.getUint32(end+16,true),out=new Map(),total=0;if(count===65535||d.getUint16(end+4,true)||d.getUint16(end+6,true))throw Error('暂不支持 ZIP64 或分卷');for(let i=0;i<count;i++){if(d.getUint32(p,true)!==0x02014b50)throw Error('目录损坏');let flag=d.getUint16(p+8,true),method=d.getUint16(p+10,true),check=d.getUint32(p+16,true),size=d.getUint32(p+20,true),raw=d.getUint32(p+24,true),nl=d.getUint16(p+28,true),ex=d.getUint16(p+30,true),co=d.getUint16(p+32,true),off=d.getUint32(p+42,true),name=dec.decode(a.subarray(p+46,p+46+nl));if(flag&1)throw Error('不支持加密文件');total+=raw;if(total>150*1024*1024)throw Error('解压后超过150MB');if(d.getUint32(off,true)!==0x04034b50)throw Error('文件损坏');let start=off+30+d.getUint16(off+26,true)+d.getUint16(off+28,true),b=a.slice(start,start+size);if(method===8)b=new Uint8Array(await new Response(new Blob([b]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());else if(method!==0)throw Error('不支持该压缩格式');if(b.length!==raw||crc(b)!==check||out.has(name))throw Error('文件校验失败：'+name);out.set(name,b);p+=46+nl+ex+co}return out}
function zip(entries){let chunks=[],central=[],offset=0,cdSize=0;for(let [name,b] of entries){let n=enc.encode(name),c=crc(b),h=new Uint8Array(30+n.length),v=new DataView(h.buffer);v.setUint32(0,0x04034b50,true);v.setUint16(4,20,true);v.setUint16(6,2048,true);v.setUint32(14,c,true);v.setUint32(18,b.length,true);v.setUint32(22,b.length,true);v.setUint16(26,n.length,true);h.set(n,30);chunks.push(h,b);let q=new Uint8Array(46+n.length),w=new DataView(q.buffer);w.setUint32(0,0x02014b50,true);w.setUint16(4,20,true);w.setUint16(6,20,true);w.setUint16(8,2048,true);w.setUint32(16,c,true);w.setUint32(20,b.length,true);w.setUint32(24,b.length,true);w.setUint16(28,n.length,true);w.setUint32(42,offset,true);q.set(n,46);central.push(q);cdSize+=q.length;offset+=h.length+b.length}let e=new Uint8Array(22),v=new DataView(e.buffer);v.setUint32(0,0x06054b50,true);v.setUint16(8,entries.size,true);v.setUint16(10,entries.size,true);v.setUint32(12,cdSize,true);v.setUint32(16,offset,true);return new Blob([...chunks,...central,e],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
const letters=n=>{let s='';for(;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s},col=a=>[...(a.match(/^[A-Z]+/)||[''])[0]].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0),rn=a=>Number((a.match(/\d+$/)||['0'])[0]);function bounds(ref){let [a,b=a]=ref.replace(/\$/g,'').split(':');return[col(a),rn(a),col(b),rn(b)]}function inside(a,z){return col(a)>=z[0]&&rn(a)>=z[1]&&col(a)<=z[2]&&rn(a)<=z[3]}
let original,entries,name,sheets=[],si=0,shared=[],rich=new Set(),configs={},changes={},cur,rows=[],fields=[],records=[],idx=0,db,timer,ready=false,version=0,committed=-1,draftId,recent=[],busy=true;
function val(x){if(!x)return '';let t=x.getAttribute('t'),v=child(x,'v')?.textContent??'';return t==='s'?(shared[Number(v)]??''):t==='inlineStr'?get(x,'t').map(t=>t.textContent).join(''):v}const cfg=()=>configs[cur.path],addr=(r,c)=>letters(c)+r.n,cell=(r,c)=>r.cells.get(c),orig=(r,c)=>val(cell(r,c)),value=(r,c)=>changes[cur.path]?.[addr(r,c)]??orig(r,c);function locked(r,c){let x=cell(r,c),t=x?.getAttribute('t');return cur.protected||cur.ranges.some(z=>inside(addr(r,c),z))||!!(x&&(child(x,'f')||x.hasAttribute('cm')||x.hasAttribute('vm')||['b','e','d'].includes(t)||get(x,'r').length||(t==='s'&&rich.has(Number(child(x,'v')?.textContent)))))}
function fieldsFor(){let h=rows.find(r=>r.n===cfg().header),cs=new Set();for(let r of rows)if(r.n>=cfg().header)for(let[c,x]of r.cells)if(c&& (val(x)!==''||child(x,'f')))cs.add(c);fields=[...cs].sort((a,b)=>a-b).map(c=>({c,name:orig(h||{cells:new Map()},c)||'列 '+letters(c)}));if(fields.length>200)throw Error('超过200列，暂不支持')}
function recordsFor(){let group='';records=[];for(let r of rows){if(r.n<=cfg().header||r.hidden||![...r.cells.values()].some(x=>val(x)!==''||child(x,'f')))continue;if(cfg().seq&&!/^\d+(?:\.0+)?$/.test(orig(r,fields[0]?.c??1).trim())){group=[...r.cells.values()].map(val).filter(Boolean).join(' · ');continue}records.push({...r,group})}idx=Math.min(cfg().idx||0,Math.max(0,records.length-1))}
function incomplete(r){return fields.some(f=>cfg().edit.includes(f.c)&&!locked(r,f.c)&&!value(r,f.c).trim())}
function sheet(i){si=i;cur=sheets[i];let doc=parse(entries.get(cur.path));cur.protected=get(doc,'sheetProtection').length>0;cur.ranges=[...get(doc,'mergeCell').map(x=>bounds(x.getAttribute('ref'))),...get(doc,'f').filter(x=>x.hasAttribute('ref')).map(x=>bounds(x.getAttribute('ref')))];rows=get(doc,'row').map(r=>({n:Number(r.getAttribute('r')),hidden:r.getAttribute('hidden')==='1',cells:new Map(Array.from(r.children).filter(x=>x.localName==='c').map(x=>[col(x.getAttribute('r')||''),x]))})).filter(r=>r.n>0);let first=!cfg();if(first){let best=rows[0]?.n||1,score=-Infinity;for(let r of rows.slice(0,25)){let v=[...r.cells.values()].map(val).filter(Boolean),s=v.length*2+v.filter(x=>/^(序号|单据|商品|姓名|日期|名称|数量|金额|条码|备注|状态|答复|疑问|门店)/.test(x)).length*5-v.filter(x=>/^\d+(\.\d+)?$/.test(x)).length*3;if(s>score){score=s;best=r.n}}configs[cur.path]={header:best,edit:[],seq:false,idx:0};fieldsFor();cfg().seq=fields[0]?.name==='序号'&&rows.filter(r=>r.n>best&&/^\d+(?:\.0+)?$/.test(orig(r,fields[0].c))).length>=2;cfg().edit=fields.filter(f=>/答复|回复|处理结果/.test(f.name)&&!/参考/.test(f.name)).map(f=>f.c)}fieldsFor();recordsFor();if(first){let b=records.findIndex(incomplete);if(b>=0)idx=cfg().idx=b}settings();render();save()}
function settings(){$('header').value=cfg().header;$('seq').checked=cfg().seq;$('columns').replaceChildren();for(let f of fields){let l=document.createElement('label'),b=document.createElement('input');b.type='checkbox';b.checked=cfg().edit.includes(f.c);b.disabled=cur.protected;b.onchange=()=>{if(!valid()){b.checked=!b.checked;return}cfg().edit=b.checked?[...cfg().edit,f.c]:cfg().edit.filter(c=>c!==f.c);render();save()};l.append(b,document.createTextNode(letters(f.c)+' · '+f.name));$('columns').append(l)}if(!cfg().edit.length)$('settings').open=true}
function refresh(){let n=records.filter(r=>!incomplete(r)).length,has=cfg().edit.length>0;$('count').textContent=records.length+' 条记录';$('progressText').textContent=has?`已填写 ${n} · 待填写 ${records.length-n}`:'请勾选编辑字段';$('progress').style.width=has&&records.length?100*n/records.length+'%':'0';$('blank').disabled=!has||n===records.length;$('prev').disabled=idx<=0;$('next').disabled=idx>=records.length-1;let k=Object.values(changes).reduce((s,m)=>s+Object.keys(m).length,0);$('export').textContent=k?`导出 Excel（${k}处）`:'导出 Excel';if(!$('searchPanel').hidden)list()}
const numberPattern=/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i;function numeric(x){return !!(x&&child(x,'v')&&(!x.getAttribute('t')||x.getAttribute('t')==='n'))}function render(){let r=records[idx];$('fields').replaceChildren();$('record').textContent=r?`第 ${idx+1} 条 / ${records.length} · Excel 第 ${r.n} 行`:'没有记录';$('group').textContent=r?.group||'';if(r)for(let f of fields){let box=document.createElement('div'),l=document.createElement('label'),edit=cfg().edit.includes(f.c)&&!locked(r,f.c),v=value(r,f.c),num=numeric(cell(r,f.c));box.className='field'+(edit?' edit':'');l.textContent=f.name+(edit?'（可编辑）':'');box.append(l);if(edit){let a=document.createElement(num?'input':'textarea');a.setAttribute('aria-label',f.name);if(num){a.type='text';a.inputMode='decimal'}else a.rows=Math.min(6,Math.max(2,Math.ceil(v.length/22)));a.value=v;a.oninput=()=>{if(num&&a.value.trim()!==''&&(!numberPattern.test(a.value.trim())||!Number.isFinite(Number(a.value)))){a.setCustomValidity('请输入有效数字');$('saved').textContent='数字无效，修正后保存';return}a.setCustomValidity('');let m=changes[cur.path]??(changes[cur.path]={}),k=addr(r,f.c);if(a.value===orig(r,f.c))delete m[k];else m[k]=a.value;refresh();save()};box.append(a)}else{let d=document.createElement('div');d.textContent=v||'—';box.append(d)}$('fields').append(box)}refresh()}
function valid(){let bad=$('fields').querySelector(':invalid');if(bad){bad.reportValidity();return false}return true}function go(i){if(!valid())return;idx=Math.max(0,Math.min(i,records.length-1));cfg().idx=idx;render();save();$('card').scrollIntoView({block:'start'})}function list(){let q=$('search').value.trim().toLowerCase();$('list').replaceChildren();let n=0;records.forEach((r,i)=>{let v=fields.map(f=>value(r,f.c));if(q&&!v.join(' ').toLowerCase().includes(q))return;let f=$('filter').value;if(f!=='all'&&(f==='pending')!==incomplete(r))return;if(++n>200)return;let b=document.createElement('button');b.textContent=`${i+1}. ${v.filter(Boolean).slice(0,3).join(' · ')}${incomplete(r)?' · 待填写':''}`;b.onclick=()=>{if(valid()){$('searchPanel').hidden=true;go(i)}};$('list').append(b)});if(!n)$('list').append('没有符合条件的记录。');if(n>200)$('list').append('仅显示前200条，请缩小搜索范围。')}
async function open(buf,n,id,s){if(buf.byteLength>30*1024*1024)throw Error('暂不支持超过30MB的文件');let e=await unzip(buf);if(!e.has('xl/workbook.xml')||!e.has('xl/_rels/workbook.xml.rels'))throw Error('仅支持普通 XLSX');if([...e.keys()].some(k=>/vbaProject|_xmlsignatures/i.test(k)))throw Error('不支持宏或数字签名工作簿');let w=parse(e.get('xl/workbook.xml')),rel=parse(e.get('xl/_rels/workbook.xml.rels')),ss=get(w,'sheet').map(x=>{let id=x.getAttributeNS(RNS,'id')||x.getAttribute('r:id'),r=get(rel,'Relationship').find(y=>y.getAttribute('Id')===id);if(!r?.getAttribute('Type')?.endsWith('/worksheet'))return null;let path=new URL(r.getAttribute('Target'),'https://local.invalid/xl/workbook.xml').pathname.slice(1);return e.has(path)&&!['hidden','veryHidden'].includes(x.getAttribute('state'))?{name:x.getAttribute('name'),path}:null}).filter(Boolean);if(!ss.length)throw Error('没有可见工作表');let st=e.has('xl/sharedStrings.xml')?get(parse(e.get('xl/sharedStrings.xml')),'si'):[];shared=st.map(x=>get(x,'t').map(t=>t.textContent).join(''));rich=new Set(st.map((x,i)=>get(x,'r').length?i:-1).filter(i=>i>=0));for (const {path} of ss) {
    const doc = parse(e.get(path));
    const columns = new Set(get(doc,'c').filter(x=>child(x,'v')||child(x,'is')||child(x,'f')).map(x=>col(x.getAttribute('r')||'')).filter(Boolean));
    if(columns.size>200)throw Error('超过200列，暂不支持');
}original=buf;entries=e;name=n;draftId=id;sheets=ss;configs=s?.configs??{};changes=s?.changes??{};ready=true;$('filename').textContent=n;$('sheet').replaceChildren(...ss.map((x,i)=>new Option(x.name,i)));$('home').hidden=true;$('workspace').hidden=$('footer').hidden=false;$('status').textContent='';$('exportNotice').textContent='';$('searchPanel').hidden=true;$('search').value='';$('filter').value='all';$('sheet').value=Math.min(s?.si??0,ss.length-1);sheet(Number($('sheet').value));window.scrollTo(0,0)}
function patch(p,m){let d=parse(entries.get(p)),rs=new Map(get(d,'row').map(r=>[Number(r.getAttribute('r')),r]));for(let[a,v]of Object.entries(m)){if(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(v)||v.length>32767)throw Error(a+' 含非法字符或超长');let r=rs.get(rn(a));if(!r)throw Error('找不到原行 '+a);let x=Array.from(r.children).find(y=>y.getAttribute('r')===a),num=numeric(x);if(x&&child(x,'f'))throw Error('禁止修改公式');if(!x){x=d.createElementNS(NS,'c');x.setAttribute('r',a);r.insertBefore(x,Array.from(r.children).find(y=>y.localName==='c'&&col(y.getAttribute('r')||'')>col(a))||null)}for(let y of Array.from(x.children))if(['v','is','f'].includes(y.localName))y.remove();x.removeAttribute('t');if(v==='')continue;if(num){if(!numberPattern.test(v.trim())||!Number.isFinite(Number(v)))throw Error(a+' 数字无效');let t=d.createElementNS(NS,'v');t.textContent=v.trim();x.append(t)}else{x.setAttribute('t','inlineStr');let is=d.createElementNS(NS,'is'),t=d.createElementNS(NS,'t');t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');t.textContent=v;is.append(t);x.append(is)}}return enc.encode(new XMLSerializer().serializeToString(d))}

async function exportFile() {
    if (!valid()) return;
    const button = $('export'), notice = $('exportNotice');
    button.disabled = true;
    notice.textContent = '';
    try {
        const result = new Map(entries);
        for (const [path, edits] of Object.entries(changes)) {
            if (Object.keys(edits).length) result.set(path, patch(path, edits));
        }
        const blob = zip(result), filename = name.replace(/\.xlsx$/i, '') + '_已编辑.xlsx';
        const file = new File([blob], filename, {type: blob.type});
        if ('standalone' in navigator && navigator.canShare?.({files: [file]})) {
            notice.textContent = '在共享菜单选择「存储到文件」。';
            await navigator.share({files: [file]});
            notice.textContent = '请在「文件」中确认导出的 Excel 副本。';
        } else {
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = filename;
            document.body.append(link);
            link.click();
            link.remove();
            setTimeout(() => URL.revokeObjectURL(link.href), 60000);
            notice.textContent = '已生成 Excel 副本，请检查下载目录。';
        }
    } catch (error) {
        notice.textContent = error.name === 'AbortError'
            ? '已取消导出，编辑内容仍保留。' : '导出失败：' + error.message;
    } finally {
        button.disabled = false;
    }
}
function drawRecent(){
    const list=$('recent');
    list.replaceChildren();
    if(!recent.length){list.textContent='暂无暂存表格';return}
    recent.forEach((item,i)=>{
        const button=document.createElement('button'), title=document.createElement('strong'), detail=document.createElement('small');
        title.textContent=item.filename;
        detail.textContent=(i===0?'继续处理 · ':'')+item.sheet+(item.row?' · Excel 第 '+item.row+' 行':'');
        button.append(title,detail);
        button.onclick=()=>loadDraft(item.id);
        list.append(button);
    });
}
function readDraft(key){
    return new Promise((resolve,reject)=>{
        const request=db.transaction('files').objectStore('files').get(key);
        request.onsuccess=()=>resolve(request.result);
        request.onerror=()=>reject(request.error);
    });
}
async function fileId(buffer){
    const digest=await crypto.subtle.digest('SHA-256',buffer);
    return 'draft:'+Array.from(new Uint8Array(digest),byte=>byte.toString(16).padStart(2,'0')).join('');
}
function save(){
    if(!ready)return;
    version++;
    $('saved').textContent='正在暂存…';
    clearTimeout(timer);
    timer=setTimeout(()=>saveNow(),120);
}
function saveNow(){
    clearTimeout(timer);
    if(!ready||committed===version)return Promise.resolve(true);
    if(!db){$('saved').textContent='本地暂存不可用，请关闭前导出';return Promise.resolve(false)}
    const v=version, id=draftId;
    const item={id,filename:name,sheet:cur.name,row:records[idx]?.n};
    const next=[item,...recent.filter(x=>x.id!==id)];
    return new Promise(resolve=>{
        const failed=()=>{$('saved').textContent='暂存失败，请立即导出';resolve(false)};
        try{
            const tx=db.transaction('files','readwrite'), store=tx.objectStore('files');
            tx.onabort=failed;
            tx.oncomplete=()=>{
                recent=next;
                if(v===version&&id===draftId){committed=v;$('saved').textContent='已本地暂存 · 可退出后继续'}
                resolve(true);
            };
            try{
                store.put({original,filename:name,si,configs,changes},id);
                store.put(next,'recent');
                store.delete('last');
            }catch(e){tx.abort()}
        }catch(e){failed()}
    });
}
function setBusy(value){busy=value;$('import').disabled=value;$('back').disabled=value}
async function loadDraft(id){
    if(busy)return;
    setBusy(true);
    try{
        const draft=await readDraft(id);
        if(!draft)throw Error('找不到本地暂存');
        await open(draft.original,draft.filename,id,draft);
        await saveNow();
    }catch(e){$('status').textContent='恢复失败：'+e.message}
    finally{setBusy(false)}
}
$('back').onclick=async()=>{
    if(busy||$('export').disabled||!valid())return;
    setBusy(true);
    try{
        if(!await saveNow()&&!confirm('本地暂存失败。请先导出以保留修改。仍返回首页？'))return;
        ready=false;
        $('workspace').hidden=$('footer').hidden=true;
        $('home').hidden=false;
        drawRecent();
        window.scrollTo(0,0);
    }finally{setBusy(false)}
};
$('import').onclick=()=>{if(!busy)$('file').click()};
$('file').onchange=async()=>{
    const f=$('file').files[0];
    if(!f||busy)return;
    setBusy(true);
    try{
        $('status').textContent='正在导入…';
        if(!/\.xlsx$/i.test(f.name))throw Error('请选择 .xlsx 文件');
        if(f.size>30*1024*1024)throw Error('暂不支持超过30MB的文件');
        const buffer=await f.arrayBuffer(), id=await fileId(buffer);
        const prior=db?await readDraft(id):null;
        await open(buffer,f.name,id,prior);
        await saveNow();
    }catch(e){$('status').textContent='导入失败：'+e.message}
    finally{$('file').value='';setBusy(false)}
};
$('sheet').onchange=()=>{if(valid())sheet(Number($('sheet').value));else $('sheet').value=si};$('apply').onclick=()=>{if(!valid())return;let n=Number($('header').value);if(!rows.some(r=>r.n===n)){alert('请选择存在的表头行');return}cfg().header=n;cfg().edit=[];cfg().seq=false;cfg().idx=0;fieldsFor();recordsFor();settings();render();save()};$('seq').onchange=()=>{if(!valid()){$('seq').checked=cfg().seq;return}cfg().seq=$('seq').checked;cfg().idx=0;recordsFor();render();save()};$('prev').onclick=()=>go(idx-1);$('next').onclick=()=>go(idx+1);$('blank').onclick=()=>{let i=records.findIndex((r,j)=>j>idx&&incomplete(r));if(i<0)i=records.findIndex(incomplete);if(i>=0)go(i)};$('searchBtn').onclick=()=>{$('searchPanel').hidden=!$('searchPanel').hidden;if(!$('searchPanel').hidden)list()};$('search').oninput=list;$('filter').onchange=list;$('export').onclick=exportFile;document.addEventListener('visibilitychange',()=>{if(document.hidden)saveNow()});window.addEventListener('pagehide',()=>saveNow());(async()=>{
    try{
        db=await new Promise((resolve,reject)=>{
            const request=indexedDB.open('palm-table-v1',1);
            request.onupgradeneeded=()=>request.result.createObjectStore('files');
            request.onsuccess=()=>resolve(request.result);
            request.onerror=()=>reject(request.error);
        });
        recent=await readDraft('recent')??[];
        const legacy=await readDraft('last');
        if(legacy){
            const id=await fileId(legacy.original);
            await open(legacy.original,legacy.filename,id,legacy);
            if(await saveNow()){
                ready=false;
                $('workspace').hidden=$('footer').hidden=true;
                $('home').hidden=false;
            }
        }
    }catch(e){$('status').textContent='本地恢复不可用：'+e.message}
    finally{drawRecent();setBusy(false)}
})();

if (!window.matchMedia('(display-mode: standalone)').matches && !navigator.standalone) {
    $('installTip').hidden = false;
}
if ('serviceWorker' in navigator) {
    const status = $('offlineStatus');
    const showOffline = () => {
        if (!navigator.serviceWorker.controller) return;
        status.hidden = false;
        status.textContent = '已就绪，可离线打开。';
    };
    navigator.serviceWorker.addEventListener('controllerchange', showOffline);
    navigator.serviceWorker.register('./sw.js').then(showOffline).catch(() => {
        status.hidden = false;
        status.textContent = '离线准备失败，请联网后重新打开。';
    });
}
