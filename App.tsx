import { useEffect, useMemo, useRef, useState } from 'react'
import { FileUp, FileText, FileSpreadsheet, Image, FileImage, History, Settings, Moon, Sun, Search, Download, Trash2, X, CheckCircle2, AlertCircle, Sparkles, ArrowRightLeft, Menu, Plus, Copy, RefreshCw, Files, ShieldCheck, WandSparkles } from 'lucide-react'
import { saveAs } from 'file-saver'
import * as XLSX from 'xlsx'
import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx'
import { PDFDocument, StandardFonts } from 'pdf-lib'

type HistoryItem = { id:string; input:string; output:string; date:string; status:string; size:string }
type Uploaded = { id:string; file:File }
const formats = ['PDF','DOCX','XLSX','CSV','TXT','HTML','JSON','MD']
const fmt = (name:string) => name.split('.').pop()?.toUpperCase() || 'FILE'
const bytes = (n:number) => n < 1024*1024 ? `${(n/1024).toFixed(1)} KB` : `${(n/1024/1024).toFixed(2)} MB`

export default function App() {
  const [dark,setDark] = useState(localStorage.getItem('ge-theme') !== 'light')
  const [section,setSection] = useState('Workspace')
  const [text,setText] = useState(localStorage.getItem('ge-draft') || '')
  const [files,setFiles] = useState<Uploaded[]>([])
  const [target,setTarget] = useState('PDF')
  const [busy,setBusy] = useState(false)
  const [notice,setNotice] = useState('')
  const [history,setHistory] = useState<HistoryItem[]>(JSON.parse(localStorage.getItem('ge-history') || '[]'))
  const [filename,setFilename] = useState('generated-file')
  const [mobileOpen,setMobileOpen] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)
  const wordCount = useMemo(()=> text.trim() ? text.trim().split(/\s+/).length : 0,[text])
  useEffect(()=>{ document.documentElement.dataset.theme = dark ? 'dark':'light'; localStorage.setItem('ge-theme',dark?'dark':'light') },[dark])
  useEffect(()=>{ localStorage.setItem('ge-draft',text) },[text])
  useEffect(()=>{ localStorage.setItem('ge-history',JSON.stringify(history)) },[history])
  useEffect(()=>{ if(notice){ const t=setTimeout(()=>setNotice(''),4200); return ()=>clearTimeout(t) } },[notice])

  const addFiles = (list:FileList | File[]) => {
    const incoming = Array.from(list).filter(f=>f.size <= 50*1024*1024)
    if(incoming.length !== list.length) setNotice('Some files exceeded the 50 MB per-file limit and were skipped.')
    setFiles(prev=>[...prev,...incoming.map(file=>({id:crypto.randomUUID(),file}))])
  }
  const saveHistory = (input:string, output:string, size:string) => {
    setHistory(prev=>[{id:crypto.randomUUID(),input,output,date:new Date().toLocaleString(),status:'Completed',size},...prev].slice(0,100))
  }
  const downloadBlob = (blob:Blob, name:string, input:string) => {
    const safe = `${(name.trim() || 'generated-file').replace(/[\\/:*?"<>|]/g,'-')}.${target.toLowerCase()}`
    saveAs(blob,safe); saveHistory(input,safe,bytes(blob.size)); setNotice(`Created ${safe}`)
  }
  const textToFile = async () => {
    if(!text.trim()){setNotice('Write or paste some content first.');return}
    setBusy(true)
    try {
      let blob:Blob
      if(target==='TXT' || target==='MD') blob = new Blob([text],{type:'text/plain;charset=utf-8'})
      else if(target==='HTML') blob = new Blob([`<!doctype html><html><head><meta charset="utf-8"><title>${filename}</title></head><body><pre>${text.replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]!))}</pre></body></html>`],{type:'text/html'})
      else if(target==='JSON') blob = new Blob([JSON.stringify({content:text},null,2)],{type:'application/json'})
      else if(target==='CSV' || target==='XLSX') {
        const rows = text.split(/\r?\n/).map(line=>line.split('\t').length>1?line.split('\t'):line.split(','))
        const ws = XLSX.utils.aoa_to_sheet(rows)
        if(target==='CSV') blob = new Blob([XLSX.utils.sheet_to_csv(ws)],{type:'text/csv;charset=utf-8'})
        else { const wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,'Sheet1'); const arr=XLSX.write(wb,{bookType:'xlsx',type:'array'}); blob=new Blob([arr],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}) }
      } else if(target==='DOCX') {
        const doc = new Document({sections:[{children:text.split(/\r?\n/).map(line=>new Paragraph({children:[new TextRun(line)]}))}]})
        blob = await Packer.toBlob(doc)
      } else {
        const pdf = await PDFDocument.create(); const page=pdf.addPage(); const font=await pdf.embedFont(StandardFonts.Helvetica)
        const lines=text.split(/\r?\n/); let y=page.getHeight()-52
        for(const line of lines){ if(y<45){const p=pdf.addPage(); y=p.getHeight()-52} const p=pdf.getPages()[pdf.getPageCount()-1]; p.drawText(line.slice(0,120),{x:48,y,size:11,font,maxWidth:page.getWidth()-96}); y-=17 }
        blob = new Blob([await pdf.save()],{type:'application/pdf'})
      }
      downloadBlob(blob,filename,`Text → ${target}`)
    } catch(e){setNotice(`Could not create file: ${e instanceof Error?e.message:'Unknown error'}`)}
    finally{setBusy(false)}
  }
  const convertFile = async (item:Uploaded, output:string) => {
    const file=item.file, input=fmt(file.name); setBusy(true)
    try {
      let blob:Blob
      if(input==='CSV' && output==='XLSX'){
        const wb=XLSX.read(await file.arrayBuffer(),{type:'array'}); const arr=XLSX.write(wb,{bookType:'xlsx',type:'array'}); blob=new Blob([arr],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
      } else if(input==='XLSX' && output==='CSV'){
        const wb=XLSX.read(await file.arrayBuffer(),{type:'array'}); blob=new Blob([XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]])],{type:'text/csv;charset=utf-8'})
      } else if(input==='JSON' && output==='CSV'){
        const data=JSON.parse(await file.text()); const ws=XLSX.utils.json_to_sheet(Array.isArray(data)?data:[data]); blob=new Blob([XLSX.utils.sheet_to_csv(ws)],{type:'text/csv;charset=utf-8'})
      } else if(input==='CSV' && output==='JSON'){
        const wb=XLSX.read(await file.arrayBuffer(),{type:'array'}); blob=new Blob([JSON.stringify(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]),null,2)],{type:'application/json'})
      } else if(input==='TXT' && output==='PDF'){
        const content=await file.text(); const pdf=await PDFDocument.create(); const page=pdf.addPage(); const font=await pdf.embedFont(StandardFonts.Helvetica); let y=page.getHeight()-48
        for(const line of content.split(/\r?\n/)){ if(y<40) y=page.getHeight()-48; page.drawText(line.slice(0,120),{x:45,y,size:10,font}); y-=15 }
        blob=new Blob([await pdf.save()],{type:'application/pdf'})
      } else if(input==='TXT' && output==='DOCX'){
        const doc=new Document({sections:[{children:(await file.text()).split(/\r?\n/).map(s=>new Paragraph(s))}]}); blob=await Packer.toBlob(doc)
      } else if(input==='XLSX' && output==='JSON'){
        const wb=XLSX.read(await file.arrayBuffer(),{type:'array'}); blob=new Blob([JSON.stringify(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1}),null,2)],{type:'application/json'})
      } else {
        throw new Error(`This starter currently implements ${input} → ${output} only for supported pairs: CSV ↔ XLSX, JSON ↔ CSV, XLSX → JSON, TXT → PDF and TXT → DOCX. Other combinations are not enabled yet.`)
      }
      const ext=output.toLowerCase(), base=file.name.replace(/\.[^.]+$/,'')
      saveAs(blob,`${base}-converted.${ext}`); saveHistory(file.name,`${base}-converted.${ext}`,bytes(blob.size)); setNotice(`Converted ${file.name} to ${output}`)
    } catch(e){setNotice(e instanceof Error?e.message:'Conversion failed.')}
    finally{setBusy(false)}
  }
  const nav=[['Workspace',WandSparkles],['File Converter',ArrowRightLeft],['PDF Tools',FileText],['Word Tools',FileText],['Excel Tools',FileSpreadsheet],['Image Tools',Image],['AI Tools',Sparkles],['History',History],['Settings',Settings]] as const
  return <div className="app-shell">
    <aside className={`sidebar ${mobileOpen?'open':''}`}>
      <div className="brand"><div className="brand-mark"><Sparkles size={21}/></div><div><b>GENERATE EASY</b><small>Your Ideas. Your Files. Your Way.</small></div><button className="icon-btn close-mobile" onClick={()=>setMobileOpen(false)}><X/></button></div>
      <div className="nav-label">WORKSPACE</div>
      {nav.map(([label,Icon])=><button key={label} className={`nav-item ${section===label?'active':''}`} onClick={()=>{setSection(label);setMobileOpen(false)}}><Icon size={18}/><span>{label}</span>{label==='History'&&history.length>0&&<em>{history.length}</em>}</button>)}
      <div className="sidebar-bottom"><div className="privacy"><ShieldCheck size={17}/><span><b>Privacy first</b><small>Files are processed in your browser for supported tools.</small></span></div><small>GENERATE EASY · v1.0</small></div>
    </aside>
    <main className="main">
      <header className="topbar"><button className="icon-btn mobile-menu" onClick={()=>setMobileOpen(true)}><Menu/></button><div className="crumb">Workspace <span>/</span> {section}</div><div className="top-actions"><span className="secure"><span/> Secure workspace</span><button className="icon-btn" title="Toggle theme" onClick={()=>setDark(!dark)}>{dark?<Sun size={19}/>:<Moon size={19}/>}</button></div></header>
      <div className="content">
        {section==='Workspace' && <>
          <div className="hero"><div className="hero-copy"><div className="eyebrow"><Sparkles size={14}/> YOUR CREATIVE WORKSPACE</div><h1>Make something<br/><span>extraordinary.</span></h1><p>Write it. Upload it. Convert it. Download it.<br/>Everything you need, in one simple workspace.</p><button className="primary-btn" onClick={()=>document.getElementById('text-editor')?.scrollIntoView({behavior:'smooth'})}>Get started <ArrowRight size={17}/></button></div><div className="hero-art"><div className="orb orb-a"/><div className="orb orb-b"/><div className="file-float file-one"><FileText/><span>document.pdf</span><b>PDF</b></div><div className="file-float file-two"><FileSpreadsheet/><span>spreadsheet.xlsx</span><b>XLSX</b></div><div className="center-spark"><WandSparkles size={38}/></div></div></div>
          <div className="section-heading"><div><h2>Your workspace</h2><p>Choose how you want to get started.</p></div><span className="live-pill"><i/> READY TO CREATE</span></div>
          <div className="workspace-grid">
            <section className="panel editor-panel" id="text-editor"><div className="panel-title"><div className="panel-icon purple"><FileText size={19}/></div><div><h3>Text to file</h3><p>Turn your writing into a downloadable file.</p></div></div>
              <textarea value={text} onChange={e=>setText(e.target.value)} placeholder="Start writing something great, or paste your content here..." />
              <div className="editor-foot"><span>{wordCount} words · {text.length} characters</span><button className="text-btn" onClick={()=>{setText('');setNotice('Writing area cleared.')}}><Trash2 size={14}/> Clear</button></div>
              <div className="convert-row"><label>Export as</label><select value={target} onChange={e=>setTarget(e.target.value)}>{formats.map(f=><option key={f}>{f}</option>)}</select><input className="filename" value={filename} onChange={e=>setFilename(e.target.value)} aria-label="Filename" placeholder="File name"/><button className="primary-btn" disabled={busy} onClick={textToFile}>{busy?'Working…':<>Create file <Download size={16}/></>}</button></div>
              <p className="hint">Spreadsheet exports: use commas or tabs between columns and new lines between rows.</p>
            </section>
            <section className="panel upload-panel"><div className="panel-title"><div className="panel-icon teal"><FileUp size={19}/></div><div><h3>File converter</h3><p>Drop a file to get started.</p></div></div>
              <div className="dropzone" onDragOver={e=>e.preventDefault()} onDrop={e=>{e.preventDefault();addFiles(e.dataTransfer.files)}} onClick={()=>inputRef.current?.click()}><input ref={inputRef} type="file" multiple hidden onChange={e=>e.target.files&&addFiles(e.target.files)}/><div className="upload-icon"><FileUp size={24}/></div><b>Drop files here or <span>browse</span></b><small>Up to 50 MB per file · Multiple files supported</small></div>
              {files.length>0&&<div className="file-list">{files.map(f=><div className="file-row" key={f.id}><div className="mini-file"><FileText size={17}/></div><div className="file-info"><b>{f.file.name}</b><small>{fmt(f.file.name)} · {bytes(f.file.size)}</small></div><select aria-label={`Convert ${f.file.name}`} defaultValue="" onChange={e=>e.target.value&&convertFile(f,e.target.value)}><option value="" disabled>Convert to…</option>{formats.filter(x=>x!==fmt(f.file.name)).map(x=><option key={x}>{x}</option>)}</select><button className="icon-btn small" onClick={()=>setFiles(prev=>prev.filter(x=>x.id!==f.id))}><X size={16}/></button></div>)}</div>}
              <div className="upload-bottom"><span><ShieldCheck size={14}/> Files stay in this browser for local conversions</span>{files.length>0&&<button className="text-btn" onClick={()=>setFiles([])}>Clear all</button>}</div>
            </section>
          </div>
          <div className="section-heading tools-head"><div><h2>Explore your tools</h2><p>Quick access to your most-used formats.</p></div></div>
          <div className="tool-grid">{[['PDF Tools','Organise, merge and prepare PDFs.',FileText,'purple'],['Word Tools','Create and convert documents.',FileText,'blue'],['Excel Tools','Work with spreadsheets and data.',FileSpreadsheet,'green'],['Image Tools','Convert and optimise images.',Image,'orange']].map(([name,desc,Icon,color])=><button className="tool-card" key={String(name)} onClick={()=>setSection(String(name))}><div className={`tool-icon ${color}`}><Icon size={20}/></div><div><b>{String(name)}</b><small>{String(desc)}</small></div><ArrowRight size={17}/></button>)}</div>
        </>}
        {section==='History'&&<><div className="page-heading"><div className="eyebrow">YOUR ACTIVITY</div><h1>Conversion history</h1><p>Recent files you've created in this browser.</p></div><section className="panel history-panel">{history.length===0?<div className="empty"><History size={30}/><b>No conversions yet</b><p>Your completed conversions will appear here.</p></div>:<><div className="history-head"><b>Recent conversions ({history.length})</b><button className="text-btn" onClick={()=>{setHistory([]);setNotice('History cleared.')}}><Trash2 size={14}/> Clear history</button></div>{history.map(h=><div className="history-row" key={h.id}><div className="mini-file"><CheckCircle2 size={17}/></div><div className="file-info"><b>{h.input} → {h.output}</b><small>{h.date} · {h.size}</small></div><span className="complete">{h.status}</span></div>)}</>}</section><p className="hint">History is stored locally in this browser. It does not store the generated file itself, so old downloads may not be available here.</p></>}
        {section!=='Workspace'&&section!=='History'&&<div className="page-heading"><div className="eyebrow">GENERATE EASY TOOLS</div><h1>{section}</h1><p>This area is being prepared. Available conversions are listed below.</p><div className="panel coming-panel"><div className="panel-icon purple"><Sparkles/></div><h3>More tools, one workspace.</h3><p>Use the Text to file and File converter sections in Workspace for the currently implemented conversions. This section will only show tools when their processing is implemented.</p><button className="primary-btn" onClick={()=>setSection('Workspace')}>Back to workspace <ArrowRight size={16}/></button></div></div>}
        <footer><span>© 2026 Generate Easy</span><span>Your ideas deserve more than just words.</span></footer>
      </div>
    </main>
    {notice&&<div className="toast"><CheckCircle2 size={17}/><span>{notice}</span><button onClick={()=>setNotice('')}><X size={15}/></button></div>}
  </div>
}
