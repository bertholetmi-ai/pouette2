import React, { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { Radar, RadarChart, PolarGrid, PolarAngleAxis, PolarRadiusAxis, Tooltip, ResponsiveContainer } from "recharts";

// ---------- Helpers ----------
const LS_KEY = "quickscan-state-v1";
const clamp = (n, min=0, max=1) => Math.min(max, Math.max(min, n));
const percent = (n) => Math.round(clamp(n)*100);

function useScores(schema, responses){
  return useMemo(() => {
    const sections = schema.map((sec) => {
      let answered = 0, weightedSum = 0, maxWeighted = 0;
      for(const q of sec.questions){
        const sel = responses[q.code];
        if (Number.isInteger(sel)) answered++;
        const selScore = Number.isInteger(sel) ? (q.options[sel]?.score ?? 0) : 0;
        const w = q.weight ?? 1;
        weightedSum += (selScore || 0) * w;
        maxWeighted += w;
      }
      const sectionScore = maxWeighted > 0 ? weightedSum / maxWeighted : 0;
      const completion = sec.questions.length ? answered / sec.questions.length : 0;
      return { key: sec.section, title: sec.section, completion, score: sectionScore, weightedSum, maxWeighted };
    });
    const totalWeighted = sections.reduce((a, s) => a + s.weightedSum, 0);
    const totalMax = sections.reduce((a, s) => a + s.maxWeighted, 0);
    return { sections, global: { score: totalMax ? totalWeighted/totalMax : 0, completion: sections.length ? sections.reduce((a,s)=>a+s.completion,0)/sections.length : 0 } };
  }, [schema, responses]);
}

// ---------- UI primitives ----------
const Badge = ({children, className=""}) => <span className={"inline-flex items-center rounded-full px-2 py-0.5 text-xs font-medium border "+className}>{children}</span>;
const Card = ({children, className=""}) => <div className={"rounded-2xl shadow-md border bg-white "+className}>{children}</div>;
const CardHeader = ({title, subtitle, right}) => (
  <div className="flex items-start justify-between gap-3 p-4 border-b">
    <div>
      <h3 className="text-lg font-semibold leading-tight">{title}</h3>
      {subtitle && <p className="text-sm text-gray-500 mt-0.5">{subtitle}</p>}
    </div>
    {right}
  </div>
);
const CardBody = ({children, className=""}) => <div className={"p-4 "+className}>{children}</div>;
const Button = ({children, onClick, variant="primary", disabled, type="button"}) => {
  const base = "inline-flex items-center gap-2 rounded-xl px-4 py-2 text-sm font-medium focus:outline-none focus:ring-2 transition";
  const styles = { primary:"bg-blue-600 text-white hover:bg-blue-700 focus:ring-blue-400 disabled:opacity-50", ghost:"bg-transparent text-gray-700 hover:bg-gray-100 border border-gray-300", subtle:"bg-gray-100 text-gray-800 hover:bg-gray-200" };
  return <button type={type} disabled={disabled} onClick={onClick} className={base+" "+styles[variant]}>{children}</button>;
};
const Progress = ({value}) => (
  <div className="h-2 w-full bg-gray-200 rounded-full overflow-hidden"><div className="h-full bg-blue-600" style={{width:`${clamp(value)*100}%`}}/></div>
);

function RadioGroup({name, options, value, onChange}){
  return (
    <div className="grid gap-2">
      {options.map((opt, idx) => (
        <label key={idx} className={`flex items-start gap-3 rounded-xl border p-3 cursor-pointer hover:bg-blue-50 ${value===idx?"border-blue-500 bg-blue-50":"border-gray-200"}`}>
          <input type="radio" name={name} className="mt-1" checked={value===idx} onChange={() => onChange(idx)} />
          <div>
            <div className="font-medium leading-snug">{opt.label}</div>
            <div className="text-xs text-gray-500">Score relatif: {percent(opt.score)}%</div>
          </div>
        </label>
      ))}
    </div>
  );
}

function SectionNav({schema, scores, current, setCurrent}){
  return (
    <nav className="sticky top-4 flex flex-col gap-2">
      {schema.map((sec, i) => {
        const s = scores.sections[i];
        const active = i===current;
        return (
          <button key={sec.section} onClick={() => setCurrent(i)} className={`text-left rounded-2xl border p-3 transition ${active?"border-blue-600 bg-blue-50":"border-gray-200 hover:bg-gray-50"}`}>
            <div className="flex items-center justify-between">
              <div className="font-semibold truncate">{sec.section}</div>
              <Badge className={active?"border-blue-600 text-blue-700":"border-gray-300 text-gray-600"}>{percent(s.score)}%</Badge>
            </div>
            <div className="mt-2"><Progress value={s.completion}/></div>
            <div className="mt-1 text-xs text-gray-500">{percent(s.completion)}% complété</div>
          </button>
        );
      })}
    </nav>
  );
}

function SummaryRadar({scores}){
  const data = scores.sections.map(s => ({ section: s.title, score: Math.max(5, percent(s.score)) }));
  return (
    <div className="h-80 w-full">
      <ResponsiveContainer width="100%" height="100%">
        <RadarChart data={data} outerRadius="70%">
          <PolarGrid /><PolarAngleAxis dataKey="section" />
          <PolarRadiusAxis angle={30} domain={[0,100]} /><Tooltip />
          <Radar name="Score" dataKey="score" stroke="#2563eb" fill="#3b82f6" fillOpacity={0.4} />
        </RadarChart>
      </ResponsiveContainer>
    </div>
  );
}

function ExportCSV({schema, responses}){
  const makeCSV = () => {
    const rows = [["Section","Code","Question","Réponse","Score(%)","Poids"]];
    for (const sec of schema){
      for (const q of sec.questions){
        const sel = responses[q.code];
        const opt = Number.isInteger(sel) ? q.options[sel] : null;
        rows.push([sec.section, q.code, (q.text||"").replace(/\n/g," ").trim(), opt?.label ?? "", String(percent(opt?.score ?? 0)), String(q.weight ?? 1)]);
      }
    }
    const csv = rows.map(r => r.map(cell => '"' + String(cell).replace(/"/g,'""') + '"').join(",")).join("\n");
    const blob = new Blob(["\ufeff" + csv], {type: "text/csv;charset=utf-8;"});
    const url = URL.createObjectURL(blob); const a = document.createElement("a"); a.href = url; a.download = `quickscan_export_${new Date().toISOString().slice(0,10)}.csv`; document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url);
  };
  return <Button variant="ghost" onClick={makeCSV}>Exporter en CSV</Button>;
}

function ExportPDF({printRef}){
  const onExport = async () => {
    const html2canvas = (await import("html2canvas")).default;
    const { default: jsPDF } = await import("jspdf");
    const el = printRef.current; if(!el) return;
    const canvas = await html2canvas(el, {scale: 2, scrollY: -window.scrollY});
    const imgData = canvas.toDataURL("image/png");
    const pdf = new jsPDF({orientation: "portrait", unit: "pt", format: "a4"});
    const pageWidth = pdf.internal.pageSize.getWidth();
    const pageHeight = pdf.internal.pageSize.getHeight();
    const ratio = Math.min(pageWidth/canvas.width, pageHeight/canvas.height);
    const imgWidth = canvas.width * ratio; const imgHeight = canvas.height * ratio;
    const x = (pageWidth - imgWidth) / 2; const y = 24;
    pdf.text("Rapport QuickScan", 40, 24); pdf.addImage(imgData, "PNG", x, y+8, imgWidth, imgHeight); pdf.save(`quickscan_${new Date().toISOString().slice(0,10)}.pdf`);
  };
  return <Button variant="ghost" onClick={onExport}>Exporter en PDF</Button>;
}

// ---------- App ----------
export default function QuickScanApp(){
  const [schema, setSchema] = useState([]);
  const [current, setCurrent] = useState(0);
  const [responses, setResponses] = useState({});
  const [meta, setMeta] = useState({ client: "", site: "", auteur: "", date: new Date().toISOString().slice(0,10) });
  const [showSummary, setShowSummary] = useState(false);
  const printRef = useRef(null);

  async function importExcel(file){
    const data = await file.arrayBuffer();
    const wb = XLSX.read(data);
    const exclude = new Set(["CHART","CHART (2)"]);
    const codeRe = /^[A-Za-z]{1,8}\d{1,2}$/;
    const nextSchema = [];
    for(const name of wb.SheetNames){
      if(exclude.has(name)) continue;
      const ws = wb.Sheets[name];
      const rows = XLSX.utils.sheet_to_json(ws, {header:1, defval:""});
      const sec = { section: name.replace(/_/g," ").replace(/\b\w/g, c=>c.toUpperCase()), questions: [] };
      for(let i=0;i<rows.length;i++){
        const row = rows[i];
        const code = String(row[0]||"").trim();
        if(codeRe.test(code)){
          let text = String((row[2]||row[3]||row[1]||``)).trim();
          if(!text) text = `Question ${code}`;
          let weight = 1;
          if (i+1<rows.length){
            const w = rows[i+1][0];
            if(typeof w === 'number') weight = w;
            if(typeof w === 'string' && /^\d+(\.\d+)?$/.test(w)) weight = parseFloat(w);
          }
          sec.questions.push({ code, text, weight, options:[
            {label:"Non / Absent", score:0},
            {label:"Partiel / En cours", score:0.5},
            {label:"Oui / Conforme", score:1},
          ]});
        }
      }
      if(sec.questions.length) nextSchema.push(sec);
    }
    if(!nextSchema.length){ alert("Aucune question détectée. Vérifie le modèle Excel."); return; }
    setSchema(nextSchema); setCurrent(0); setResponses({}); setShowSummary(false);
  }

  useEffect(() => {
    try{ const saved = JSON.parse(localStorage.getItem(LS_KEY) || "null"); if (saved){ setResponses(saved.responses||{}); setMeta(saved.meta||meta); setSchema(saved.schema||[]); } }catch{}
  }, []);
  useEffect(() => { localStorage.setItem(LS_KEY, JSON.stringify({responses, meta, schema})); }, [responses, meta, schema]);

  const scores = useScores(schema, responses);
  const section = schema[current] || {section:"", questions:[]};
  const answer = (code, idx) => setResponses(prev => ({...prev, [code]: idx }));
  const next = () => setCurrent(i => Math.min(i+1, Math.max(schema.length-1,0)));
  const prev = () => setCurrent(i => Math.max(i-1, 0));
  const resetAll = () => { if(confirm("Tout réinitialiser ?")){ setResponses({}); setShowSummary(false);} };

  return (
    <div className="min-h-screen bg-gray-50">
      <header className="sticky top-0 z-20 border-b bg-white/80 backdrop-blur">
        <div className="mx-auto max-w-7xl px-4 py-3 flex items-center gap-4">
          <div className="flex-1">
            <h1 className="text-xl font-semibold tracking-tight">QuickScan – Sécurité (FR)</h1>
            <p className="text-xs text-gray-500">Design interactif • Sauvegarde locale • Import Excel • Export PDF/CSV • Radar des scores</p>
          </div>
          <div className="hidden sm:flex items-center gap-2">
            <Badge className="border-blue-600 text-blue-700">Score global: {percent(scores.global.score)}%</Badge>
            <Badge className="border-gray-300 text-gray-600">Avancement: {percent(scores.global.completion)}%</Badge>
          </div>
          <div className="flex items-center gap-2">
            <Button variant="subtle" onClick={()=>setShowSummary(false)}>Formulaire</Button>
            <Button variant="primary" onClick={()=>setShowSummary(true)}>Synthèse</Button>
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-7xl px-4 py-6 grid grid-cols-1 lg:grid-cols-[280px_1fr] gap-6">
        <aside>
          <Card>
            <CardHeader title="Sections" right={<div className="hidden sm:block w-40"/>} />
            <CardBody>
              {schema.length ? <SectionNav schema={schema} scores={scores} current={current} setCurrent={setCurrent} /> : <p className="text-sm text-gray-500">Importe le fichier Excel pour charger les sections.</p>}
            </CardBody>
          </Card>
          <div className="mt-4 grid grid-cols-2 gap-2">
            <Button variant="ghost" onClick={prev}>Précédent</Button>
            <Button variant="primary" onClick={next}>Suivant</Button>
            <Button variant="ghost" onClick={resetAll}>Réinitialiser</Button>
          </div>
        </aside>

        <section className="flex flex-col gap-6">
          {!showSummary && (
            <Card>
              <CardHeader title="Informations générales" subtitle="Ces champs apparaîtront sur les exports" right={<Badge className="border-gray-300 text-gray-600">{schema.reduce((a,s)=>a+s.questions.length,0)} questions</Badge>} />
              <CardBody>
                <div className="grid sm:grid-cols-2 lg:grid-cols-4 gap-4">
                  <div><label className="text-sm text-gray-600">Client</label><input value={meta.client} onChange={e=>setMeta(m=>({...m, client:e.target.value}))} className="mt-1 w-full rounded-xl border border-gray-300 px-3 py-2 focus:ring-2 focus:ring-blue-400" placeholder="Nom du client"/></div>
                  <div><label className="text-sm text-gray-600">Site</label><input value={meta.site} onChange={e=>setMeta(m=>({...m, site:e.target.value}))} className="mt-1 w-full rounded-xl border border-gray-300 px-3 py-2 focus:ring-2 focus:ring-blue-400" placeholder="Adresse / site"/></div>
                  <div><label className="text-sm text-gray-600">Auteur</label><input value={meta.auteur} onChange={e=>setMeta(m=>({...m, auteur:e.target.value}))} className="mt-1 w-full rounded-xl border border-gray-300 px-3 py-2 focus:ring-2 focus:ring-blue-400" placeholder="Votre nom"/></div>
                  <div><label className="text-sm text-gray-600">Date</label><input type="date" value={meta.date} onChange={e=>setMeta(m=>({...m, date:e.target.value}))} className="mt-1 w-full rounded-xl border border-gray-300 px-3 py-2 focus:ring-2 focus:ring-blue-400"/></div>
                </div>
                <div className="mt-4 p-3 rounded-xl border bg-gray-50">
                  <div className="text-sm font-medium mb-2">Importer un modèle Excel (.xlsx)</div>
                  <input type="file" accept=".xlsx" onChange={(e)=>{const f=e.target.files?.[0]; if(f) importExcel(f);}} />
                  <p className="text-xs text-gray-500 mt-1">Sélectionne le fichier “2020 Quick Scan SERIS Security Template FR.xlsx”.</p>
                </div>
              </CardBody>
            </Card>
          )}

          {!showSummary && schema.length>0 && (
            <Card>
              <CardHeader title={(schema[current]||{}).section || "Section"} subtitle={`${(schema[current]||{questions:[]}).questions.length} questions`} right={<div className="text-right"><div className="text-sm font-medium">Score section</div><div className="text-2xl font-semibold text-blue-700">{percent(scores.sections[current].score)}%</div></div>} />
              <CardBody>
                <div className="space-y-6">
                  {(schema[current]||{questions:[]}).questions.map((q) => (
                    <div key={q.code} className="rounded-2xl border p-4">
                      <div className="flex items-start justify-between gap-3">
                        <div><div className="text-sm text-gray-500">{q.code} • Poids {q.weight ?? 1}</div><h4 className="text-base font-semibold mt-0.5">{q.text}</h4></div>
                        {Number.isInteger(responses[q.code]) && (<Badge className="border-blue-600 text-blue-700">{percent(q.options[responses[q.code]]?.score || 0)}%</Badge>)}
                      </div>
                      <div className="mt-3"><RadioGroup name={q.code} options={q.options} value={responses[q.code]} onChange={(val)=>setResponses(prev=>({...prev, [q.code]:val}))} /></div>
                    </div>
                  ))}
                </div>
                <div className="mt-6 flex items-center justify-between">
                  <div className="w-1/2"><Progress value={scores.sections[current].completion}/></div>
                  <div className="flex gap-2">
                    <Button variant="ghost" onClick={prev}>Précédent</Button>
                    <Button variant="primary" onClick={next}>Suivant</Button>
                    <Button variant="subtle" onClick={()=>setShowSummary(true)}>Voir la synthèse</Button>
                  </div>
                </div>
              </CardBody>
            </Card>
          )}

          {showSummary && (
            <div className="space-y-6" ref={printRef}>
              <Card>
                <CardHeader title="Synthèse" subtitle="Aperçu global de votre QuickScan" right={<div className="text-right"><div className="text-sm font-medium">Score global</div><div className="text-2xl font-semibold text-blue-700">{percent(scores.global.score)}%</div></div>} />
                <CardBody>
                  <div className="grid md:grid-cols-2 gap-6">
                    <div>
                      <div className="grid grid-cols-2 gap-4 text-sm">
                        <div><span className="text-gray-500">Client</span><div className="font-medium">{meta.client || "—"}</div></div>
                        <div><span className="text-gray-500">Site</span><div className="font-medium">{meta.site || "—"}</div></div>
                        <div><span className="text-gray-500">Auteur</span><div className="font-medium">{meta.auteur || "—"}</div></div>
                        <div><span className="text-gray-500">Date</span><div className="font-medium">{meta.date}</div></div>
                      </div>
                      <div className="mt-6">
                        <h4 className="font-semibold mb-2">Détails par section</h4>
                        <div className="grid sm:grid-cols-2 gap-3">
                          {scores.sections.map((s, i) => (
                            <div key={i} className="rounded-xl border p-3">
                              <div className="flex items-center justify-between">
                                <div className="font-medium truncate mr-3">{s.title}</div>
                                <Badge className="border-blue-600 text-blue-700">{percent(s.score)}%</Badge>
                              </div>
                              <div className="mt-2"><Progress value={s.score}/></div>
                              <div className="text-xs text-gray-500 mt-1">{percent(s.completion)}% complété</div>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>
                    <div><SummaryRadar scores={scores}/></div>
                  </div>
                </CardBody>
              </Card>

              <Card>
                <CardHeader title="Tableau des réponses" subtitle="Exportez vos résultats ou revenez au formulaire pour compléter" right={<div className="flex gap-2"><ExportCSV schema={schema} responses={responses}/><ExportPDF printRef={printRef}/></div>} />
                <CardBody>
                  <div className="overflow-auto">
                    <table className="min-w-full text-sm">
                      <thead><tr className="text-left bg-gray-100"><th className="px-3 py-2">Section</th><th className="px-3 py-2">Code</th><th className="px-3 py-2">Question</th><th className="px-3 py-2">Réponse</th><th className="px-3 py-2">Score</th><th className="px-3 py-2">Poids</th></tr></thead>
                      <tbody>
                        {schema.map((sec) => sec.questions.map((q) => {
                          const sel = responses[q.code]; const opt = Number.isInteger(sel) ? q.options[sel] : null;
                          return (<tr key={q.code} className="border-b">
                            <td className="px-3 py-2 align-top text-gray-600">{sec.section}</td>
                            <td className="px-3 py-2 align-top font-medium">{q.code}</td>
                            <td className="px-3 py-2 align-top max-w-3xl">{q.text}</td>
                            <td className="px-3 py-2 align-top">{opt?.label || <span className="text-gray-400">—</span>}</td>
                            <td className="px-3 py-2 align-top">{percent(opt?.score || 0)}%</td>
                            <td className="px-3 py-2 align-top">{q.weight ?? 1}</td>
                          </tr>);
                        }))}
                      </tbody>
                    </table>
                  </div>
                </CardBody>
              </Card>
            </div>
          )}
        </section>
      </main>
      <footer className="py-8"/>
    </div>
  );
}
