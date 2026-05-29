/**
 * Aplicação Unificada: Consolidado TMS x SAP + Conversor VTEX
 * Combina os dois módulos em uma única interface com navegação por abas.
 */

import { useState, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import {
  Table as TableIcon,
  Download,
  Trash2,
  FileText,
  CheckCircle2,
  AlertCircle,
  Search,
  FileSpreadsheet,
  Layers,
  Clipboard,
  UploadCloud,
  Sliders,
  Database,
  TrendingUp,
  Compass,
  Clock,
  DollarSign,
  Columns,
  RefreshCw,
  BookOpen,
  ChevronDown,
  ChevronUp,
  FileDown,
  AlertTriangle,
  Plus,
  Trash2 as TrashIcon,
  Grid,
  ChevronLeft,
  ChevronRight,
  Sparkles,
  Package,
  ArrowRight,
} from 'lucide-react';

// ─────────────────────────────────────────────
// TYPES (VTEX module)
// ─────────────────────────────────────────────
interface WeightRange { colIdx: number; label: string; weightKg: number; start: number; end: number; }
interface SpreadsheetMapping {
  sheetName: string; headerRowIndex: number; zipCodeStartCol: number; zipCodeEndCol: number;
  prazoCol: number; excedenteCol: number; grisCol: number | null; seguroCol: number | null; weightCols: number[];
}
interface VtexShippingRow {
  index: number; zipCodeStart: string; zipCodeEnd: string; polygonName: string;
  weightStart: number; weightEnd: number; absoluteMoneyCost: number; pricePercent: number;
  priceByExtraWeight: number; maxVolume: number; timeCost: number; country: string; minimumValueInsurance: number;
}
interface ConversionStats {
  totalPreparedRows: number; totalGeneratedRows: number; uniqueZipsCount: number;
  maxWeightKg: number; averageCost: number; timeRangeMin: number; timeRangeMax: number;
}

// ─────────────────────────────────────────────
// TMS TYPES
// ─────────────────────────────────────────────
interface DataRecord { id: string; date: string; value: number; docId: string; status: string; type: string; hash: string; }

// ─────────────────────────────────────────────
// VTEX UTILS
// ─────────────────────────────────────────────
const DEFAULT_WEIGHTS_KG = [0.25,0.5,0.75,1,2,3,4,5,6,7,8,9,10,15,20,25,30,50,100,200];

function formatCep(val: any): string {
  if (val === null || val === undefined) return '';
  const digits = String(val).replace(/\D/g,'').padStart(8,'0');
  if (digits.length === 8) return `${digits.slice(0,5)}-${digits.slice(5)}`;
  return digits;
}

function detectSpreadsheetDetails(sheetNames: string[], workbook: XLSX.WorkBook): { suggestedMapping: SpreadsheetMapping } {
  let suggestedSheet = sheetNames[0];
  const preferredSheet = sheetNames.find(n => n.includes('2.5'));
  if (preferredSheet) suggestedSheet = preferredSheet;
  const sheet = workbook.Sheets[suggestedSheet];
  const rows = XLSX.utils.sheet_to_json<any[]>(sheet, { header: 1 });
  let bestRowIndex = 3, bestScore = -1;
  for (let rIdx = 0; rIdx < Math.min(rows.length, 15); rIdx++) {
    const row = rows[rIdx];
    if (!Array.isArray(row)) continue;
    let score = 0;
    row.forEach(cell => {
      const v = String(cell||'').toLowerCase().trim();
      if (v.includes('cep')||(v.includes('inicial')||v.includes('zip'))) score+=5;
      if (v.includes('final')||v.includes('fim')) score+=5;
      if (v.includes('prazo')||v.includes('entrega')||v.includes('dias')) score+=4;
      if (v.includes('excedente')||v.includes('extra')||v.includes('adicional')) score+=3;
      if (v.includes('gris')) score+=3;
      if (v.includes('seguro')||v.includes('ad valorem')||v.includes('advalorem')) score+=3;
      const parsed = parseFloat(v);
      if (!isNaN(parsed) && parsed>0 && parsed<=500) score+=2;
    });
    if (score > bestScore) { bestScore = score; bestRowIndex = rIdx; }
  }
  const headerList = rows[bestRowIndex] || [];
  let zipCodeStartCol=8, zipCodeEndCol=9, prazoCol=10, excedenteCol=30, grisCol:number|null=null, seguroCol:number|null=null;
  headerList.forEach((cell, index) => {
    const v = String(cell||'').toLowerCase().trim();
    if (v.includes('cep')&&(v.includes('inicial')||v.includes('inicio')||v.includes('início')||v.includes('start'))) zipCodeStartCol=index;
    else if (v.includes('cep')&&(v.includes('final')||v.includes('fim')||v.includes('end'))) zipCodeEndCol=index;
    else if (v==='prazo'||v.includes('prazo de entrega')||v.includes('timecost')) prazoCol=index;
    else if (v.includes('excedente')||v.includes('extra')||v.includes('adicional')) excedenteCol=index;
    else if (v.includes('gris')) grisCol=index;
    else if (v.includes('seguro')||v.includes('advalorem')||v.includes('ad valorem')||v.includes('ad-valorem')) seguroCol=index;
  });
  const weightCols: number[] = [];
  DEFAULT_WEIGHTS_KG.forEach(wKg => {
    for (let cIdx=0; cIdx<headerList.length; cIdx++) {
      const parsed = parseFloat(String(headerList[cIdx]||'').replace(',','.'));
      if (!isNaN(parsed)&&Math.abs(parsed-wKg)<0.001) { weightCols.push(cIdx); break; }
    }
  });
  if (weightCols.length===0) {
    headerList.forEach((cell,index) => {
      const parsed = parseFloat(String(cell||'').replace(',','.'));
      if (!isNaN(parsed)&&parsed>0&&parsed<=500) weightCols.push(index);
    });
    weightCols.sort((a,b)=>parseFloat(String(headerList[a]).replace(',','.'))-parseFloat(String(headerList[b]).replace(',','.')));
  }
  return { suggestedMapping: { sheetName:suggestedSheet, headerRowIndex:bestRowIndex, zipCodeStartCol, zipCodeEndCol, prazoCol, excedenteCol, grisCol, seguroCol, weightCols }};
}

function processIntelipostToVtex(workbook: XLSX.WorkBook, mapping: SpreadsheetMapping, weightsConfig: number[]): { vtexRows: VtexShippingRow[]; stats: ConversionStats } {
  const sheet = workbook.Sheets[mapping.sheetName];
  if (!sheet) throw new Error(`Planilha "${mapping.sheetName}" não encontrada.`);
  const rows = XLSX.utils.sheet_to_json<any[]>(sheet, { header: 1 });
  const headerList = rows[mapping.headerRowIndex] || [];
  const weightRanges: WeightRange[] = [];
  let lastWeightEndGrams = 0;
  weightsConfig.forEach(wKg => {
    let matchedColIdx = -1;
    for (let cIdx=0; cIdx<headerList.length; cIdx++) {
      const parsed = parseFloat(String(headerList[cIdx]||'').replace(',','.'));
      if (!isNaN(parsed)&&Math.abs(parsed-wKg)<0.001) { matchedColIdx=cIdx; break; }
    }
    if (matchedColIdx!==-1) {
      const currentEndGrams = Math.round(wKg*1000);
      const startGrams = lastWeightEndGrams===0 ? 0 : lastWeightEndGrams+1;
      weightRanges.push({ colIdx:matchedColIdx, label:`${wKg} KG`, weightKg:wKg, start:startGrams, end:currentEndGrams });
      lastWeightEndGrams = currentEndGrams;
    }
  });
  if (weightRanges.length===0&&mapping.weightCols.length>0) {
    mapping.weightCols.forEach(colIdx => {
      const val = parseFloat(String(headerList[colIdx]||'').replace(',','.'));
      if (!isNaN(val)) {
        const currentEndGrams = Math.round(val*1000);
        const startGrams = lastWeightEndGrams===0?0:lastWeightEndGrams+1;
        weightRanges.push({ colIdx, label:`${val} KG`, weightKg:val, start:startGrams, end:currentEndGrams });
        lastWeightEndGrams = currentEndGrams;
      }
    });
  }
  const vtexRows: VtexShippingRow[] = [];
  const startRow = mapping.headerRowIndex+1;
  const uniqueZips = new Set<string>();
  let totalCostSum=0, maxWeightKg=0, minTime=Infinity, maxTime=-Infinity, outRowCounter=1;
  for (let rIdx=startRow; rIdx<rows.length; rIdx++) {
    const row = rows[rIdx];
    if (!row||row.length===0) continue;
    const zipStartRaw = row[mapping.zipCodeStartCol];
    const zipEndRaw = row[mapping.zipCodeEndCol];
    if (zipStartRaw===null||zipStartRaw===undefined||String(zipStartRaw).trim()==='') continue;
    if (zipEndRaw===null||zipEndRaw===undefined||String(zipEndRaw).trim()==='') continue;
    const zipStart = formatCep(zipStartRaw);
    const zipEnd = formatCep(zipEndRaw);
    uniqueZips.add(zipStart); uniqueZips.add(zipEnd);
    const rawPrazo = parseInt(String(row[mapping.prazoCol]||'0').replace(/\D/g,''),10);
    const prazo = isNaN(rawPrazo)?1:rawPrazo;
    if (prazo<minTime) minTime=prazo;
    if (prazo>maxTime) maxTime=prazo;
    const rawExcedente = parseFloat(String(row[mapping.excedenteCol]||'0').replace(',','.'));
    const valorExcedente = isNaN(rawExcedente)?0:rawExcedente;
    let grisValue=0, seguroValue=0;
    if (mapping.grisCol!==null&&mapping.grisCol!==undefined) {
      const parsedGris = parseFloat(String(row[mapping.grisCol]||'0').replace(',','.'));
      grisValue = isNaN(parsedGris)?0:parsedGris;
    }
    if (mapping.seguroCol!==null&&mapping.seguroCol!==undefined) {
      const parsedSeguro = parseFloat(String(row[mapping.seguroCol]||'0').replace(',','.'));
      seguroValue = isNaN(parsedSeguro)?0:parsedSeguro;
    }
    const pricePercent = grisValue+seguroValue;
    weightRanges.forEach(r => {
      const rawCost = row[r.colIdx];
      if (rawCost===null||rawCost===undefined||String(rawCost).trim()==='') return;
      const cost = parseFloat(String(rawCost).replace(',','.'));
      if (isNaN(cost)) return;
      totalCostSum+=cost;
      if (r.weightKg>maxWeightKg) maxWeightKg=r.weightKg;
      vtexRows.push({ index:outRowCounter++, zipCodeStart:zipStart, zipCodeEnd:zipEnd, polygonName:'', weightStart:r.start, weightEnd:r.end, absoluteMoneyCost:cost, pricePercent, priceByExtraWeight:valorExcedente, maxVolume:9999999, timeCost:prazo, country:'BRA', minimumValueInsurance:0 });
    });
  }
  const totalPreparedRows = rows.length-startRow;
  const totalGeneratedRows = vtexRows.length;
  const averageCost = totalGeneratedRows>0?(totalCostSum/totalGeneratedRows):0;
  return { vtexRows, stats: { totalPreparedRows, totalGeneratedRows, uniqueZipsCount:uniqueZips.size, maxWeightKg, averageCost, timeRangeMin:minTime===Infinity?0:minTime, timeRangeMax:maxTime===-Infinity?0:maxTime }};
}

function exportToVtexExcel(vtexRows: VtexShippingRow[]): { blob: Blob; filename: string } {
  const headerVtex = [
    [null,'Necessário preenchimento',null,null,null,null,null,null,null,null,null,null,null],
    [null,'Não necessário o preenchimento',null,null,null,null,null,null,null,null,null,null,null],
    [null,null,null,null,null,null,null,null,null,null,null,null,null],
    [null,'RANGE CEP - INICIO','RANGE CEP - FIM',null,'PESO INICIAL','PESO FINAL','FRETE POR PESO','GRIS+ADV','PESO EXCEDENTE','VOLUME MAXIMO','PRAZO ENTREGA',null,'MIN. VALOR POR NOTA'],
    [null,'ZipCodeStart','ZipCodeEnd','PolygonName','WeightStart','WeightEnd','AbsoluteMoneyCost','PricePercent','PriceByExtraWeight','MaxVolume','TimeCost','Country','MinimumValueInsurance']
  ];
  const dataRows = vtexRows.map(row=>[null,row.zipCodeStart,row.zipCodeEnd,row.polygonName,row.weightStart,row.weightEnd,row.absoluteMoneyCost,row.pricePercent,row.priceByExtraWeight,row.maxVolume,row.timeCost,row.country,row.minimumValueInsurance]);
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([...headerVtex,...dataRows]);
  ws['!cols']=[{wch:5},{wch:18},{wch:18},{wch:15},{wch:12},{wch:12},{wch:18},{wch:12},{wch:18},{wch:15},{wch:15},{wch:10},{wch:22}];
  XLSX.utils.book_append_sheet(wb,ws,'Sheet1');
  const fileBuffer = XLSX.write(wb,{bookType:'xlsx',type:'array'});
  const blob = new Blob([fileBuffer],{type:'application/octet-stream'});
  return { blob, filename:`planilha_vtex_fretes_${new Date().toISOString().slice(0,10)}.xlsx` };
}

// ─────────────────────────────────────────────
// TMS x SAP MODULE
// ─────────────────────────────────────────────
const SAMPLE_TMS = "2026-03-19 8.969999999999999 300420 0 NFSe C250CCD56 | 2026-03-19 6.859999999999999 301104 0 NFSe 7E36179BD | 2026-03-20 12.059999999999999 301918 0 NFSe CC7012531";

function TMSModule() {
  const [inputText, setInputText] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [copied, setCopied] = useState(false);
  const [activeTab, setActiveTab] = useState<'tabela'|'download'>('tabela');

  const formatDateBR = (d: string) => {
    if (!d||d==='-') return '-';
    const p = d.split('-');
    return p.length===3 ? `${p[2]}/${p[1]}/${p[0]}` : d;
  };

  const data = useMemo<DataRecord[]>(() => {
    if (!inputText.trim()) return [];
    return inputText.split('|').map(p=>p.trim()).filter(p=>p.length>0).map((part,i) => {
      const parts = part.split(/\s+/);
      return { id:`r-${i}`, date:formatDateBR(parts[0]||'-'), value:parseFloat(parts[1])||0, docId:parts[2]||'-', status:parts[3]||'-', type:parts[4]||'-', hash:parts[5]||'-' };
    });
  }, [inputText]);

  const filteredData = useMemo(() => data.filter(r =>
    r.date.toLowerCase().includes(searchQuery.toLowerCase()) ||
    r.docId.toLowerCase().includes(searchQuery.toLowerCase()) ||
    r.hash.toLowerCase().includes(searchQuery.toLowerCase()) ||
    r.type.toLowerCase().includes(searchQuery.toLowerCase())
  ), [data, searchQuery]);

  const stats = useMemo(() => ({ total: data.length, totalValue: data.reduce((s,r)=>s+r.value,0) }), [data]);

  const handleCopyCsv = () => {
    const headers = ['Data','Valor','ID Documento','Status','Tipo','Hash/Chave'];
    const rows = data.map(r=>[r.date,r.value.toString(),r.docId,r.status,r.type,r.hash].join(';'));
    navigator.clipboard.writeText([headers.join(';'),...rows].join('\n'));
    setCopied(true);
    setTimeout(()=>setCopied(false),2000);
  };

  const handleDownloadExcel = () => {
    const wsData = data.map(r=>({'Data':r.date,'Valor':r.value,'ID Documento':r.docId,'Status':r.status,'Tipo':r.type,'Hash / Chave':r.hash}));
    const ws = XLSX.utils.json_to_sheet(wsData);
    ws['!cols']=[{wch:12},{wch:10},{wch:15},{wch:8},{wch:8},{wch:30}];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb,ws,'Consolidado');
    XLSX.writeFile(wb,'consolidado_tms_sap.xlsx');
  };

  return (
    <div className="space-y-6">
      {/* Stats */}
      <div className="grid grid-cols-2 gap-4">
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
          <div className="text-xs font-medium text-slate-500 uppercase tracking-wider">Total Registros</div>
          <div className="mt-1 flex items-baseline gap-1">
            <span className="text-2xl font-bold text-slate-900">{stats.total}</span>
            <span className="text-xs text-slate-400">ítens</span>
          </div>
        </div>
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
          <div className="text-xs font-medium text-slate-500 uppercase tracking-wider">Valor Acumulado</div>
          <div className="mt-1">
            <span className="text-xl font-bold text-slate-900">
              {new Intl.NumberFormat('pt-BR',{style:'currency',currency:'BRL'}).format(stats.totalValue)}
            </span>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        {/* Input */}
        <section className="lg:col-span-5">
          <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
            <div className="border-b border-slate-100 bg-slate-50/50 px-6 py-4">
              <h2 className="flex items-center gap-2 text-sm font-semibold text-slate-700">
                <FileText size={18} className="text-indigo-500" />
                Entrada de Dados Brutos
              </h2>
            </div>
            <div className="p-6">
              <textarea
                className="h-56 w-full resize-none rounded-xl border border-slate-200 bg-white p-4 text-sm font-mono text-slate-700 placeholder:text-slate-400 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 outline-none transition-all"
                placeholder="Cole aqui os dados separados por | ..."
                value={inputText}
                onChange={e=>setInputText(e.target.value)}
              />
              <div className="mt-3 flex gap-2">
                <button onClick={()=>setInputText(SAMPLE_TMS)} className="rounded-lg px-3 py-1.5 text-sm font-medium text-slate-600 hover:bg-slate-100 border border-slate-200">
                  Carregar Exemplo
                </button>
                <button onClick={()=>{setInputText('');setSearchQuery('');}} className="flex items-center gap-1.5 rounded-lg border border-slate-200 px-3 py-1.5 text-sm font-medium text-slate-600 hover:text-red-600 hover:bg-red-50">
                  <Trash2 size={14} /> Limpar
                </button>
              </div>
              <p className="mt-3 text-xs text-slate-500">Dados separados por pipe (|) são processados automaticamente.</p>
            </div>
          </div>
        </section>

        {/* Results */}
        <section className="lg:col-span-7 flex flex-col space-y-4">
          <div className="flex items-center gap-1 rounded-xl bg-slate-200/50 p-1 self-start">
            {(['tabela','download'] as const).map(tab=>(
              <button key={tab} onClick={()=>setActiveTab(tab)}
                className={`flex items-center gap-2 rounded-lg px-4 py-2 text-sm font-semibold transition-all ${activeTab===tab?'bg-white text-indigo-600 shadow-sm':'text-slate-600 hover:text-slate-900'}`}>
                {tab==='tabela'?<TableIcon size={16}/>:<Download size={16}/>}
                {tab==='tabela'?'Tabela':'Download'}
              </button>
            ))}
          </div>

          {activeTab==='tabela' ? (
            <div className="flex flex-col space-y-4">
              <div className="relative">
                <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={18}/>
                <input type="text" placeholder="Filtrar por ID, Hash ou Data..." className="w-full rounded-xl border border-slate-200 bg-white py-2.5 pl-10 pr-4 text-sm outline-none focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20" value={searchQuery} onChange={e=>setSearchQuery(e.target.value)}/>
              </div>
              <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm min-h-[300px]">
                <div className="overflow-x-auto">
                  <table className="w-full text-left text-sm">
                    <thead className="bg-slate-50/90 border-b border-slate-200">
                      <tr>
                        {['Data','Valor','ID Documento','Tipo','Hash/Chave'].map(h=>(
                          <th key={h} className="px-5 py-4 font-semibold text-slate-700">{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredData.length>0 ? filteredData.map(record=>(
                        <tr key={record.id} className="hover:bg-slate-50 transition-colors">
                          <td className="whitespace-nowrap px-5 py-3 font-medium text-slate-600">{record.date}</td>
                          <td className="whitespace-nowrap px-5 py-3 font-bold text-slate-900">{record.value.toLocaleString('pt-BR',{minimumFractionDigits:2})}</td>
                          <td className="whitespace-nowrap px-5 py-3"><span className="rounded-md bg-slate-100 px-2 py-1 font-mono text-xs text-slate-600">{record.docId}</span></td>
                          <td className="whitespace-nowrap px-5 py-3"><span className="inline-flex items-center rounded-full bg-emerald-50 px-2 py-0.5 text-xs font-medium text-emerald-700">{record.type}</span></td>
                          <td className="whitespace-nowrap px-5 py-3 font-mono text-xs text-slate-400">{record.hash}</td>
                        </tr>
                      )) : (
                        <tr><td colSpan={5} className="py-16 text-center">
                          <div className="flex flex-col items-center gap-3">
                            <div className="flex h-14 w-14 items-center justify-center rounded-full bg-slate-50 text-slate-300">
                              {inputText?<AlertCircle size={28}/>:<Clipboard size={28}/>}
                            </div>
                            <p className="text-slate-400 text-sm">{inputText?'Nenhum resultado encontrado.':'Aguardando entrada de dados.'}</p>
                          </div>
                        </td></tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          ) : (
            <div className="rounded-2xl border border-slate-200 bg-white p-8 shadow-sm">
              <div className="flex flex-col items-center text-center space-y-6">
                <div className="flex h-16 w-16 items-center justify-center rounded-full bg-indigo-50 text-indigo-600">
                  <Layers size={32}/>
                </div>
                <div>
                  <h3 className="text-lg font-bold text-slate-900">Exportar Consolidado</h3>
                  <p className="mt-1 text-sm text-slate-500">Escolha o formato para baixar os dados processados.</p>
                </div>
                <div className="grid w-full grid-cols-1 gap-4 sm:grid-cols-2">
                  <button onClick={handleDownloadExcel} disabled={data.length===0}
                    className="flex flex-col items-center gap-3 rounded-2xl border-2 border-slate-100 p-6 transition-all hover:border-emerald-500 hover:bg-emerald-50/50 disabled:opacity-50 disabled:pointer-events-none group">
                    <div className="flex h-12 w-12 items-center justify-center rounded-xl bg-emerald-100 text-emerald-600 transition-transform group-hover:scale-110">
                      <FileSpreadsheet size={24}/>
                    </div>
                    <div className="text-center">
                      <div className="font-bold text-slate-900">Microsoft Excel</div>
                      <div className="text-xs text-slate-500">Arquivo .xlsx nativo</div>
                    </div>
                  </button>
                  <button onClick={handleCopyCsv} disabled={data.length===0}
                    className="flex flex-col items-center gap-3 rounded-2xl border-2 border-slate-100 p-6 transition-all hover:border-indigo-500 hover:bg-indigo-50/50 disabled:opacity-50 disabled:pointer-events-none group">
                    <div className="flex h-12 w-12 items-center justify-center rounded-xl bg-indigo-100 text-indigo-600 transition-transform group-hover:scale-110">
                      {copied?<CheckCircle2 size={24}/>:<Clipboard size={24}/>}
                    </div>
                    <div className="text-center">
                      <div className="font-bold text-slate-900">{copied?'Copiado!':'Copiar CSV'}</div>
                      <div className="text-xs text-slate-500">Separador ponto e vírgula</div>
                    </div>
                  </button>
                </div>
                <div className="w-full rounded-xl bg-slate-50 p-4 text-left">
                  <p className="text-xs font-bold text-slate-700 uppercase tracking-wider mb-2 flex items-center gap-1.5"><AlertCircle size={14}/>Informações</p>
                  <ul className="space-y-1 text-xs text-slate-500 list-disc pl-4">
                    <li>Excel com colunas formatadas e larguras ajustadas.</li>
                    <li>CSV ideal para sistemas legados (separador ;).</li>
                    <li>Data convertida para padrão brasileiro (DD/MM/AAAA).</li>
                    <li>Total de {stats.total} registros prontos para exportação.</li>
                  </ul>
                </div>
              </div>
            </div>
          )}
        </section>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────
// VTEX MODULE
// ─────────────────────────────────────────────
function VTEXModule() {
  const [workbook, setWorkbook] = useState<XLSX.WorkBook|null>(null);
  const [loadedFileName, setLoadedFileName] = useState<string|null>(null);
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [mapping, setMapping] = useState<SpreadsheetMapping|null>(null);
  const [weightsConfig, setWeightsConfig] = useState<number[]>(DEFAULT_WEIGHTS_KG);
  const [conversionError, setConversionError] = useState<string|null>(null);
  const [showGuide, setShowGuide] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [isDragActive, setIsDragActive] = useState(false);
  const [uploadError, setUploadError] = useState<string|null>(null);
  const [showRowInspector, setShowRowInspector] = useState(false);
  const [newWeightStr, setNewWeightStr] = useState('');
  const [searchTerm, setSearchTerm] = useState('');
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState(15);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const processFile = (file: File) => {
    if (!file.name.endsWith('.xlsx')&&!file.name.endsWith('.xls')) {
      setUploadError('Por favor, envie apenas arquivos .xlsx ou .xls');
      return;
    }
    setUploadError(null);
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const wb = XLSX.read(data,{type:'array'});
        setLoadedFileName(file.name);
        setWorkbook(wb);
        setSheetNames(wb.SheetNames);
        const { suggestedMapping } = detectSpreadsheetDetails(wb.SheetNames, wb);
        setMapping(suggestedMapping);
        setConversionError(null);
      } catch { setUploadError('Erro ao ler a planilha. Verifique se o arquivo não está corrompido.'); }
    };
    reader.readAsArrayBuffer(file);
  };

  const conversionResult = useMemo(() => {
    if (!workbook||!mapping) return null;
    try { const r = processIntelipostToVtex(workbook,mapping,weightsConfig); setConversionError(null); return r; }
    catch (err: any) { setConversionError(err?.message||'Erro inesperado na transformação'); return null; }
  }, [workbook,mapping,weightsConfig]);

  const filteredRows = useMemo(() => {
    setCurrentPage(1);
    if (!conversionResult) return [];
    if (!searchTerm.trim()) return conversionResult.vtexRows;
    const clean = searchTerm.replace(/\D/g,'');
    return conversionResult.vtexRows.filter(r=>r.zipCodeStart.replace(/\D/g,'').includes(clean)||r.zipCodeEnd.replace(/\D/g,'').includes(clean));
  }, [conversionResult,searchTerm]);

  const totalPages = Math.ceil(filteredRows.length/pageSize)||1;
  const paginatedRows = useMemo(()=>filteredRows.slice((currentPage-1)*pageSize,(currentPage-1)*pageSize+pageSize),[filteredRows,currentPage,pageSize]);

  const handleReset = () => { setWorkbook(null); setLoadedFileName(null); setSheetNames([]); setMapping(null); setWeightsConfig(DEFAULT_WEIGHTS_KG); setConversionError(null); setUploadError(null); };

  const handleExport = () => {
    if (!conversionResult||conversionResult.vtexRows.length===0) return;
    setIsExporting(true);
    setTimeout(()=>{
      try {
        const { blob, filename } = exportToVtexExcel(conversionResult.vtexRows);
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href=url; a.download=filename;
        document.body.appendChild(a); a.click();
        document.body.removeChild(a); URL.revokeObjectURL(url);
      } finally { setIsExporting(false); }
    },600);
  };

  const handleGenerateSample = () => {
    const columns = ['Código do Serviço','Nome da Transportadora','Modalidade','Serviço','Descrição','Região','Estado','Ativo','CEP Inicial','CEP Final','Prazo de Entrega','0.25','0.5','0.75','1','2','3','4','5','10','20','50','VALOR EXCEDENTE','GRIS','SEGURO'];
    const mockRegions = [
      {start:'01000000',end:'05999999',prazo:2,exc:1.5,gris:0.12,seguro:0.35,basis:14.5},
      {start:'11000000',end:'11999999',prazo:3,exc:1.8,gris:0.15,seguro:0.40,basis:18.2},
      {start:'20000000',end:'23799999',prazo:4,exc:2.1,gris:0.20,seguro:0.50,basis:22.1},
      {start:'30000000',end:'31999999',prazo:3,exc:1.7,gris:0.14,seguro:0.38,basis:19.5},
      {start:'40000000',end:'41999999',prazo:5,exc:2.5,gris:0.25,seguro:0.60,basis:29.8},
      {start:'90000000',end:'91999999',prazo:4,exc:2.0,gris:0.18,seguro:0.45,basis:24.5},
    ];
    const wsData: any[][] = [['RELATÓRIO DE TAXAS DE FRETE INTELIPOST'],['Exportado em: '+new Date().toISOString().slice(0,10)],[],columns];
    mockRegions.forEach((reg,rank)=>{
      const pw=[reg.basis,reg.basis*1.15,reg.basis*1.30,reg.basis*1.45,reg.basis*1.80,reg.basis*2.15,reg.basis*2.40,reg.basis*2.70,reg.basis*3.80,reg.basis*5.20,reg.basis*8.50].map(p=>parseFloat(p.toFixed(2)));
      wsData.push([`SERV-${100+rank}`,'Transportadora Alfa','Adicional','Rápido','Entrega Expressa Regional','Sudeste','UF','SIM',reg.start,reg.end,reg.prazo,...pw,reg.exc,reg.gris,reg.seguro]);
    });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    XLSX.utils.book_append_sheet(wb,ws,'2.5');
    const buf = XLSX.write(wb,{bookType:'xlsx',type:'array'});
    const blob = new Blob([buf],{type:'application/octet-stream'});
    const sampleFile = new File([blob],'modelo_intelipost_exemplo.xlsx',{type:'application/octet-stream'});
    setLoadedFileName(sampleFile.name);
    setWorkbook(wb);
    setSheetNames(wb.SheetNames);
    const { suggestedMapping } = detectSpreadsheetDetails(wb.SheetNames, wb);
    setMapping(suggestedMapping);
    setConversionError(null);
  };

  const handleColMapperChange = (field: keyof SpreadsheetMapping, value: string) => {
    if (!mapping) return;
    let parsedVal: any = value==='none'?null:parseInt(value,10);
    if (isNaN(parsedVal)) parsedVal=null;
    setMapping({...mapping,[field]:parsedVal});
  };

  const handleAddWeight = (e: React.FormEvent) => {
    e.preventDefault();
    const w = parseFloat(newWeightStr.replace(',','.'));
    if (!isNaN(w)&&w>0&&!weightsConfig.includes(w)) {
      setWeightsConfig([...weightsConfig,w].sort((a,b)=>a-b));
      setNewWeightStr('');
    }
  };

  const allRows = workbook&&mapping ? XLSX.utils.sheet_to_json<any[]>(workbook.Sheets[mapping.sheetName],{header:1}) : [];
  const previewRows = allRows.slice(0,10);
  const currentHeaders = mapping ? (allRows[mapping.headerRowIndex]||[]) : [];

  const fmtPrice = (v:number)=>new Intl.NumberFormat('pt-BR',{style:'currency',currency:'BRL'}).format(v);

  return (
    <div className="space-y-6">
      {/* Guide toggle */}
      <div className="flex items-center justify-between">
        <button onClick={()=>setShowGuide(!showGuide)}
          className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-gray-200 hover:bg-gray-50 text-xs font-semibold text-gray-700 transition">
          <BookOpen className="w-4 h-4 text-gray-500"/>
          Instruções VTEX
          {showGuide?<ChevronUp className="w-3.5 h-3.5"/>:<ChevronDown className="w-3.5 h-3.5"/>}
        </button>
        {workbook&&<button onClick={handleReset} className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-gray-200 hover:bg-red-50 hover:text-red-700 text-xs font-medium text-gray-500 transition"><RefreshCw className="w-4 h-4"/>Reiniciar</button>}
      </div>

      {showGuide&&(
        <div className="bg-white border border-gray-200 rounded-2xl p-5">
          <h3 className="text-sm font-bold text-gray-900 mb-3 uppercase tracking-wider">Passo a Passo para Importação na VTEX</h3>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs text-gray-600">
            {[{num:'1',title:'Converta o Arquivo',desc:'Carregue a planilha Intelipost (v2.5). CEPs serão formatados automaticamente em 00000-000 e faixas divididas em gramas.'},
              {num:'2',title:'Baixe o Gerado',desc:'Download da planilha VTEX com as 13 colunas, faixas de peso concatenadas e soma de Gris + Seguro no PricePercent.'},
              {num:'3',title:'Importe na VTEX',desc:'Acesse VTEX Admin > Logística > Valores de frete. Selecione a transportadora e envie o arquivo convertido.'}
            ].map(s=>(
              <div key={s.num} className="bg-gray-50 rounded-xl p-3.5 border border-gray-100">
                <span className="w-5 h-5 rounded-full bg-gray-900 text-white font-mono flex items-center justify-center text-xs font-bold mb-2">{s.num}</span>
                <p className="font-semibold text-gray-800 mb-1">{s.title}</p>
                <p className="text-gray-500 leading-relaxed">{s.desc}</p>
              </div>
            ))}
          </div>
        </div>
      )}

      {!workbook ? (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          {/* Upload zone */}
          <div className="lg:col-span-1 bg-white rounded-2xl border border-gray-200 p-6 shadow-sm flex flex-col gap-5">
            <div>
              <div className="flex items-center gap-2 mb-1">
                <FileSpreadsheet className="w-5 h-5 text-gray-700"/>
                <h2 className="text-sm font-semibold text-gray-900">1. Upload da Planilha</h2>
              </div>
              <p className="text-xs text-gray-500">Arraste a planilha Intelipost ou use a de simulação.</p>
            </div>
            <div
              onDragEnter={e=>{e.preventDefault();setIsDragActive(true);}}
              onDragOver={e=>{e.preventDefault();setIsDragActive(true);}}
              onDragLeave={e=>{e.preventDefault();setIsDragActive(false);}}
              onDrop={e=>{e.preventDefault();setIsDragActive(false);if(e.dataTransfer.files[0])processFile(e.dataTransfer.files[0]);}}
              onClick={()=>fileInputRef.current?.click()}
              className={`flex-1 min-h-40 border-2 border-dashed rounded-xl flex flex-col items-center justify-center p-5 text-center cursor-pointer transition-all ${isDragActive?'border-gray-800 bg-gray-50':'border-gray-200 bg-gray-50/40 hover:bg-gray-50/70 hover:border-gray-300'}`}>
              <input ref={fileInputRef} type="file" accept=".xlsx,.xls" className="hidden" onChange={e=>{if(e.target.files?.[0])processFile(e.target.files[0]);}}/>
              <div className="w-10 h-10 rounded-full bg-gray-100 flex items-center justify-center mb-3 text-gray-500"><UploadCloud className="w-5 h-5"/></div>
              <p className="font-medium text-xs text-gray-800 mb-1">Arraste a planilha Intelipost aqui</p>
              <p className="text-xs text-gray-400">Formatos: .xlsx ou .xls</p>
              <button type="button" className="mt-4 px-3 py-1.5 text-xs font-semibold text-white bg-gray-900 rounded-lg hover:bg-gray-800 transition shadow-sm">Selecionar arquivo</button>
            </div>
            {uploadError&&<div className="flex items-start gap-2 bg-rose-50 border border-rose-100 rounded-lg p-3 text-rose-800 text-xs"><AlertTriangle className="w-4 h-4 text-rose-500 shrink-0 mt-0.5"/><span>{uploadError}</span></div>}
            <button onClick={handleGenerateSample} className="w-full flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-medium text-gray-700 border border-amber-200 rounded-lg bg-amber-50 hover:bg-amber-100 transition">
              <Sparkles className="w-3.5 h-3.5 text-amber-600"/>Usar planilha de simulação
            </button>
          </div>

          {/* Info card */}
          <div className="lg:col-span-2 bg-white border border-gray-200 rounded-2xl p-6 shadow-sm flex flex-col justify-between">
            <div>
              <span className="text-xs font-semibold text-amber-600 bg-amber-50 px-2.5 py-1 rounded-full uppercase tracking-widest">Compatibilidade Ativa</span>
              <h3 className="text-lg font-bold text-gray-900 mt-3 mb-2">Automação Completa de Tabelas de Frete</h3>
              <p className="text-xs text-gray-500 mb-4 leading-relaxed">Evite horas de retrabalho no Excel separando faixas de CEP e pesos. O conversor realiza a expansão cartesiana de rotas por quilo conforme o modelo da VTEX.</p>
              <div className="space-y-3 text-xs">
                {[
                  {t:'Ajuste de CEPs Automático',d:'Limpa pontuações e padroniza para 00000-000 com zeros à esquerda.'},
                  {t:'Tratamento de Pesos',d:'Converte KG para gramas e cria faixas sequenciais (ex: 0g a 250g, 251g a 500g...).'},
                  {t:'Valor do Ad Valorem',d:'Soma dinâmica das taxas de GRIS e Seguro Declarado no PricePercent.'},
                ].map(item=>(
                  <div key={item.t} className="flex items-start gap-2.5 text-gray-700">
                    <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5"/>
                    <div><strong>{item.t}:</strong> {item.d}</div>
                  </div>
                ))}
              </div>
            </div>
            <div className="border-t border-gray-100 pt-4 mt-6 flex justify-between text-xs text-gray-400">
              <span>Processamento 100% local no navegador — seus dados não saem da máquina.</span>
              <span className="font-mono">v1.2.0-secure</span>
            </div>
          </div>
        </div>
      ) : (
        <div className="flex flex-col gap-6">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
            {/* Config sidebar */}
            <div className="lg:col-span-4 bg-white rounded-2xl border border-gray-200 p-6 shadow-sm flex flex-col gap-5 overflow-y-auto max-h-[700px]">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <Sliders className="w-5 h-5 text-gray-700"/>
                  <h2 className="text-sm font-semibold text-gray-900">2. Parâmetros & Mapeamento</h2>
                </div>
                <span className="text-xs font-bold text-gray-400 font-mono bg-gray-50 px-2 py-0.5 rounded">Intelipost v2.5</span>
              </div>

              {/* Sheet picker */}
              {mapping&&<div className="flex flex-col gap-1.5">
                <label className="text-xs font-semibold text-gray-700">Aba da Planilha</label>
                <select value={mapping.sheetName} onChange={e=>{
                  const nextSheet=e.target.value;
                  const nextSheetObj=workbook!.Sheets[nextSheet];
                  const nextRows=XLSX.utils.sheet_to_json<any[]>(nextSheetObj,{header:1});
                  let bestRow=0,maxCols=0;
                  for(let i=0;i<Math.min(nextRows.length,10);i++){if(nextRows[i]&&nextRows[i].length>maxCols){maxCols=nextRows[i].length;bestRow=i;}}
                  setMapping({...mapping,sheetName:nextSheet,headerRowIndex:bestRow});
                }} className="w-full text-xs bg-gray-50 border border-gray-200 rounded-lg p-2.5 outline-none focus:border-gray-800 transition">
                  {sheetNames.map(n=><option key={n} value={n}>{n}</option>)}
                </select>
              </div>}

              {/* Header row inspector */}
              {mapping&&<div className="border border-gray-100 rounded-xl overflow-hidden bg-gray-50/20">
                <button onClick={()=>setShowRowInspector(!showRowInspector)}
                  className="w-full flex items-center justify-between p-3 text-xs font-semibold text-gray-700 hover:bg-gray-50 transition">
                  <div className="flex items-center gap-1.5"><Grid className="w-3.5 h-3.5 text-gray-500"/><span>Linha de Cabeçalho</span></div>
                  <div className="flex items-center gap-2">
                    <span className="text-xs font-mono bg-gray-100 text-gray-600 px-2 py-0.5 rounded font-bold">Linha: {mapping.headerRowIndex+1}</span>
                    {showRowInspector?<ChevronUp className="w-4 h-4"/>:<ChevronDown className="w-4 h-4"/>}
                  </div>
                </button>
                {showRowInspector&&<div className="p-3 border-t border-gray-100 bg-white flex flex-col gap-2 max-h-52 overflow-y-auto">
                  {previewRows.map((row,rIdx)=>(
                    <div key={rIdx} onClick={()=>setMapping({...mapping!,headerRowIndex:rIdx})}
                      className={`flex items-center justify-between p-2 rounded-lg cursor-pointer transition ${rIdx===mapping.headerRowIndex?'bg-gray-900 text-white':'hover:bg-gray-50 text-gray-700'}`}>
                      <span className="text-xs font-mono truncate flex-1">
                        <span className={`text-xs mr-1.5 ${rIdx===mapping.headerRowIndex?'text-gray-300':'text-gray-400'}`}>LINHA {rIdx+1}:</span>
                        {Array.isArray(row)?row.slice(0,5).map(c=>String(c||'-')).join(' | ')+' ...':'Vazia'}
                      </span>
                    </div>
                  ))}
                </div>}
              </div>}

              {/* Column mapping */}
              {mapping&&<div className="flex flex-col gap-3 border-t border-gray-100 pt-3">
                <h3 className="text-xs font-bold text-gray-700 uppercase tracking-wider">Mapeamento de Colunas</h3>
                <div className="grid grid-cols-2 gap-3">
                  {[
                    {label:'CEP Inicial',field:'zipCodeStartCol',nullable:false},
                    {label:'CEP Final',field:'zipCodeEndCol',nullable:false},
                    {label:'Prazo Entrega',field:'prazoCol',nullable:false},
                    {label:'Valor Excedente',field:'excedenteCol',nullable:false},
                    {label:'Taxa GRIS (%)',field:'grisCol',nullable:true},
                    {label:'Seguro / Ad Valorem (%)',field:'seguroCol',nullable:true},
                  ].map(({label,field,nullable})=>(
                    <div key={field} className="flex flex-col gap-1">
                      <label className="text-xs font-semibold text-gray-600">{label}</label>
                      <select value={(mapping as any)[field]??'none'} onChange={e=>handleColMapperChange(field as keyof SpreadsheetMapping,e.target.value)}
                        className="w-full text-xs bg-gray-50 border border-gray-200 rounded-lg p-2 outline-none focus:border-gray-800 transition">
                        {nullable&&<option value="none">Nenhum (0%)</option>}
                        {currentHeaders.map((h,i)=><option key={i} value={i}>Col {i+1}: {String(h||'').slice(0,18)||`(Col ${i+1})`}</option>)}
                      </select>
                    </div>
                  ))}
                </div>
              </div>}

              {/* Weights */}
              <div className="flex flex-col gap-2.5 border-t border-gray-100 pt-3">
                <div className="flex items-center justify-between">
                  <label className="text-xs font-bold text-gray-700 uppercase tracking-wider">Faixas de Peso (KG)</label>
                  <span className="text-xs font-mono font-semibold text-gray-400">{weightsConfig.length} ativas</span>
                </div>
                <form onSubmit={handleAddWeight} className="flex gap-2">
                  <input type="text" placeholder="Ex: 12.5" value={newWeightStr} onChange={e=>setNewWeightStr(e.target.value)}
                    className="flex-1 text-xs bg-gray-50 border border-gray-200 rounded-lg px-2.5 py-1.5 outline-none focus:border-gray-800"/>
                  <button type="submit" className="px-3 bg-gray-900 text-white rounded-lg hover:bg-gray-800 text-xs font-semibold flex items-center gap-1">
                    <Plus className="w-3.5 h-3.5"/>Inserir
                  </button>
                </form>
                <div className="flex flex-wrap gap-1.5 max-h-28 overflow-y-auto p-1 border border-dashed border-gray-200 rounded-lg">
                  {weightsConfig.map(w=>(
                    <div key={w} className="flex items-center gap-1 bg-gray-100 border border-gray-200 rounded px-2 py-0.5 text-xs font-mono text-gray-700">
                      <span>{w} KG</span>
                      <button type="button" onClick={()=>setWeightsConfig(weightsConfig.filter(x=>x!==w))} className="hover:text-red-600 transition">
                        <TrashIcon className="w-3 h-3"/>
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            </div>

            {/* Results */}
            <div className="lg:col-span-8 flex flex-col gap-5">
              <div className="bg-white border border-gray-200 rounded-2xl p-5 shadow-sm flex flex-col sm:flex-row items-center justify-between gap-4">
                <div className="flex items-center gap-3">
                  <div className="w-10 h-10 rounded-full bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
                    <CheckCircle2 className="w-5 h-5"/>
                  </div>
                  <div>
                    <p className="text-xs font-semibold text-gray-900">Rotas de frete calculadas com sucesso!</p>
                    <p className="text-xs text-gray-500">Pronto para download. Ajuste as colunas para atualizar em tempo real.</p>
                  </div>
                </div>
                <button onClick={handleExport} disabled={isExporting||(conversionResult?.vtexRows.length===0)}
                  className="flex items-center justify-center gap-2 px-6 py-2.5 bg-gray-900 text-white hover:bg-gray-800 disabled:opacity-50 font-semibold rounded-xl text-xs shadow-md transition-all hover:-translate-y-0.5 cursor-pointer">
                  {isExporting?<div className="w-4 h-4 rounded-full border-2 border-slate-50 border-t-transparent animate-spin"/>:<FileDown className="w-4 h-4"/>}
                  {isExporting?'Processando...':'Baixar Planilha VTEX'}
                </button>
              </div>

              {conversionError&&<div className="flex items-start gap-2.5 bg-rose-50 border border-rose-100 rounded-xl p-4 text-rose-800 text-xs">
                <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5"/><div><strong>Erro na conversão:</strong> {conversionError}</div>
              </div>}

              {/* Stats */}
              {conversionResult&&<div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3">
                {[
                  {label:'Linhas Intelipost',value:conversionResult.stats.totalPreparedRows.toLocaleString('pt-BR'),desc:'Rotas de origem',icon:Database,color:'text-amber-600',bg:'bg-amber-50'},
                  {label:'Linhas VTEX',value:conversionResult.stats.totalGeneratedRows.toLocaleString('pt-BR'),desc:'Rotas x pesos',icon:TrendingUp,color:'text-emerald-600',bg:'bg-emerald-50'},
                  {label:'Áreas de CEP',value:conversionResult.stats.uniqueZipsCount.toLocaleString('pt-BR'),desc:'CEPs distintos',icon:Compass,color:'text-sky-600',bg:'bg-sky-50'},
                  {label:'Custo Médio',value:fmtPrice(conversionResult.stats.averageCost),desc:'Média de frete',icon:DollarSign,color:'text-purple-600',bg:'bg-purple-50'},
                  {label:'Limite Peso',value:`${conversionResult.stats.maxWeightKg} KG`,desc:'Maior peso',icon:Columns,color:'text-orange-600',bg:'bg-orange-50'},
                  {label:'Prazo Mín/Máx',value:`${conversionResult.stats.timeRangeMin}-${conversionResult.stats.timeRangeMax} d`,desc:'Dias úteis',icon:Clock,color:'text-indigo-600',bg:'bg-indigo-50'},
                ].map(item=>{const Icon=item.icon;return(
                  <div key={item.label} className="bg-white rounded-xl border border-gray-150 p-4 shadow-sm flex flex-col justify-between">
                    <div className="flex items-center justify-between gap-1">
                      <span className="text-xs font-bold text-gray-400 uppercase tracking-wider truncate">{item.label}</span>
                      <div className={`p-1 rounded ${item.bg} ${item.color} shrink-0`}><Icon className="w-3.5 h-3.5"/></div>
                    </div>
                    <div className="mt-2.5">
                      <span className="text-base font-bold text-gray-900 font-mono block truncate">{item.value}</span>
                      <span className="text-xs text-gray-400 block">{item.desc}</span>
                    </div>
                  </div>
                );})}
              </div>}

              {/* Results table */}
              {conversionResult&&<div className="bg-white rounded-2xl border border-gray-200 shadow-sm overflow-hidden flex flex-col min-h-[400px]">
                <div className="p-4 border-b border-gray-150 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 bg-gray-50/50">
                  <div className="flex items-center gap-2">
                    <TableIcon className="w-4 h-4 text-gray-700"/>
                    <h3 className="text-sm font-semibold text-gray-900">Pré-visualização</h3>
                    <span className="text-xs bg-slate-100 text-slate-800 font-semibold px-2 py-0.5 rounded-full font-mono">{filteredRows.length.toLocaleString('pt-BR')} de {conversionResult.vtexRows.length.toLocaleString('pt-BR')}</span>
                  </div>
                  <div className="relative max-w-xs w-full">
                    <Search className="w-3.5 h-3.5 absolute left-3 top-1/2 -translate-y-1/2 text-gray-400"/>
                    <input type="text" placeholder="Filtrar por CEP..." value={searchTerm} onChange={e=>setSearchTerm(e.target.value)}
                      className="w-full text-xs pl-9 pr-3 py-2 bg-white border border-gray-200 rounded-lg outline-none focus:border-gray-800 transition"/>
                  </div>
                </div>
                <div className="flex-1 overflow-x-auto">
                  <table className="w-full border-collapse text-left">
                    <thead><tr className="border-b border-gray-150 bg-gray-50 text-xs font-bold text-gray-500 uppercase tracking-wider">
                      {['Nº','CEP Inicial','CEP Final','Peso Ini (g)','Peso Fim (g)','Custo Fixo','Gris+Adv%','Kg Exc.','Prazo'].map(h=><th key={h} className="py-3 px-3">{h}</th>)}
                    </tr></thead>
                    <tbody className="divide-y divide-gray-100 text-xs text-gray-700">
                      {paginatedRows.map(row=>(
                        <tr key={row.index} className="hover:bg-gray-50/40 transition">
                          <td className="py-2.5 px-3 font-mono text-xs text-gray-400">{row.index}</td>
                          <td className="py-2.5 px-3 font-mono font-medium text-gray-900">{row.zipCodeStart}</td>
                          <td className="py-2.5 px-3 font-mono font-medium text-gray-900">{row.zipCodeEnd}</td>
                          <td className="py-2.5 px-3 text-right font-mono">{row.weightStart.toLocaleString('pt-BR')}</td>
                          <td className="py-2.5 px-3 text-right font-mono">{row.weightEnd.toLocaleString('pt-BR')}</td>
                          <td className="py-2.5 px-3 text-right font-mono font-semibold text-emerald-800">{fmtPrice(row.absoluteMoneyCost)}</td>
                          <td className="py-2.5 px-3 text-right font-mono text-gray-600">{row.pricePercent.toFixed(2)}%</td>
                          <td className="py-2.5 px-3 text-right font-mono text-gray-600">{fmtPrice(row.priceByExtraWeight)}</td>
                          <td className="py-2.5 px-3 text-center"><span className="inline-flex items-center justify-center bg-indigo-50 text-indigo-800 px-2 py-0.5 rounded font-mono text-xs font-semibold">{row.timeCost}d</span></td>
                        </tr>
                      ))}
                      {paginatedRows.length===0&&<tr><td colSpan={9} className="py-12 text-center text-gray-400 text-xs">Nenhum registro encontrado.</td></tr>}
                    </tbody>
                  </table>
                </div>
                <div className="p-3 border-t border-gray-150 flex flex-col sm:flex-row items-center justify-between gap-3 bg-gray-50/50">
                  <div className="flex items-center gap-1.5 text-xs text-gray-500">
                    <label>Itens por página:</label>
                    <select value={pageSize} onChange={e=>{setPageSize(Number(e.target.value));setCurrentPage(1);}} className="bg-white border border-gray-200 rounded px-2 py-1 text-xs">
                      {[10,15,25,50,100].map(s=><option key={s} value={s}>{s}</option>)}
                    </select>
                  </div>
                  <div className="flex items-center gap-3">
                    <span className="text-xs text-gray-600 font-mono">Pág. <strong>{currentPage}</strong> de {totalPages}</span>
                    <div className="flex items-center gap-1">
                      <button disabled={currentPage===1} onClick={()=>setCurrentPage(p=>Math.max(p-1,1))} className="p-1.5 rounded-lg border border-gray-200 bg-white hover:bg-gray-50 text-gray-700 disabled:opacity-40 transition"><ChevronLeft className="w-4 h-4"/></button>
                      <button disabled={currentPage===totalPages} onClick={()=>setCurrentPage(p=>Math.min(p+1,totalPages))} className="p-1.5 rounded-lg border border-gray-200 bg-white hover:bg-gray-50 text-gray-700 disabled:opacity-40 transition"><ChevronRight className="w-4 h-4"/></button>
                    </div>
                  </div>
                </div>
              </div>}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─────────────────────────────────────────────
// MAIN APP
// ─────────────────────────────────────────────
type AppModule = 'tms' | 'vtex';

export default function App() {
  const [activeModule, setActiveModule] = useState<AppModule>('tms');

  return (
    <div className="min-h-screen bg-slate-50 font-sans text-slate-900">
      {/* Header */}
      <header className="sticky top-0 z-10 border-b border-slate-200 bg-white/90 backdrop-blur-md">
        <div className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8">
          <div className="flex items-center justify-between py-4">
            <div className="flex items-center gap-3">
              <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-600 text-white shadow-lg shadow-indigo-200">
                <Package size={22}/>
              </div>
              <div>
                <h1 className="text-lg font-bold tracking-tight text-slate-900">Ferramentas de Logística</h1>
                <p className="text-xs font-medium text-slate-400 uppercase tracking-widest">TMS x SAP · Conversor VTEX</p>
              </div>
            </div>
          </div>

          {/* Module tabs */}
          <div className="flex gap-1 pb-0">
            <button
              onClick={()=>setActiveModule('tms')}
              className={`flex items-center gap-2 px-5 py-3 text-sm font-semibold border-b-2 transition-all ${activeModule==='tms'?'border-indigo-600 text-indigo-600 bg-indigo-50/50':'border-transparent text-slate-500 hover:text-slate-700 hover:border-slate-200'}`}>
              <TableIcon size={16}/>
              Consolidado TMS x SAP
            </button>
            <button
              onClick={()=>setActiveModule('vtex')}
              className={`flex items-center gap-2 px-5 py-3 text-sm font-semibold border-b-2 transition-all ${activeModule==='vtex'?'border-indigo-600 text-indigo-600 bg-indigo-50/50':'border-transparent text-slate-500 hover:text-slate-700 hover:border-slate-200'}`}>
              <FileSpreadsheet size={16}/>
              Conversor Intelipost → VTEX
            </button>
          </div>
        </div>
      </header>

      {/* Content */}
      <main className="mx-auto max-w-7xl px-4 py-8 sm:px-6 lg:px-8">
        {/* Module description banner */}
        <div className="mb-6 rounded-2xl border border-slate-200 bg-white p-4 shadow-sm flex items-center gap-4">
          {activeModule==='tms' ? (
            <>
              <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-50 text-indigo-600 shrink-0"><TableIcon size={20}/></div>
              <div>
                <h2 className="text-sm font-bold text-slate-900">Consolidado TMS x SAP</h2>
                <p className="text-xs text-slate-500">Cole dados brutos separados por pipe (|) e gere uma base estruturada para exportar em Excel ou CSV.</p>
              </div>
            </>
          ) : (
            <>
              <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-amber-50 text-amber-600 shrink-0"><FileSpreadsheet size={20}/></div>
              <div>
                <h2 className="text-sm font-bold text-slate-900">Conversor Intelipost → VTEX</h2>
                <p className="text-xs text-slate-500">Faça upload da planilha Intelipost (v2.5) e converta automaticamente para o formato de fretes da VTEX.</p>
              </div>
            </>
          )}
          <div className="ml-auto flex items-center gap-1 text-xs text-slate-400">
            <ArrowRight size={14}/>
            <span>Alterne as abas acima para trocar de módulo</span>
          </div>
        </div>

        {activeModule==='tms' ? <TMSModule/> : <VTEXModule/>}
      </main>

      {/* Footer */}
      <footer className="mt-12 border-t border-slate-200 bg-white py-6">
        <div className="mx-auto max-w-7xl px-4 sm:px-6 lg:px-8 flex flex-col sm:flex-row items-center justify-between gap-2">
          <p className="text-xs text-slate-400">&copy; 2026 Ferramentas de Logística — Consolidado TMS x SAP + Conversor VTEX</p>
          <p className="text-xs text-slate-300 font-mono">Processamento 100% local</p>
        </div>
      </footer>
    </div>
  );
}
