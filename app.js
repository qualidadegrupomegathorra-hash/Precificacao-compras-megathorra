
/*
  Calculadora de Precificação (Compras) — Mega Thorra
  - Lê cadastros e parâmetros em /data (JSON)
  - Permite editar parâmetros (salva em localStorage)
  - Importa entradas por CSV (lote)
  - Calcula resultados com base nas fórmulas do SIMULADOR (Excel)
*/

const $ = (sel) => document.querySelector(sel);

const STORAGE_KEY = "mt_precificacao_parametros_v1";

/** Utils **/
function toNumber(v){
  if (v === null || v === undefined) return 0;
  if (typeof v === "number") return isFinite(v) ? v : 0;
  const s = String(v).trim().replaceAll(".", "").replace(",", ".");
  const n = Number(s);
  return isFinite(n) ? n : 0;
}


function calcularFreteConsiderado(entrega, frete1, frete2){
  const e = String(entrega || "").toLowerCase();
  const viaCD = e.includes("cd");
  return (Number(frete1)||0) + (viaCD ? (Number(frete2)||0) : 0);
}

function fmtMoney(v){
  const n = toNumber(v);
  return n.toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function fmtBRL(v){
  const n = toNumber(v);
  return n.toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
}

function num(v){
  return toNumber(v);
}
function fmtPct(v){
  const n = toNumber(v);
  return (n*100).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + "%";
}

function parsePctInput(v){
  const n = toNumber(v);
  if (!isFinite(n) || n === 0) return 0;
  // Aceita tanto 40,46 quanto 0,4046
  return (n > 1.2) ? (n/100) : n;
}
function fmtNum(v, digits=4){
  const n = toNumber(v);
  return n.toLocaleString("pt-BR", { minimumFractionDigits: digits, maximumFractionDigits: digits });
}
function normSimNao(x){
  const s = String(x ?? "").trim().toLowerCase();
  if (["sim","s","yes","y","true","1"].includes(s)) return "Sim";
  if (["não","nao","n","no","false","0"].includes(s)) return "Não";
  // também aceita "NÃO" / "SIM"
  if (s === "não") return "Não";
  return (x ?? "").toString();
}
function normEntrega(x){
  const s = String(x ?? "").trim().toLowerCase();
  if (s.includes("diret")) return "Direta";
  return "Via CD";
}

function escapeHtml(str){
  return String(str ?? "")
    .replaceAll("&","&amp;")
    .replaceAll("<","&lt;")
    .replaceAll(">","&gt;")
    .replaceAll('"',"&quot;")
    .replaceAll("'","&#39;");
}

function getDepartamentoOptions(){
  const set = new Set((state.paramsDept || []).map(d => d.Departamento).filter(Boolean));
  return Array.from(set).sort((a,b)=>String(a).localeCompare(String(b), "pt-BR"));
}

const UF_LIST = ["AC","AL","AP","AM","BA","CE","DF","ES","GO","MA","MT","MS","MG","PA","PB","PR","PE","PI","RJ","RN","RS","RO","RR","SC","SP","SE","TO"];

function getLojaOptions(){
  // return objects: {value, label}
  return (state.lojas || []).map(l => ({
    value: l.Loja,
    label: `${l.Loja} • ${l.UF} • ${l.Cidade ?? ""}`.trim()
  })).sort((a,b)=>Number(a.value)-Number(b.value));
}

function renderOptions(values, selected, labelFn){
  return values.map(v=>{
    const val = typeof v === "object" ? v.value : v;
    const lab = typeof v === "object" ? (v.label ?? v.value) : (labelFn ? labelFn(v) : v);
    const sel = String(val) === String(selected) ? "selected" : "";
    return `<option value="${escapeHtml(val)}" ${sel}>${escapeHtml(lab)}</option>`;
  }).join("");
}
function safeText(x){ return (x ?? "").toString().trim(); }

function downloadText(filename, text){
  const blob = new Blob([text], {type: "text/plain;charset=utf-8"});
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

/** State **/
const state = {
  lojas: [],
  ufToRegiao: {},
  ufToIcmsInterno: {},
  paramsGlobais: null,
  paramsDept: [],
  entradas: [],
  resultados: [],
};

async function loadJSON(path){
  const res = await fetch(path);
  if(!res.ok) throw new Error("Falha ao carregar " + path);
  return await res.json();
}

function getParametros(){
  const saved = localStorage.getItem(STORAGE_KEY);
  if(saved){
    try { return JSON.parse(saved); } catch {}
  }
  return {
    globais: structuredClone(state.paramsGlobais),
    dept: structuredClone(state.paramsDept),
  };
}
function setParametros(p){
  localStorage.setItem(STORAGE_KEY, JSON.stringify(p));
}

function findLojaUf(cod){
  const n = toNumber(cod);
  const loja = state.lojas.find(l => toNumber(l.Loja) === n);
  return loja?.UF ? String(loja.UF).trim() : "";
}

function calcIcmsInter(ufOrig, ufDest, importado){
  const imp = normSimNao(importado);
  if (imp === "Sim") return 0.04;

  const ufo = safeText(ufOrig).toUpperCase();
  const ufd = safeText(ufDest).toUpperCase();

  if (!ufo || !ufd) return 0;

  if (ufo === ufd){
    return toNumber(state.ufToIcmsInterno[ufd] ?? 0);
  }
  const regOrig = state.ufToRegiao[ufo];
  const regDest = state.ufToRegiao[ufd];

  const origSulSudeste = (regOrig === "Sul" || regOrig === "Sudeste");
  const destNNC = (regDest === "Norte" || regDest === "Nordeste" || regDest === "Centro-Oeste" || ufd === "ES");

  // regra conforme fórmula do Excel
  if (origSulSudeste && destNNC) return 0.07;
  return 0.12;
}

/**
 * Motor de cálculo (replica o SIMULADOR)
 * Observação importante:
 * - O Excel do simulador calcula VendaLoja_total com base na COMPRA (D*(1+MarkupLoja)).
 * - O CD também é calculado (VendaCD_total = D*(1+AgregadoCD)), mas a venda da loja no modelo atual do arquivo é sobre a compra.
 */
function calcularItem(entry, params){
  const g = params.globais;
  const dept = safeText(entry.Departamento);

  const pDept = params.dept.find(d => safeText(d.Departamento) === dept) || {
    Departamento: dept,
    MVA: 0.50,
    MarkupLoja: 0.30,
    AgregadoCD: g.MARGEM_CD,
  };

  const compra = toNumber(entry.Compra);
  const qtd = toNumber(entry.Quantidade);
  const frete1 = toNumber(entry.Frete1);
  const frete2 = toNumber(entry.Frete2);

  const ufOrig = safeText(entry.UFOrig).toUpperCase();
  const ufDest = safeText(entry.UFDest).toUpperCase();
  const importado = normSimNao(entry.Importado);
  const entrega = normEntrega(entry.Entrega);

  const MVA = toNumber(pDept.MVA);
  const MarkupLoja = (entry && isFinite(entry._overrideMarkupLoja)) ? toNumber(entry._overrideMarkupLoja) : toNumber(pDept.MarkupLoja);
  const AgregadoCD = (pDept.AgregadoCD === null || pDept.AgregadoCD === undefined) ? toNumber(g.MARGEM_CD) : toNumber(pDept.AgregadoCD);

  const icmsInt = toNumber(state.ufToIcmsInterno[ufDest] ?? 0);
  const icmsInter = calcIcmsInter(ufOrig, ufDest, importado);

  const freteTotal = (entrega === "Direta") ? frete1 : (frete1 + frete2);

  // =========================
  // Fluxo fiscal / operacional
  // - Via CD: Fornecedor → CD → Loja (mantém lógica do SIMULADOR)
  // - Direta: Fornecedor → Loja (CNPJ da loja) → remove etapa CD
  // =========================

  const isDireta = (entrega === "Direta");

  // CD (quando Direta, "CD" vira a própria compra, sem margem/agregado)
  const vendaCDTotal = isDireta ? compra : (compra * (1 + AgregadoCD));

  // ICMS destacado: no Via CD é na operação CD→Loja; no Direta é no faturamento Fornecedor→Loja
  const icmsDestacado = vendaCDTotal * icmsInter;

  // ST / Fronteira — permanece (depende de origem/destino)
  const baseST = ((vendaCDTotal - icmsDestacado) / (1 - icmsInt)) * (1 + MVA) * toNumber(g.FATOR_B9 ?? 1);
  const fronteiraST = Math.max(0, (baseST * icmsInt) - icmsDestacado);

  // Crédito ICMS na entrada (no SIMULADOR é usado no CD; no Direta aplicamos igualmente na compra da loja)
  const fronteiraCD = compra * toNumber(g.ALIQ_CREDITO_ICMS_ENTRADA);

  // Saída do CD só existe quando Via CD
  const icmsSaidaCD = isDireta ? 0 : (vendaCDTotal * toNumber(g.ALIQ_ICMS_SAIDA_CD));
  const icmsRecolherCD = isDireta ? 0 : (icmsSaidaCD - fronteiraCD);

  // PIS/COFINS do CD só existe quando Via CD
  const pisCofinsCD = isDireta ? 0 : ((vendaCDTotal - compra) * toNumber(g.PIS_COFINS));

  // Loja (modelo do arquivo: venda da loja sobre COMPRA)
  const vendaLojaTotal = compra * (1 + MarkupLoja);
  const pisCofinsLoja = (vendaLojaTotal - (isDireta ? compra : vendaCDTotal)) * toNumber(g.PIS_COFINS);
  const cartao = vendaLojaTotal * toNumber(g.TAXA_CARTAO);

  const custoEntradaCD = compra + fronteiraCD + freteTotal;

  // Custo total do modelo atual do arquivo (segue o SIMULADOR):
  // AR = AQ + AJ + AK + AG + AO + AP
  //    = custoEntradaCD + icmsRecolherCD + pisCofinsCD + icmsDestacado + pisCofinsLoja + cartao
  const custoTotalOperacao = custoEntradaCD + icmsRecolherCD + pisCofinsCD + fronteiraST + pisCofinsLoja + cartao;

  const custoUnit = (qtd > 0) ? (custoTotalOperacao / qtd) : 0;
  const precoVendaUnit = (qtd > 0) ? (vendaLojaTotal / qtd) : 0;

  const lucroOperacao = vendaLojaTotal - custoTotalOperacao;
  const margemVenda = (vendaLojaTotal !== 0) ? (lucroOperacao / vendaLojaTotal) : 0;

  const encargo = custoTotalOperacao - compra;
  const custoCompraPct = (compra !== 0) ? (custoTotalOperacao/compra - 1) : 0;
  const roi = (custoTotalOperacao !== 0) ? (lucroOperacao / custoTotalOperacao) : 0;

  return {
    SKU: safeText(entry.SKU),
    Departamento: dept,
    Qtd: qtd,
    Compra: compra,
    Encargo: encargo,
    CustoTotal: custoTotalOperacao,
    CustoUn: custoUnit,
    CustoCompraPct: custoCompraPct,
    MarkupLoja: MarkupLoja,
    VendaLoja: vendaLojaTotal,
    PrecoSugeridoUn: precoVendaUnit,
    Lucro: lucroOperacao,
    ROI: roi,
    MargemVenda: margemVenda,
    UFOrig: ufOrig,
    UFDest: ufDest,
    ICMSInter: icmsInter,
    ICMSInt: icmsInt,
    MarkupLojaIdeal: (entry && isFinite(entry._markupLojaIdeal)) ? toNumber(entry._markupLojaIdeal) : null,
    // extras (debug)
    _debug: {
      entrega, importado, MVA, AgregadoCD, freteTotal, vendaCDTotal, icmsDestacado
    }
  };
}

/**
 * Sugere o Markup Loja (mínimo) para atingir uma margem mínima sobre a venda.
 * - margem = lucro / venda
 * - Considera que impostos/encargos que dependem de venda (PIS/COFINS loja e cartão) variam com o markup.
 *
 * Retorna um número (ex.: 1.38) ou null se não for possível atingir a margem dentro do limite.
 */
function sugerirMarkupLoja(entry, params, margemMin){
  const target = toNumber(margemMin);
  if (!isFinite(target) || target <= 0) return null;

  // Busca binária do menor markup que atinge a margem desejada
  let lo = 0;          // 0% sobre compra
  let hi = 10;         // 1000% (limite alto para não travar)

  // Testa se com hi é possível atingir
  const testHi = calcularItem({ ...entry, _overrideMarkupLoja: hi }, params);
  if (!isFinite(testHi.MargemVenda) || testHi.MargemVenda < target) return null;

  for (let i=0; i<42; i++){
    const mid = (lo + hi) / 2;
    const r = calcularItem({ ...entry, _overrideMarkupLoja: mid }, params);
    if (r.MargemVenda >= target) hi = mid;
    else lo = mid;
  }
  return hi;
}

/** UI rendering **/
function addEntradaRow(initial = {}){
  state.entradas.push({
    SKU: initial.SKU ?? "",
    Departamento: initial.Departamento ?? "",
    Quantidade: initial.Quantidade ?? "",
    Compra: initial.Compra ?? "",
    Frete1: initial.Frete1 ?? "",
    Frete2: initial.Frete2 ?? "",
    UFOrig: initial.UFOrig ?? "",
    CodDestino: initial.CodDestino ?? "",
    Importado: initial.Importado ?? "Não",
    Entrega: initial.Entrega ?? "Via CD",
  });
  renderEntradas();
}

function removeEntradaRow(idx){
  state.entradas.splice(idx,1);
  renderEntradas();
}


function renderEntradas(){
  const tbody = $("#tblEntradas tbody");
  tbody.innerHTML = "";

  const deptBase = getDepartamentoOptions();
  const lojasBase = getLojaOptions();

  state.entradas.forEach((r, idx) => {
    const tr = document.createElement("tr");

    // Departamento (validação)
    const deptOpts = (() => {
      const cur = String(r.Departamento ?? "").trim();
      const arr = deptBase.slice();
      if (cur && !arr.some(x => String(x) === cur)) arr.unshift(cur);
      return renderOptions(arr, cur);
    })();

    // UF Orig (validação)
    const ufOpts = (() => {
      const cur = String(r.UFOrig ?? "").trim().toUpperCase();
      const arr = UF_LIST.slice();
      if (cur && !arr.includes(cur)) arr.unshift(cur);
      return renderOptions(arr, cur);
    })();

    // Cód Destino (validação)
    const lojaOpts = (() => {
      const cur = String(r.CodDestino ?? "").trim();
      const arr = lojasBase.slice();
      if (cur && !arr.some(o => String(o.value) === cur)) {
        arr.unshift({ value: cur, label: `${cur} • (não cadastrado)` });
      }
      return renderOptions(arr, cur);
    })();

    tr.innerHTML = `
      <td><input data-k="SKU" data-i="${idx}" value="${escapeHtml(r.SKU)}"/></td>

      <td>
        <select data-k="Departamento" data-i="${idx}">
          ${deptOpts}
        </select>
      </td>

      <td class="num"><input data-k="Quantidade" data-i="${idx}" value="${escapeHtml(r.Quantidade)}"/></td>
      <td class="num"><input data-k="Compra" data-i="${idx}" data-money="1" value="${escapeHtml(r.Compra)}"/></td>
      <td class="num"><input data-k="Frete1" data-i="${idx}" data-money="1" value="${escapeHtml(r.Frete1)}"/></td>
      <td class="num"><input data-k="Frete2" data-i="${idx}" data-money="1" value="${escapeHtml(r.Frete2)}"/></td>

      <td>
        <select data-k="UFOrig" data-i="${idx}">
          ${ufOpts}
        </select>
      </td>

      <td>
        <select data-k="CodDestino" data-i="${idx}">
          ${lojaOpts}
        </select>
      </td>

      <td>
        <select data-k="Importado" data-i="${idx}">
          <option ${normSimNao(r.Importado)==="Não" ? "selected":""}>Não</option>
          <option ${normSimNao(r.Importado)==="Sim" ? "selected":""}>Sim</option>
        </select>
      </td>

      <td>
        <select data-k="Entrega" data-i="${idx}">
          <option ${normEntrega(r.Entrega)==="Via CD" ? "selected":""}>Via CD</option>
          <option ${normEntrega(r.Entrega)==="Direta" ? "selected":""}>Direta</option>
        </select>
      </td>

      <td class="num"><button class="btn" data-del="${idx}">Remover</button></td>
    `;
    tbody.appendChild(tr);
  });

  tbody.querySelectorAll("input,select").forEach(el=>{
    el.addEventListener("input", ()=>{
      const i = Number(el.dataset.i);
      const k = el.dataset.k;
      state.entradas[i][k] = el.value;
    });
    el.addEventListener("change", ()=>{
      const i = Number(el.dataset.i);
      const k = el.dataset.k;
      state.entradas[i][k] = el.value;
    });
    el.addEventListener("blur", ()=>{
      if (el.dataset && el.dataset.money === "1") {
        const n = toNumber(el.value);
        el.value = fmtMoney(n);
        const i = Number(el.dataset.i);
        const k = el.dataset.k;
        state.entradas[i][k] = el.value;
      }
    });
  });

  tbody.querySelectorAll("button[data-del]").forEach(btn=>{
    btn.addEventListener("click", ()=>{
      removeEntradaRow(Number(btn.dataset.del));
    });
  });
}



function atualizarResumoPrecificacao(){
  const compraEl = document.getElementById("resumoCompra");
  const encargoEl = document.getElementById("resumoEncargo");
  const custoEl = document.getElementById("resumoCustoTotal");
  const vendaEl = document.getElementById("resumoVendaLoja");
  const lucroEl = document.getElementById("resumoLucro");
  if(!compraEl || !encargoEl || !custoEl || !vendaEl || !lucroEl) return;

  const tot = (state.resultados||[]).reduce((acc,r)=>{
    acc.compra += Number(r.Compra)||0;
    acc.encargo += Number(r.Encargo)||0;
    acc.custo += Number(r.CustoTotal)||0;
    acc.venda += Number(r.VendaLoja)||0;
    acc.lucro += Number(r.Lucro)||0;
    return acc;
  }, {compra:0,encargo:0,custo:0,venda:0,lucro:0});

  compraEl.textContent = fmtMoney(tot.compra);
  encargoEl.textContent = fmtMoney(tot.encargo);
  custoEl.textContent = fmtMoney(tot.custo);
  vendaEl.textContent = fmtMoney(tot.venda);
  lucroEl.textContent = fmtMoney(tot.lucro);

  lucroEl.className = "resumo-value " + (tot.lucro < 0 ? "negativo" : "");
}


function atualizarResumoPrecificacaoIdeal(){
  const vendaEl = document.getElementById("resumoVendaLojaIdeal");
  const lucroEl = document.getElementById("resumoLucroIdeal");
  const precoEl = document.getElementById("resumoPrecoUnIdeal");
  const margemEl = document.getElementById("resumoMargemVendaIdeal");
  const roiEl = document.getElementById("resumoRoiIdeal");
  const hintEl = document.getElementById("resumoIdealHint");
  if(!vendaEl || !lucroEl || !precoEl || !margemEl || !roiEl) return;

  const rows = Array.isArray(state.resultados) ? state.resultados : [];
  const tot = rows.reduce((acc,r)=>{
    const vendaIdeal = (r && r.VendaLojaIdeal !== null && r.VendaLojaIdeal !== undefined) ? Number(r.VendaLojaIdeal) : 0;
    const qtd = Number(r.Qtd)||0;
    acc.vendaIdeal += isFinite(vendaIdeal) ? vendaIdeal : 0;
    acc.qtd += qtd;
    acc.custo += Number(r.CustoTotal)||0;
    return acc;
  }, {vendaIdeal:0,qtd:0,custo:0});

  const hasIdeal = rows.some(r => r && r.VendaLojaIdeal !== null && r.VendaLojaIdeal !== undefined && isFinite(Number(r.VendaLojaIdeal)));

  if(!hasIdeal || tot.vendaIdeal === 0){
    vendaEl.textContent = "-";
    lucroEl.textContent = "-";
    precoEl.textContent = "-";
    margemEl.textContent = "-";
    roiEl.textContent = "-";
    if (hintEl) hintEl.style.display = "";
    lucroEl.className = "resumo-value";
    return;
  }

  const lucroIdeal = tot.vendaIdeal - tot.custo;
  const precoUnIdeal = (tot.qtd > 0) ? (tot.vendaIdeal / tot.qtd) : 0;
  const margemIdeal = (tot.vendaIdeal !== 0) ? (lucroIdeal / tot.vendaIdeal) : 0;
  const roiIdeal = (tot.custo !== 0) ? (lucroIdeal / tot.custo) : 0;

  vendaEl.textContent = fmtMoney(tot.vendaIdeal);
  lucroEl.textContent = fmtMoney(lucroIdeal);
  precoEl.textContent = fmtMoney(precoUnIdeal);
  margemEl.textContent = fmtPct(margemIdeal);
  roiEl.textContent = fmtNum(roiIdeal, 2);

  lucroEl.className = "resumo-value " + (lucroIdeal < 0 ? "negativo" : "");
  if (hintEl) hintEl.style.display = "none";
}




function fmtPP(v){
  if(v===null || v===undefined || !isFinite(Number(v))) return "-";
  const n = Number(v);
  const s = (n>=0?"+":"") + n.toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  return s;
}

function setDeltaEl(el, value, isMoney=false, isPP=false){
  if(!el) return;
  if(value===null || value===undefined || !isFinite(Number(value))){
    el.textContent = "-";
    el.className = "resumo-value";
    return;
  }
  const n = Number(value);
  el.textContent = isMoney ? fmtMoney(n) : (isPP ? fmtPP(n) : fmtNum(n,2));
  el.className = "resumo-value " + (n < 0 ? "negativo" : "");
}

function atualizarComparativoIdeal(){
  const elDV = document.getElementById("compDeltaVenda");
  const elDVP = document.getElementById("compDeltaVendaPct");
  const elDL = document.getElementById("compDeltaLucro");
  const elDLP = document.getElementById("compDeltaLucroPct");
  const elDM = document.getElementById("compDeltaMargemPP");
  const elDR = document.getElementById("compDeltaRoiPP");
  if(!elDV || !elDVP || !elDL || !elDLP || !elDM || !elDR) return;

  const rows = Array.isArray(state.resultados) ? state.resultados : [];
  const hasIdeal = rows.some(r => r && r.VendaLojaIdeal !== null && r.VendaLojaIdeal !== undefined && isFinite(Number(r.VendaLojaIdeal)));

  const cur = rows.reduce((acc,r)=>{
    acc.venda += Number(r.VendaLoja)||0;
    acc.lucro += Number(r.Lucro)||0;
    acc.custo += Number(r.CustoTotal)||0;
    return acc;
  }, {venda:0,lucro:0,custo:0});

  if(!hasIdeal){
    elDV.textContent = "-"; elDVP.textContent = "-";
    elDL.textContent = "-"; elDLP.textContent = "-";
    elDM.textContent = "-"; elDR.textContent = "-";
    return;
  }

  const ideal = rows.reduce((acc,r)=>{
    const vendaIdeal = (r && r.VendaLojaIdeal !== null && r.VendaLojaIdeal !== undefined) ? Number(r.VendaLojaIdeal) : 0;
    acc.venda += isFinite(vendaIdeal) ? vendaIdeal : 0;
    acc.custo += Number(r.CustoTotal)||0;
    return acc;
  }, {venda:0,custo:0});
  ideal.lucro = ideal.venda - ideal.custo;

  const margemCur = (cur.venda !== 0) ? (cur.lucro / cur.venda) : 0;
  const margemIdeal = (ideal.venda !== 0) ? (ideal.lucro / ideal.venda) : 0;
  const roiCur = (cur.custo !== 0) ? (cur.lucro / cur.custo) : 0;
  const roiIdeal = (ideal.custo !== 0) ? (ideal.lucro / ideal.custo) : 0;

  const dVenda = ideal.venda - cur.venda;
  const dLucro = ideal.lucro - cur.lucro;
  const dMargemPP = (margemIdeal - margemCur) * 100;
  const dRoiPP = (roiIdeal - roiCur) * 100;

  setDeltaEl(elDV, dVenda, true, false);
  setDeltaEl(elDL, dLucro, true, false);
  setDeltaEl(elDM, dMargemPP, false, true);
  setDeltaEl(elDR, dRoiPP, false, true);

  const dvPct = (cur.venda !== 0) ? (dVenda / cur.venda) : null;
  const dlPct = (cur.lucro !== 0) ? (dLucro / cur.lucro) : null;

  elDVP.textContent = (dvPct===null) ? "-" : ((dvPct>=0?"+":"") + (dvPct*100).toLocaleString("pt-BR",{minimumFractionDigits:2,maximumFractionDigits:2}) + "% vs atual");
  elDLP.textContent = (dlPct===null) ? "-" : ((dlPct>=0?"+":"") + (dlPct*100).toLocaleString("pt-BR",{minimumFractionDigits:2,maximumFractionDigits:2}) + "% vs atual");
  elDVP.className = "resumo-mini " + (dVenda<0 ? "negativo" : "");
  elDLP.className = "resumo-mini " + (dLucro<0 ? "negativo" : "");
}

function getDetalheIdealRows(){
  const rows = Array.isArray(state.resultados) ? state.resultados : [];
  const hasIdeal = rows.some(r => r && r.VendaLojaIdeal !== null && r.VendaLojaIdeal !== undefined && isFinite(Number(r.VendaLojaIdeal)));
  if(!hasIdeal) return [];
  return rows.map(r=>{
    const custo = Number(r.CustoTotal)||0;
    const vendaAtual = Number(r.VendaLoja)||0;
    const lucroAtual = Number(r.Lucro)||0;
    const roiAtual = (custo!==0) ? (lucroAtual/custo) : 0;

    const vendaIdeal = Number(r.VendaLojaIdeal);
    const lucroIdeal = (isFinite(vendaIdeal) ? vendaIdeal : 0) - custo;
    const roiIdeal = (custo!==0) ? (lucroIdeal/custo) : 0;

    return {
      SKU: r.SKU,
      Departamento: r.Departamento,
      Qtd: Number(r.Qtd)||0,
      CustoTotal: custo,
      VendaAtual: vendaAtual,
      LucroAtual: lucroAtual,
      ROIAtual: roiAtual,
      VendaIdeal: isFinite(vendaIdeal) ? vendaIdeal : 0,
      LucroIdeal: lucroIdeal,
      ROIIdeal: roiIdeal,
      DeltaLucro: lucroIdeal - lucroAtual
    };
  });
}

function renderDetalheIdeal(){
  const tbl = document.getElementById("tblDetalheIdeal");
  if(!tbl) return;
  const tbody = tbl.querySelector("tbody");
  if(!tbody) return;

  const filtroEl = document.getElementById("filtroIdeal");
  const sortEl = document.getElementById("sortIdeal");

  let rows = getDetalheIdealRows();
  const q = String((filtroEl && filtroEl.value) ? filtroEl.value : "").trim().toLowerCase();
  if(q){
    rows = rows.filter(r => String(r.SKU||"").toLowerCase().includes(q) || String(r.Departamento||"").toLowerCase().includes(q));
  }

  const sortKey = sortEl ? String(sortEl.value||"") : "deltaLucro_desc";
  const cmpNum = (a,b, key, dir=1)=> ( (Number(a[key])||0) - (Number(b[key])||0) ) * dir;

  switch(sortKey){
    case "roiIdeal_asc": rows.sort((a,b)=>cmpNum(a,b,"ROIIdeal", 1)); break;
    case "roiIdeal_desc": rows.sort((a,b)=>cmpNum(a,b,"ROIIdeal", -1)); break;
    case "vendaIdeal_desc": rows.sort((a,b)=>cmpNum(a,b,"VendaIdeal", -1)); break;
    case "lucroIdeal_desc": rows.sort((a,b)=>cmpNum(a,b,"LucroIdeal", -1)); break;
    case "deltaLucro_desc":
    default: rows.sort((a,b)=>cmpNum(a,b,"DeltaLucro", -1)); break;
  }

  if(rows.length === 0){
    tbody.innerHTML = `<tr><td colspan="11" class="muted" style="padding:12px;">Sem dados IDEAL para exibir (preencha a Margem mínima e clique em <b>Sugerir Markup</b>).</td></tr>`;
    return;
  }

  tbody.innerHTML = rows.map(r=>`
    <tr>
      <td>${r.SKU||""}</td>
      <td>${r.Departamento||""}</td>
      <td class="num">${fmtNum(r.Qtd,0)}</td>
      <td class="num">${fmtMoney(r.CustoTotal)}</td>
      <td class="num">${fmtMoney(r.VendaAtual)}</td>
      <td class="num ${r.LucroAtual<0?"negativo":""}">${fmtMoney(r.LucroAtual)}</td>
      <td class="num ${r.ROIAtual<0?"negativo":""}">${fmtNum(r.ROIAtual,2)}</td>
      <td class="num">${fmtMoney(r.VendaIdeal)}</td>
      <td class="num ${r.LucroIdeal<0?"negativo":""}">${fmtMoney(r.LucroIdeal)}</td>
      <td class="num ${r.ROIIdeal<0?"negativo":""}">${fmtNum(r.ROIIdeal,2)}</td>
      <td class="num ${r.DeltaLucro<0?"negativo":""}">${fmtMoney(r.DeltaLucro)}</td>
    </tr>
  `).join("");
}



function renderResultados(){
  const tbody = $("#tblResultado tbody");
  tbody.innerHTML = "";
  state.resultados.forEach((r) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>${r.SKU}</td>
      <td>${r.Departamento}</td>
      <td class="num">${fmtNum(r.Qtd,0)}</td>
      <td class="num">${fmtMoney(r.Compra)}</td>
      <td class="num">${fmtMoney(r.Encargo)}</td>
      <td class="num">${fmtMoney(r.CustoTotal)}</td>
      <td class="num">${fmtMoney(r.CustoUn)}</td>
      <td class="num">${fmtPct(r.CustoCompraPct)}</td>
      <td class="num">${fmtPct(r.MarkupLoja)}</td>
      <td class="num">${fmtMoney(r.VendaLoja)}</td>
      <td class="num">${fmtMoney(r.PrecoSugeridoUn)}</td>
      <td class="num ${r.Lucro<0?"negativo":""}">${fmtMoney(r.Lucro)}</td>
      <td class="num ${r.ROI<0?"negativo":""}">${fmtNum(r.ROI,2)}</td>
      <td class="num ${r.MargemVenda<0?"negativo":""}">${fmtPct(r.MargemVenda)}</td>
      <td class="num">${(r.MarkupLojaIdeal===null || r.MarkupLojaIdeal===undefined) ? "-" : fmtPct(r.MarkupLojaIdeal)}</td>
      <td class="num">${(r.VendaLojaIdeal===null || r.VendaLojaIdeal===undefined) ? "-" : fmtMoney(r.VendaLojaIdeal)}</td>
      <td class="num">${(r.PrecoUnIdeal===null || r.PrecoUnIdeal===undefined) ? "-" : fmtMoney(r.PrecoUnIdeal)}</td>
`;
    tbody.appendChild(tr);
  });
  atualizarResumoPrecificacao();
  atualizarResumoPrecificacaoIdeal();
  atualizarComparativoIdeal();
  renderDetalheIdeal();
  // Margem desejada informada pelo usuário (em %) no input do topo.
  // Mantém a mesma regra de parsing usada no botão "Sugerir Markup".
  const metaPct = parsePctInput(document.getElementById('inpMargemMin')?.value);
  renderDashboard(state.resultados, metaPct);
}


/** Parâmetros modal **/
function renderParametrosModal(params){
  // Globais
  const tbodyG = $("#tblParamsGlobais tbody");
  tbodyG.innerHTML = "";
  
  const pctGlobals = new Set(["PIS_COFINS","TAXA_CARTAO","MARGEM_CD","ALIQ_ICMS_SAIDA_CD","ALIQ_CREDITO_ICMS_ENTRADA"]);
  Object.entries(params.globais).forEach(([k,v])=>{
    const isPct = pctGlobals.has(k);
    const tr = document.createElement("tr");
    const showVal = isPct ? fmtPct(Number(v)) : v;
    const suffix = isPct ? " %" : "";
    tr.innerHTML = `
      <td class="smallmono">${k}</td>
      <td class="num">
        <div class="inpwrap">
          <input data-gk="${k}" data-scale="${isPct ? "pct" : "raw"}" value="${showVal}"/>
          <span class="suffix">${suffix}</span>
        </div>
      </td>
    `;
    tbodyG.appendChild(tr);
  });

  tbodyG.querySelectorAll("input[data-gk]").forEach(inp=>{
    inp.addEventListener("input", ()=>{
      const k = inp.dataset.gk;
      params.globais[k] = toNumber(inp.value);
    });
  });

  // Dept
  const tbodyD = $("#tblParamsDept tbody");
  tbodyD.innerHTML = "";
  params.dept.forEach((d, idx)=>{
    const tr = document.createElement("tr");

    const showMVA = (toNumber(d.MVA) * 100).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const showMarkup = (toNumber(d.MarkupLoja) * 100).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const showAgreg = (toNumber(d.AgregadoCD) * 100).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

    tr.innerHTML = `
      <td><input data-di="${idx}" data-dk="Departamento" value="${escapeHtml(d.Departamento)}"/></td>
      <td class="num">
        <div class="inpwrap">
          <input data-di="${idx}" data-dk="MVA" data-scale="pct" value="${showMVA}"/>
          <span class="suffix">%</span>
        </div>
      </td>
      <td class="num">
        <div class="inpwrap">
          <input data-di="${idx}" data-dk="MarkupLoja" data-scale="pct" value="${showMarkup}"/>
          <span class="suffix">%</span>
        </div>
      </td>
      <td class="num">
        <div class="inpwrap">
          <input data-di="${idx}" data-dk="AgregadoCD" data-scale="pct" value="${showAgreg}"/>
          <span class="suffix">%</span>
        </div>
      </td>
    `;
    tbodyD.appendChild(tr);
  });

  tbodyD.querySelectorAll("input[data-di]").forEach(inp=>{
    inp.addEventListener("input", ()=>{
      const i = Number(inp.dataset.di);
      const k = inp.dataset.dk;
      if (k === "Departamento") {
        params.dept[i][k] = inp.value;
      } else {
        const n = toNumber(inp.value);
        const scaled = (inp.dataset.scale === "pct") ? (n/100) : n;
        params.dept[i][k] = scaled;
      }
    });
  });
}

/** Cadastros modal **/
function renderCadastros(){
  const tbodyL = $("#tblLojas tbody");
  tbodyL.innerHTML = "";
  state.lojas.slice(0, 300).forEach(l=>{
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td class="num">${toNumber(l.Loja)}</td>
      <td>${safeText(l.RazaoSocial || l["Razão Social"] || "-")}</td>
      <td>${safeText(l.Cidade)}</td>
      <td>${safeText(l.UF)}</td>
      <td>${safeText(l["Regime 2025"])}</td>
    `;
    tbodyL.appendChild(tr);
  });

  const tbodyI = $("#tblIcms tbody");
  tbodyI.innerHTML = "";
  const ufs = Object.keys(state.ufToRegiao).sort();
  ufs.forEach(uf=>{
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>${uf}</td>
      <td>${state.ufToRegiao[uf] ?? ""}</td>
      <td class="num">${fmtPct(toNumber(state.ufToIcmsInterno[uf] ?? 0))}</td>
    `;
    tbodyI.appendChild(tr);
  });
}

/** CSV import **/
function parseCSV(text){
  // simples, aceita ; ou ,
  const lines = text.split(/\r?\n/).filter(l => l.trim().length);
  if(!lines.length) return [];
  const delim = lines[0].includes(";") ? ";" : ",";
  const rows = lines.map(l => l.split(delim).map(c => c.replace(/^"|"$/g,"").trim()));
  const header = rows[0].map(h => h.toLowerCase());
  const data = rows.slice(1).map(cols=>{
    const get = (names) => {
      for (const n of names){
        const idx = header.indexOf(n.toLowerCase());
        if (idx >= 0) return cols[idx];
      }
      return "";
    };
    return {
      SKU: get(["sku/descrição","sku","descricao","descrição"]),
      Departamento: get(["departamento"]),
      Quantidade: get(["quantidade","qtd"]),
      Compra: get(["preço de compra (r$)","preco de compra","compra","valor mercadoria (r$)"]),
      Frete1: get(["frete 1 (fornecedor → cd) (r$)","frete 1","frete1"]),
      Frete2: get(["frete 2 (cd→loja)","frete 2","frete2"]),
      UFOrig: get(["uf orig","uf origem","uf"]),
      CodDestino: get(["cód destino","cod destino","loja","loja (nº)"]),
      Importado: get(["importado"]),
      Entrega: get(["entrega"]),
    };
  });
  return data;
}

function resultadosToCSV(){
  const cols = [
    "SKU/Descrição","Departamento","Qtd","Compra","Encargo","Custo Total","Custo Unidade","Custo/Compra %","Markup Loja","Venda Loja","Preço Sugerido (UN)","Lucro","ROI","Margem/Venda","Markup Loja Ideal","Venda Loja (Ideal)","Preço UN (Ideal)","UF Orig","UF Dest","ICMS Inter","ICMS Int"
  ];
  const lines = [cols.join(";")];
  state.resultados.forEach(r=>{
    const row = [
      r.SKU, r.Departamento, r.Qtd,
      r.Compra, r.Encargo, r.CustoTotal, r.CustoUn, r.CustoCompraPct,
      r.MarkupLoja, r.VendaLoja, r.PrecoSugeridoUn, r.Lucro, r.ROI, r.MargemVenda,
      (r.MarkupLojaIdeal===null || r.MarkupLojaIdeal===undefined) ? "" : r.MarkupLojaIdeal,
      (r.VendaLojaIdeal===null || r.VendaLojaIdeal===undefined) ? "" : r.VendaLojaIdeal,
      (r.PrecoUnIdeal===null || r.PrecoUnIdeal===undefined) ? "" : r.PrecoUnIdeal,
      r.UFOrig, r.UFDest, r.ICMSInter, r.ICMSInt
    ].map(v => (typeof v === "number") ? String(v).replace(".", ",") : String(v).replaceAll(";", ","));
    lines.push(row.join(";"));
  });
  return lines.join("\n");
}

/** Main **/
async function init(){
  state.lojas = await loadJSON("data/lojas.json");
  const icms = await loadJSON("data/icms_base.json");
  state.ufToRegiao = icms.uf_to_regiao;
  state.ufToIcmsInterno = icms.uf_to_icms_interno;

  state.paramsGlobais = await loadJSON("data/parametros_globais.json");
  state.paramsDept = await loadJSON("data/dept_parametros.json");
  // inicial: começa vazio (1 linha em branco)
  addEntradaRow();
renderCadastros();

  // buttons
  $("#btnAddLinha").addEventListener("click", ()=> addEntradaRow());
  $("#btnLimpar").addEventListener("click", ()=> { state.entradas=[]; state.resultados=[]; renderEntradas(); renderResultados(); });

  function executarCalculo(opts = { sugerirMarkup: false }){
    const params = getParametros();
    const margemMin = parsePctInput($("#inpMargemMin")?.value);
    const deveSugerir = Boolean(opts.sugerirMarkup) || (margemMin > 0);

    state.resultados = state.entradas
      .filter(e => safeText(e.SKU) || safeText(e.Departamento) || toNumber(e.Compra) > 0)
      .map(e => {
        const ufDest = findLojaUf(e.CodDestino);
        const entryBase = {
          SKU: e.SKU,
          Departamento: e.Departamento,
          Quantidade: e.Quantidade,
          Compra: e.Compra,
          Frete1: e.Frete1,
          Frete2: e.Frete2,
          UFOrig: e.UFOrig,
          UFDest: ufDest,
          CodDestino: e.CodDestino,
          Importado: e.Importado,
          Entrega: e.Entrega,
        };

        const res = calcularItem(entryBase, params);
        if (deveSugerir && margemMin > 0){
          // ✅ Igual ao Excel: ((CustoTotal/Compra)/(1-margem)) - 1
          const compra = toNumber(entryBase.Compra);
          res.MarkupLojaIdeal = (compra > 0 && margemMin < 1)
            ? (((toNumber(res.CustoTotal) / compra) / (1 - margemMin)) - 1)
            : null;
          res.VendaLojaIdeal = (res.MarkupLojaIdeal !== null && compra > 0)
            ? (compra * (1 + Number(res.MarkupLojaIdeal)))
            : null;
          const qtd = toNumber(entryBase.Quantidade);
          res.PrecoUnIdeal = (res.VendaLojaIdeal !== null && qtd > 0)
            ? (Number(res.VendaLojaIdeal) / qtd)
            : null;
        } else {
          res.MarkupLojaIdeal = null;
          res.VendaLojaIdeal = null;
          res.PrecoUnIdeal = null;
        }
        return res;
      });

    renderResultados();
  }

  $("#btnCalcular").addEventListener("click", ()=> executarCalculo({ sugerirMarkup: false }));
  $("#btnSugerirMarkup").addEventListener("click", ()=> executarCalculo({ sugerirMarkup: true }));

  $("#btnBaixarCSV").addEventListener("click", ()=>{
    const csv = resultadosToCSV();
    downloadText("resultado_precificacao.csv", csv);
  });

  // Modals
  const modalParams = $("#modalParametros");
  const modalCad = $("#modalCadastros");

  $("#btnParametros").addEventListener("click", ()=>{
    const p = getParametros();
    renderParametrosModal(p);
    modalParams.showModal();

    $("#btnSalvarParametros").onclick = () => {
      setParametros(p);
      modalParams.close();
    };
    $("#btnRestaurarParametros").onclick = () => {
      localStorage.removeItem(STORAGE_KEY);
      const p2 = getParametros();
      renderParametrosModal(p2);
    };
  });

  $("#btnCadastros").addEventListener("click", ()=>{
    renderCadastros();
    modalCad.showModal();
  });

  // CSV import
  $("#csvInput").addEventListener("change", async (e)=>{
    const file = e.target.files?.[0];
    if(!file) return;
    const txt = await file.text();
    const rows = parseCSV(txt);
    state.entradas = rows.map(r => ({
      SKU: r.SKU,
      Departamento: r.Departamento,
      Quantidade: r.Quantidade,
      Compra: r.Compra,
      Frete1: r.Frete1,
      Frete2: r.Frete2,
      UFOrig: r.UFOrig,
      CodDestino: r.CodDestino,
      Importado: r.Importado || "Não",
      Entrega: r.Entrega || "Via CD",
    }));
    renderEntradas();
  });
}

init().catch(err=>{
  console.error(err);
  alert("Erro ao iniciar: " + err.message + "\n\nDica: rode via servidor local (Live Server / http://localhost) para o carregamento dos JSON.");
});


function classeNegativo(valor){
  return Number(valor) < 0 ? "negativo" : "";
}



function aplicarRegrasFreteUI(){
  try{
    const linhas = document.querySelectorAll("[data-entry-row]");
    linhas.forEach(linha=>{
      const selEntrega = linha.querySelector("select[name='Entrega'], select[data-field='Entrega'], select[id*='Entrega']");
      const inpFrete2 = linha.querySelector("input[name='Frete2'], input[data-field='Frete2'], input[id*='Frete2']");
      if(!selEntrega || !inpFrete2) return;
      const direta = String(selEntrega.value||"").toLowerCase().includes("direta");
      if(direta){
        inpFrete2.value = "";
        inpFrete2.disabled = true;
        inpFrete2.classList.add("disabled-field");
        inpFrete2.placeholder = "N/A (Direta)";
      }else{
        inpFrete2.disabled = false;
        inpFrete2.classList.remove("disabled-field");
        if(inpFrete2.placeholder === "N/A (Direta)") inpFrete2.placeholder = "";
      }
    });
  }catch(e){}
}
document.addEventListener('change', (e)=>{
  const t = e.target;
  if(!t) return;
  const isEntrega = (t.matches && (t.matches("select[name='Entrega']") || t.matches("select[data-field='Entrega']") || String(t.id||"").includes("Entrega")));
  if(isEntrega) aplicarRegrasFreteUI();
});

document.addEventListener('DOMContentLoaded', ()=>{
  aplicarRegrasFreteUI();
  const f = document.getElementById('filtroIdeal');
  const s = document.getElementById('sortIdeal');
  if(f) f.addEventListener('input', ()=>renderDetalheIdeal());
  if(s) s.addEventListener('change', ()=>renderDetalheIdeal());
});


/** === Dashboard (tomada de decisão) === **/
// linhasCalc: linhas já calculadas (resultado). Se não for informado, usa state.resultados.
// margemMetaPct: meta (em %), opcional (ex.: 40)


function renderDashboard(resultados, metaPct){
  const dashRoot = document.getElementById('dashDecisao');
  if (!dashRoot) return;

  const has = Array.isArray(resultados) && resultados.length > 0;

  const compra = has ? resultados.reduce((s,r)=>s + num(r.compra), 0) : 0;
  const encargo = has ? resultados.reduce((s,r)=>s + num(r.encargo), 0) : 0;
  const custo_total = has ? resultados.reduce((s,r)=>s + num(r.custo_total), 0) : 0;
  const venda_atual = has ? resultados.reduce((s,r)=>s + num(r.venda_loja), 0) : 0;
  const lucro_atual = has ? resultados.reduce((s,r)=>s + num(r.lucro), 0) : 0;

  const venda_ideal = has ? resultados.reduce((s,r)=>s + num(r.venda_loja_ideal), 0) : 0;
  const lucro_ideal = has ? resultados.reduce((s,r)=>s + num(r.lucro_ideal), 0) : 0;

  const gap_venda = venda_ideal - venda_atual;
  const gap_lucro = lucro_ideal - lucro_atual;

  // Encargos (decomposição aproximada)
  const margemCDPct = num((state.params && state.params.globals && state.params.globals.MARGEM_CD) ? state.params.globals.MARGEM_CD : 0) / 100;

  let frete_total = 0;
  let margem_cd_total = 0;

  if (has){
    for (const r of resultados){
      const dbg = r._debug || {};
      const frete = num(dbg.freteTotal);
      frete_total += frete;

      // regra prática: margem CD só faz sentido quando a entrega é Via CD
      const entrega = String(dbg.entrega || '').toLowerCase();
      if (entrega.includes('cd')){
        // base aproximada para margem do CD: compra + fretes
        const base = num(r.compra) + frete;
        margem_cd_total += Math.max(0, base * margemCDPct);
      }
    }
  }

  let tributos_total = Math.max(0, encargo - frete_total - margem_cd_total);

  // helpers
  const setVal = (id, v, fmtFn, negClass=false)=>{
    const el = document.getElementById(id);
    if (!el) return;
    if (!has){
      el.textContent = '–';
      el.classList.remove('neg');
      return;
    }
    el.textContent = fmtFn(v);
    if (negClass){
      el.classList.toggle('neg', v < 0);
    }
  };

  // KPIs
  // KPIs do dashboard (IDs definidos no index.html)
  setVal('kpi_compra', compra, fmtBRL);
  setVal('kpi_encargo', encargo, fmtBRL);
  setVal('kpi_custo_total', custo_total, fmtBRL);
  setVal('kpi_venda_atual', venda_atual, fmtBRL);
  setVal('kpi_lucro_atual', lucro_atual, fmtBRL, true);

  setVal('kpi_venda_ideal', venda_ideal, fmtBRL);
  setVal('kpi_lucro_ideal', lucro_ideal, fmtBRL, true);
  setVal('kpi_gap_venda', gap_venda, fmtBRL, true);
  setVal('kpi_gap_lucro', gap_lucro, fmtBRL, true);

  // Gráficos
  drawCompareBars('chartCompareVenda', ['Venda Atual', 'Venda Ideal'], [venda_atual, venda_ideal], fmtBRL);
  drawCompareBars('chartCompareLucro', ['Lucro Atual', 'Lucro Ideal'], [lucro_atual, lucro_ideal], fmtBRL);

  const pieData = [
    { label: 'Frete', value: frete_total, color: '#2563eb' },
    { label: 'Tributos', value: tributos_total, color: '#f59e0b' },
    { label: 'Margem CD', value: margem_cd_total, color: '#7c3aed' },
  ].filter(x => x.value > 0.00001);

  drawDonut('chartEncargosPie', pieData);
  renderLegend('legendEncargos', pieData, encargo);
}

function renderLegend(containerId, items, total){
  const box = document.getElementById(containerId);
  if (!box) return;
  if (!items || items.length===0 || total<=0){
    box.innerHTML = '<span class="muted">Sem dados de encargos.</span>';
    return;
  }

  const html = items.map(it => {
    const pct = (it.value / total) * 100;
    return `
      <div class="legend-item">
        <span class="swatch" style="background:${it.color}"></span>
        <span class="legend-label">${it.label}</span>
        <span class="legend-val">${fmtBRL(it.value)} • ${pct.toFixed(2).replace('.',',')}%</span>
      </div>`;
  }).join('');

  box.innerHTML = html;
}

function drawCompareBars(canvasId, labels, values, fmtFn){
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;

  const ctx = canvas.getContext('2d');
  const w = canvas.width = canvas.clientWidth * devicePixelRatio;
  const h = canvas.height = 240 * devicePixelRatio;

  ctx.clearRect(0,0,w,h);

  const padL = 22 * devicePixelRatio;
  const padR = 22 * devicePixelRatio;
  const padT = 18 * devicePixelRatio;
  const padB = 38 * devicePixelRatio;

  const maxV = Math.max(1, ...values.map(v => Math.abs(v)));
  const innerW = w - padL - padR;
  const innerH = h - padT - padB;

  // baseline
  const baseY = padT + innerH;
  ctx.strokeStyle = '#e5e7eb';
  ctx.lineWidth = 1 * devicePixelRatio;
  ctx.beginPath();
  ctx.moveTo(padL, baseY);
  ctx.lineTo(padL + innerW, baseY);
  ctx.stroke();

  const barW = innerW / (values.length*2);
  const gap = barW;

  const colors = ['#0f172a', '#14532d'];

  ctx.font = `${12*devicePixelRatio}px system-ui, -apple-system, Segoe UI, Roboto`;
  ctx.fillStyle = '#0f172a';

  values.forEach((v,i) => {
    const x = padL + gap/2 + i*(barW+gap);
    const barH = Math.round((Math.abs(v) / maxV) * innerH);
    const y = baseY - barH;

    ctx.fillStyle = colors[i % colors.length];
    ctx.fillRect(x, y, barW, barH);

    // value
    ctx.fillStyle = '#0f172a';
    const valTxt = fmtFn(v);
    ctx.fillText(valTxt, x, y - 6*devicePixelRatio);

    // label
    ctx.fillStyle = '#64748b';
    ctx.fillText(labels[i] || '', x, baseY + 18*devicePixelRatio);
  });
}

function drawDonut(canvasId, items){
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;

  const ctx = canvas.getContext('2d');
  const w = canvas.width = canvas.clientWidth * devicePixelRatio;
  const h = canvas.height = 260 * devicePixelRatio;
  ctx.clearRect(0,0,w,h);

  if (!items || items.length===0){
    ctx.fillStyle = '#94a3b8';
    ctx.font = `${13*devicePixelRatio}px system-ui, -apple-system, Segoe UI, Roboto`;
    ctx.fillText('Sem dados', 12*devicePixelRatio, 24*devicePixelRatio);
    return;
  }

  const total = items.reduce((s,x)=>s+x.value,0);
  const cx = w/2;
  const cy = h/2;
  const r = Math.min(w,h)*0.34;
  const inner = r*0.62;

  let ang = -Math.PI/2;
  for (const it of items){
    const slice = (it.value/total) * Math.PI*2;
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, r, ang, ang+slice);
    ctx.closePath();
    ctx.fillStyle = it.color;
    ctx.fill();
    ang += slice;
  }

  // hole
  ctx.beginPath();
  ctx.arc(cx, cy, inner, 0, Math.PI*2);
  ctx.fillStyle = '#ffffff';
  ctx.fill();

  // center label
  ctx.fillStyle = '#0f172a';
  ctx.font = `${14*devicePixelRatio}px system-ui, -apple-system, Segoe UI, Roboto`;
  ctx.textAlign = 'center';
  ctx.fillText('Encargos', cx, cy - 4*devicePixelRatio);
  ctx.fillStyle = '#64748b';
  ctx.font = `${12*devicePixelRatio}px system-ui, -apple-system, Segoe UI, Roboto`;
  ctx.fillText(fmtBRL(total), cx, cy + 16*devicePixelRatio);
  ctx.textAlign = 'start';
}



function clearCanvas(ctx, w, h){
  ctx.clearRect(0,0,w,h);
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0,0,w,h);
}

function desenharGraficoGapPreco(linhas){
  const canvas = document.getElementById("chartGapPreco");
  if(!canvas) return;
  const ctx = canvas.getContext("2d");
  const W = canvas.width, H = canvas.height;
  clearCanvas(ctx, W, H);

  const items = linhas
    .filter(r => r.VendaLojaIdeal !== null && r.VendaLojaIdeal !== undefined)
    .map(r => ({
      label: String(r.SKU || "").slice(0,10),
      gap: toNumber(r.VendaLojaIdeal) - toNumber(r.VendaLoja)
    }))
    .sort((a,b)=> Math.abs(b.gap) - Math.abs(a.gap))
    .slice(0, 10);

  if(items.length === 0){
    ctx.fillStyle = "#64748b";
    ctx.font = "12px sans-serif";
    ctx.fillText("Dica: informe a Margem mínima e clique em 'Sugerir Markup' para ver o Ideal.", 14, 24);
    return;
  }

  const padL = 60, padR = 18, padT = 14, padB = 34;
  const maxGap = Math.max(...items.map(i=>Math.abs(i.gap))) || 1;
  const barW = (W - padL - padR) / items.length;

  // eixo zero
  const y0 = padT + (H - padT - padB)/2;
  ctx.strokeStyle = "#e6e8ef";
  ctx.beginPath();
  ctx.moveTo(padL, y0);
  ctx.lineTo(W-padR, y0);
  ctx.stroke();

  // barras
  items.forEach((it, idx)=>{
    const x = padL + idx*barW + 6;
    const h = (Math.abs(it.gap)/maxGap) * (H - padT - padB)/2;
    const y = it.gap >= 0 ? (y0 - h) : y0;
    ctx.fillStyle = it.gap >= 0 ? "#0f172a" : "#c62828";
    ctx.fillRect(x, y, barW-12, h);

    // labels
    ctx.fillStyle = "#334155";
    ctx.font = "10px sans-serif";
    ctx.save();
    ctx.translate(x + (barW-12)/2, H - 10);
    ctx.rotate(-0.45);
    ctx.textAlign = "right";
    ctx.fillText(it.label, 0, 0);
    ctx.restore();
  });

  // y labels (approx)
  ctx.fillStyle = "#64748b";
  ctx.font = "10px sans-serif";
  ctx.textAlign = "right";
  ctx.fillText("+", padL-8, padT+10);
  ctx.fillText("-", padL-8, H-padB-4);
  ctx.textAlign = "left";
  ctx.fillText("Gap (Ideal - Atual)", padL, padT+10);
}

function desenharGraficoCompraLucro(linhas){
  const canvas = document.getElementById("chartCompraLucro");
  if(!canvas) return;
  const ctx = canvas.getContext("2d");
  const W = canvas.width, H = canvas.height;
  clearCanvas(ctx, W, H);

  const pts = linhas.map(r => ({
    x: toNumber(r.Compra),
    y: toNumber(r.Lucro),
    dept: String(r.Departamento||"")
  }));

  const padL = 60, padR = 18, padT = 14, padB = 34;
  const minX = 0;
  const maxX = Math.max(...pts.map(p=>p.x), 1);
  const minY = Math.min(...pts.map(p=>p.y), 0);
  const maxY = Math.max(...pts.map(p=>p.y), 1);

  // axes
  const x0 = padL, y0 = H - padB;
  ctx.strokeStyle = "#e6e8ef";
  ctx.beginPath();
  ctx.moveTo(x0, padT);
  ctx.lineTo(x0, y0);
  ctx.lineTo(W-padR, y0);
  ctx.stroke();

  // zero line (lucro=0)
  const yZero = (maxY-minY) ? (padT + (maxY-0)/(maxY-minY)*(y0-padT)) : y0;
  ctx.strokeStyle = "#eef1f6";
  ctx.beginPath();
  ctx.moveTo(x0, yZero);
  ctx.lineTo(W-padR, yZero);
  ctx.stroke();

  // points
  pts.forEach(p=>{
    const px = x0 + (p.x - minX)/(maxX - minX) * (W - padL - padR);
    const py = padT + (maxY - p.y)/(maxY - minY || 1) * (y0 - padT);
    ctx.fillStyle = p.y < 0 ? "#c62828" : "#0f172a";
    ctx.beginPath();
    ctx.arc(px, py, 3, 0, Math.PI*2);
    ctx.fill();
  });

  // labels
  ctx.fillStyle = "#64748b";
  ctx.font = "10px sans-serif";
  ctx.fillText("Compra (R$)", x0, padT+10);
  ctx.fillText("Lucro (R$)", 6, padT+10);
}