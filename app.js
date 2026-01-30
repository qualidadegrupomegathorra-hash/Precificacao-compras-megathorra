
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
function fmtMoney(v){
  const n = toNumber(v);
  return n.toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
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
      <td class="num">${(r.MarkupLojaIdeal===null || r.MarkupLojaIdeal===undefined) ? "-" : fmtPct(r.MarkupLojaIdeal,2)}</td>
`;
    tbody.appendChild(tr);
  });
  atualizarResumoPrecificacao();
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
    "SKU/Descrição","Departamento","Qtd","Compra","Encargo","Custo Total","Custo Unidade","Custo/Compra %","Markup Loja","Venda Loja","Preço Sugerido (UN)","Lucro","ROI","Margem/Venda","Markup Loja Ideal","UF Orig","UF Dest","ICMS Inter","ICMS Int"
  ];
  const lines = [cols.join(";")];
  state.resultados.forEach(r=>{
    const row = [
      r.SKU, r.Departamento, r.Qtd,
      r.Compra, r.Encargo, r.CustoTotal, r.CustoUn, r.CustoCompraPct,
      r.MarkupLoja, r.VendaLoja, r.PrecoSugeridoUn, r.Lucro, r.ROI, r.MargemVenda,
      (r.MarkupLojaIdeal===null || r.MarkupLojaIdeal===undefined) ? "" : r.MarkupLojaIdeal,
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
        } else {
          res.MarkupLojaIdeal = null;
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


