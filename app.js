import {criarProgresso} from "./rh-progresso.js";
import {authConfigured, initAuth, currentAccount, signIn, signOut, getToken} from "./rh-auth.js";
import {iniciarRelatorios} from "./relatorios-ui.js";
import {iniciarIndemnizacoes} from "./indemnizacoes-ui.js";
import * as AD from "./adendas-ui.js";
import * as LC from "./lancamentos-colunas.js";
import {iniciarPainel} from "./painel.js";
import {iniciarAcessos} from "./acessos-ui.js";
import {loadModulo, loadConfiguracoes, acessoTrocar, PODE_TROCAR_CODIGO, acessosListar, acessosGravar, acessosCodigo, gravarColaborador, gravarNovoMes, gravarLancamento, operarLancamentos, finalizarMes, indemnizacoesListar, adendaRegistar, adendaAplicar, adendaRevogar, colaboradoresChaves, transferirColaborador} from "./rh-api.js";
import {urlGravacao, guardarUrlGravacao, urlIndemnizacoes, guardarUrlIndemnizacoes, urlGuardada, sessaoAcesso, entrarComCodigo, sairAcesso, chaveAcesso, validarEmail, validarCodigo, CODIGO_MINIMO, actualizarChaveSessao, gerarCodigoTemporario, linkConfiguracao, lerConfiguracaoDoLink} from "./rh-acesso.js";
import * as M from "./rh-modulos.js";
import {criarFicha} from "./ficha.js";
import {iniciarLancamentos} from "./lancamentos-ui.js";
import {prepararSincronizacao, recalcularEmLotes} from "./rh-pendentes.js";
import {unirAdendas, semRetirados} from "./rh-folha.js";
"use strict";

// Sem sessão Microsoft: dados fictícios. Com sessão: dados do Excel via RH_API_Consultar (só leitura).
const mockEmployees = [
 {codigo:"0001",nome:"Colaborador Exemplo A",empresa:"Empresa A",departamento:"Administração",profissao:"Técnico administrativo",regime:"Mensal",estado:"Activo"},
 {codigo:"0002",nome:"Colaborador Exemplo B",empresa:"Empresa B",departamento:"Operações",profissao:"Motorista",regime:"Diário",estado:"Activo"},
 {codigo:"0001",nome:"Colaborador Exemplo C",empresa:"Empresa B",departamento:"Manutenção",profissao:"Mecânico",regime:"Hora",estado:"Inactivo"},
 {codigo:"0004",nome:"Colaborador Exemplo D",empresa:"Empresa C",departamento:"Financeiro",profissao:"Contabilista",regime:"Mensal",estado:"Activo"}
];
const MAX_LINHAS = 300;
const LOTE_RECALCULO = 40; // Pendentes por execução do Office Script no «Carregar mês»
const $ = id => document.getElementById(id);
const labels={dashboard:"Visão geral",painel:"Dashboard RH",colaboradores:"Colaboradores",adendas:"Adendas",salarios:"Lançamento salarial",ferias:"Férias",indemnizacoes:"Indemnizações",relatorios:"Relatórios",acessos:"Acessos",configuracoes:"Configurações"};
// Página -> módulos do fluxo de que precisa.
const precisa={dashboard:["funcionarios","contratos","lancamentos","ferias"],colaboradores:["funcionarios","contratos"],adendas:["contratos","funcionarios"],salarios:["lancamentos","funcionarios"],ferias:["ferias"],indemnizacoes:["funcionarios"]};

const dados={};          // módulo -> {tabelas, carregado}
const pedidos={};        // módulo -> Promise em curso
let ligado=false, paginaActual="dashboard", utilizadorActual=null;

function go(page,foco){
 if(page==="contratos"){page="colaboradores";foco=foco||"colab-contratos"} // a antiga página Contratos faz agora parte de Colaboradores
 if(page==="configuracoes"){if(utilizadorActual?.perfil!=="Superadministrador"){showToast("As Configurações são só para o Superadministrador.");return}window.location.href="configuracoes.html";return;}
 if(!Object.hasOwn(labels,page))return;
 paginaActual=page;
 document.querySelectorAll(".page").forEach(el=>el.classList.toggle("active",el.id===page));
 document.querySelectorAll("[data-page]").forEach(el=>el.classList.toggle("active",el.dataset.page===page));
 $("crumb").textContent=labels[page];
 $("sidebar").classList.remove("open");
 const alvo=foco&&$(foco);
 if(alvo)requestAnimationFrame(()=>alvo.scrollIntoView({behavior:"smooth",block:"start"}));else window.scrollTo({top:0,behavior:"instant"});
 if(ligado)(precisa[page]||[]).forEach(m=>carregar(m));
 if(page==="painel")painel.abrir();
 if(page==="relatorios")relatorios.abrir();
 if(page==="indemnizacoes")indemn.abrir();
 if(page==="acessos"){if(ligado&&utilizadorActual?.perfil==="Superadministrador")acessosPag.abrir();else acessosPag.limpar()}
}
document.querySelectorAll("[data-page]").forEach(el=>el.addEventListener("click",()=>go(el.dataset.page)));
document.querySelectorAll("[data-go]").forEach(el=>el.addEventListener("click",()=>go(el.dataset.go,el.dataset.foco)));
$("menu-toggle").addEventListener("click",()=>$("sidebar").classList.toggle("open"));
function showToast(message){const t=$("toast");t.textContent=message;t.classList.add("show");clearTimeout(showToast.timer);showToast.timer=setTimeout(()=>t.classList.remove("show"),4500)}
// ---------- lançamentos gravados em segundo plano: o Excel Online demora ~15–20 s por gravação ----------
// As gravações vão em fila (uma de cada vez no mesmo ficheiro) e o mês só é relido quando a fila do mês acaba:
// assim nenhuma alteração se perde nem é tapada por uma leitura feita antes de ela chegar ao Excel.
const pendentes=new Map(); // "ano-mes|Empresa|Codigo" -> {inicio, emFila, fim?, erro?}
let filaGravacao=Promise.resolve();
let operacaoMes=false;
const segs=ms=>Math.max(0,Math.round(ms/1000));
function rotuloPendente(p){if(p.erro)return"Erro ao gravar";if(p.fim)return"Gravado · "+segs(p.fim-p.inicio)+" s";return(p.emFila?"Na fila… ":"A gravar… ")+segs(Date.now()-p.inicio)+" s"}
function gravacaoActiva(k){const p=pendentes.get(k);return Boolean(p&&!p.fim&&!p.erro)}
function actualizarPendentes(){
 document.querySelectorAll("[data-pendente]").forEach(b=>{const p=pendentes.get(b.dataset.pendente);if(p)b.textContent=rotuloPendente(p)});
 if(![...pendentes.keys()].some(gravacaoActiva)){clearInterval(actualizarPendentes.timer);actualizarPendentes.timer=null}
}
async function relerMesSeLivre(ano,mes){
 const pre=ano+"-"+mes+"|";
 if([...pendentes.keys()].some(k=>k.startsWith(pre)&&gravacaoActiva(k)))return; // ainda há gravações deste mês na fila
 try{await pedidos.lancamentos}catch{} // uma leitura já em curso foi pedida antes da gravação: espera e lê de novo
 meses.delete(ano+"-"+mes);mesesCompletos=false;
 try{await carregarLancamentos({ano,mes})}catch{}
 if([...pendentes.keys()].some(k=>k.startsWith(pre)&&gravacaoActiva(k)))return;
 for(const[k,p]of pendentes)if(k.startsWith(pre)&&p.fim&&!p.erro)pendentes.delete(k);
 renderSalarios();
}
function gravarEmFundo({ano,mes,chave,pedido}){
 if(operacaoMes){showToast("Aguarde a operação do mês terminar.");return}
 const k=ano+"-"+mes+"|"+chave,quem=chave.replace("|"," | ");
 if(gravacaoActiva(k)){showToast("Este lançamento ainda está a ser gravado.");return}
 const naFila=[...pendentes.keys()].filter(gravacaoActiva).length;
 const p={inicio:Date.now(),emFila:naFila>0};pendentes.set(k,p);renderSalarios();
 showToast(naFila?"Na fila: "+quem+" (grava a seguir às "+naFila+" anterior(es)).":"A gravar "+quem+"… O Excel demora cerca de 15–20 s; pode continuar a trabalhar.");
 if(!actualizarPendentes.timer)actualizarPendentes.timer=setInterval(actualizarPendentes,1000);
 filaGravacao=filaGravacao.then(async()=>{
  p.emFila=false;actualizarPendentes();
  try{
   const res=await gravarLancamento(pedido,{credenciais:sessaoAcesso(),url:urlGravacao()});
   p.fim=Date.now();
   showToast("Alteração gravada: "+quem+" em "+segs(p.fim-p.inicio)+" s. Fórmulas recalculadas no Excel.");
   if(actualizarLinha(ano,mes,chave,res.linha)){pendentes.delete(k);renderSalarios();actualizarPendentes()}
   else{actualizarPendentes();p.reler=true;relerMesSeLivre(ano,mes)}
  }catch(e){
   p.erro=e.message||String(e);actualizarPendentes();renderSalarios();
   showToast("Não gravado ("+quem+", "+segs(Date.now()-p.inicio)+" s): "+p.erro);
   if([...pendentes.values()].some(x=>x.reler))relerMesSeLivre(ano,mes);
  }
 });
}
// Substitui na cache só a linha gravada, com os valores recalculados que o Office Script devolve.
// As outras linhas (e as que ainda estão a gravar) ficam como estão. Devolve false se não houver linha.
function actualizarLinha(ano,mes,chave,linhaExcel){
 if(!linhaExcel)return false;
 const igual=l=>M.numero(M.campo(l,"Ano"))===ano&&M.mes(M.campo(l,"Mês","Mes"))===mes&&M.chaveRH(M.campo(l,"Empresa"),M.campo(l,"Codigo"))===chave;
 const listas=[dados.lancamentos?.tabelas?.["tbl_lançamento"],meses.get(ano+"-"+mes)].filter(Array.isArray);
 let feito=false;
 for(const lista of listas)for(const l of lista)if(igual(l)){
  for(const[h,v]of Object.entries(linhaExcel))l[h]=v==null?"":(typeof v==="number"?String(v):v);
  feito=true;
 }
 return feito;
}
document.querySelectorAll("[data-action]").forEach(el=>el.addEventListener("click",()=>showToast("Gravação ainda não activada neste módulo. Já disponível: criar e editar colaboradores.")));

// ---------- utilitários de tabela ----------
function cell(row,value,opts={}){const td=document.createElement("td");if(opts.num)td.className="num";const node=document.createElement(opts.strong?"strong":"span");node.textContent=value??"";td.append(node);row.append(td);return td}
function stateCell(row,estado){const td=document.createElement("td"),b=document.createElement("span");b.className="state"+(M.activo(estado)?"":" off");b.textContent=estado||"—";td.append(b);row.append(td)}
function emptyRow(body,cols,text,cls="no-data"){const tr=document.createElement("tr"),td=document.createElement("td");td.colSpan=cols;td.className=cls;td.textContent=text;tr.append(td);body.append(tr)}
function fillSelect(select,valores,primeiro){const atual=select.value;select.replaceChildren();const o=document.createElement("option");o.value="";o.textContent=primeiro;select.append(o);valores.forEach(v=>{const op=document.createElement("option");op.value=v;op.textContent=v;select.append(op)});if(valores.includes(atual))select.value=atual}
function setSource(modulo,text){document.querySelectorAll('[data-source="'+modulo+'"]').forEach(el=>el.textContent=text)}
function showLoaded(page,yes){document.querySelectorAll('[data-empty="'+page+'"]').forEach(el=>el.hidden=yes);document.querySelectorAll('[data-loaded="'+page+'"]').forEach(el=>el.hidden=!yes)}
const hoje=()=>new Date().toLocaleDateString("en-CA",{timeZone:"Africa/Maputo"});
const fmt=n=>new Intl.NumberFormat("pt-MZ",{minimumFractionDigits:2,maximumFractionDigits:2}).format(n);

// ---------- carregamento ----------
function carregar(modulo,forcar=false){
 if(modulo==="lancamentos")return carregarLancamentos(forcar?{ano:Number(year.value),mes:Number(month.value)}:null);
 if(!forcar&&dados[modulo])return Promise.resolve(dados[modulo]);
 if(pedidos[modulo])return forcar?pedidos[modulo].then(()=>carregar(modulo,true)):pedidos[modulo];
 setSource(modulo,modulo==="lancamentos"?"A carregar (1800+ lançamentos; pode demorar cerca de 1 minuto)…":"A carregar…");
 pedidos[modulo]=loadModulo(modulo,transporte()).then(r=>{
  dados[modulo]={tabelas:r.tabelas,carregado:new Date()};
  if(r.utilizador)mostrarUtilizador(r.utilizador);
  setSource(modulo,"Actualizado · "+dados[modulo].carregado.toLocaleTimeString("pt-MZ",{hour:"2-digit",minute:"2-digit"}));
  render();
  return dados[modulo];
 }).catch(e=>{
  setSource(modulo,"Erro: "+e.message);
  estadoLigacao("error","Não foi possível carregar",e.message);
  if(e.code==="RH_FORBIDDEN"&&sessaoAcesso()){sairAcesso();desligar();abrirAcesso(e.message)}
  throw e;
 }).finally(()=>{delete pedidos[modulo]});
 pedidos[modulo].catch(()=>{});
 return pedidos[modulo];
}
// Lançamentos: o fluxo devolve só o mês pedido. Sem período indicado, procura o mês actual
// e recua até 6 meses até encontrar lançamentos.
function carregarLancamentos(periodo){
 if(!periodo&&dados.lancamentos)return Promise.resolve(dados.lancamentos);
 if(pedidos.lancamentos)return pedidos.lancamentos;
 const procurar=!periodo;
 let p=periodo||(()=>{const d=new Date();return{ano:d.getFullYear(),mes:d.getMonth()+1}})();
 const tarefa=(async()=>{
  for(let tentativa=0;tentativa<(procurar?7:1);tentativa++){
   setSource("lancamentos","A carregar "+M.NOME_MES[p.mes-1]+" "+p.ano+" …");
   const r=await loadModulo("lancamentos",{...transporte(),params:{ano:p.ano,mes:p.mes}});
   if(r.utilizador)mostrarUtilizador(r.utilizador);
   const todas=r.tabelas["tbl_lançamento"]||[];
   const n=M.lancamentos(todas,p.ano,p.mes).length;
   // Se o fluxo devolveu outros meses (sem filtro no servidor), usa o mais recente sem novo pedido.
   if(!n&&procurar){const ultimo=M.periodos(todas)[0];if(ultimo){p=ultimo;tentativa=6}}
   if(n||!procurar||tentativa===6){
    dados.lancamentos={tabelas:r.tabelas,periodo:p,carregado:new Date()};
    guardarMeses(todas);meses.set(p.ano+"-"+p.mes,doPeriodo(todas,p.ano,p.mes));
    year.value=String(p.ano);month.value=String(p.mes);
    setSource("lancamentos","Actualizado · "+dados.lancamentos.carregado.toLocaleTimeString("pt-MZ",{hour:"2-digit",minute:"2-digit"}));
    render();return dados.lancamentos;
   }
   p=p.mes===1?{ano:p.ano-1,mes:12}:{ano:p.ano,mes:p.mes-1};
  }
 })().catch(e=>{
  setSource("lancamentos","Erro: "+e.message);
  estadoLigacao("error","Não foi possível carregar",e.message);
  if(e.code==="RH_FORBIDDEN"&&sessaoAcesso()){sairAcesso();desligar();abrirAcesso(e.message)}
  throw e;
 }).finally(()=>{delete pedidos.lancamentos});
 pedidos.lancamentos=tarefa;tarefa.catch(()=>{});
 return tarefa;
}
function linhas(modulo,tabela){return dados[modulo]?.tabelas[tabela]||[]}
// Cache de meses de lançamento (linhas cruas do Excel), para comparativo e Novo mês.
// Se o fluxo devolver vários meses de uma vez (leitura sem filtro), todos ficam em cache.
const meses=new Map();let mesesCompletos=false;
const doPeriodo=(rows,ano,mes)=>rows.filter(l=>M.numero(M.campo(l,"Ano"))===ano&&M.mes(M.campo(l,"Mês","Mes"))===mes);
function guardarMeses(rows){
 const por=new Map();for(const l of rows){const a=M.numero(M.campo(l,"Ano")),m=M.mes(M.campo(l,"Mês","Mes"));if(!a||!m)continue;const k=a+"-"+m;if(!por.has(k))por.set(k,[]);por.get(k).push(l)}
 if(por.size>1){mesesCompletos=true;meses.clear()}
 por.forEach((v,k)=>meses.set(k,v));
}
async function carregarMes(ano,mes,forcar=false){
 const k=ano+"-"+mes;
 if(!forcar){if(meses.has(k))return meses.get(k);if(mesesCompletos&&meses.size)return []}
 const r=await loadModulo("lancamentos",{...transporte(),params:{ano,mes}});
 const todas=r.tabelas["tbl_lançamento"]||[];guardarMeses(todas);
 const rows=doPeriodo(todas,ano,mes);meses.set(k,rows);return rows;
}

// ---------- páginas ----------
function cascata(lista,selEmp,selDep){
 const o=M.opcoesFiltro(lista,selEmp.value);
 fillSelect(selEmp,o.empresas,"Todas");fillSelect(selDep,o.departamentos,"Todos");
}
// ---------- ordenação da tabela de colaboradores ----------
const COLS_COLAB=[{id:"codigo",rotulo:"Código",tipo:"texto",valor:e=>e.codigo},{id:"nome",rotulo:"Nome",tipo:"texto",valor:e=>e.nome},
 {id:"empresa",rotulo:"Empresa",tipo:"texto",valor:e=>e.empresa},{id:"departamento",rotulo:"Departamento",tipo:"texto",valor:e=>e.departamento},
 {id:"profissao",rotulo:"Profissão",tipo:"texto",valor:e=>e.profissao},{id:"contrato",rotulo:"Contrato",tipo:"texto",valor:e=>e.contrato},
 {id:"regime",rotulo:"Regime",tipo:"texto",valor:e=>e.regime},{id:"estado",rotulo:"Estado",tipo:"texto",valor:e=>e.estado}];
const CHAVE_ORDEM_COLAB="sirRH.colaboradores.ordem.v1";
let ordemColab=(()=>{try{const o=JSON.parse(localStorage.getItem(CHAVE_ORDEM_COLAB)||"null");return o&&COLS_COLAB.some(c=>c.id===o.id)&&/^(asc|desc)$/.test(o.dir)?o:null}catch{return null}})();
// Cabeçalho com ordenação: crescente → decrescente → ordem original. O texto da dica depende do tipo da coluna.
function cabecalhoOrdenavel(head,cols,ordem,aoClicar,extra){
 head.replaceChildren();
 cols.forEach(c=>{const th=document.createElement("th");if(c.tipo==="numero")th.className="num";
  const dir=ordem&&ordem.id===c.id?ordem.dir:"";
  const tipoTxt=c.tipo==="numero"?(dir==="asc"?"do menor para o maior":"do maior para o menor"):c.tipo==="data"?(dir==="asc"?"da mais antiga para a mais recente":"da mais recente para a mais antiga"):(dir==="asc"?"de A a Z":"de Z a A");
  th.setAttribute("aria-sort",dir==="asc"?"ascending":dir==="desc"?"descending":"none");
  const b=document.createElement("button");b.type="button";b.className="th-ordem";b.title=(dir?"Ordenado "+tipoTxt+". ":"")+"Clique para ordenar";
  const t=document.createElement("span");t.textContent=c.rotulo;const seta=document.createElement("i");seta.className="seta"+(dir?" activa":"");seta.textContent=dir==="asc"?"▲":dir==="desc"?"▼":"↕";
  b.append(t,seta);b.addEventListener("click",()=>aoClicar(c));th.append(b);
  if(extra)extra(th,c);
  head.append(th)});
}
function renderEmployees(){
 const lista=dados.funcionarios?M.colaboradores(linhas("funcionarios","tbl_funcionarios")):mockEmployees;
 const emp=$("employee-company"),dep=$("employee-department"),filtro=$("employee-filter"),ctr=$("employee-contract");
 cascata(lista,emp,dep);
 opcoesContrato(lista,ctr);
 const result=M.filtrarColaboradores(lista,$("employee-search").value,filtro.value,{empresa:emp.value,departamento:dep.value})
  .filter(e=>!ctr.value||(e.contrato||SEM_CONTRATO)===ctr.value);
 cabecalhoOrdenavel($("employees-head"),COLS_COLAB,ordemColab,c=>{ordemColab=LC.proximaOrdem(ordemColab,c.id);try{localStorage.setItem(CHAVE_ORDEM_COLAB,JSON.stringify(ordemColab))}catch{}renderEmployees()});
 $("employees-head").append(document.createElement("th"));
 const ordenados=ordemColab?LC.ordenar(result,COLS_COLAB.find(c=>c.id===ordemColab.id),ordemColab.dir):result;
 const tbody=$("employees-body");tbody.replaceChildren();
 if(!result.length)emptyRow(tbody,9,"Nenhum colaborador corresponde aos filtros.");
 ordenados.slice(0,MAX_LINHAS).forEach(e=>{const tr=document.createElement("tr");cell(tr,e.codigo);cell(tr,e.nome,{strong:true});cell(tr,e.empresa);cell(tr,e.departamento);cell(tr,e.profissao);cell(tr,e.contrato||"—");cell(tr,e.regime);stateCell(tr,e.estado);
  const td=document.createElement("td"),btn=document.createElement("button");btn.type="button";btn.className="inline-btn";btn.textContent="Abrir ficha";btn.setAttribute("aria-label","Abrir ficha de "+e.nome+" ("+e.codigo+" · "+e.empresa+")");
  const abrir=()=>{if(!e.linha){showToast("Ficha disponível depois de entrar com o código de acesso.");return}ficha.ver(e.linha)};
  btn.addEventListener("click",ev=>{ev.stopPropagation();abrir()});tr.addEventListener("click",abrir);td.append(btn);tr.append(td);tbody.append(tr)});
 $("employee-count").textContent=dados.funcionarios
  ?result.length+" de "+lista.length+" colaborador(es)"+(result.length>MAX_LINHAS?" · a mostrar "+MAX_LINHAS+", refine a pesquisa":"")
  :result.length+" registo(s) demonstrativo(s)";
}
// Contratos (parte da página Colaboradores): tipos de contrato e regimes vêm do cadastro;
// os parâmetros de pagamento vigentes vêm do módulo «contratos». Cada parte aparece assim que os seus dados chegam.
const SEM_CONTRATO="Sem tipo de contrato";
function opcoesContrato(lista,sel){
 const actual=sel.value,tipos=[...new Set(lista.map(e=>e.contrato||SEM_CONTRATO))].sort((a,b)=>a.localeCompare(b,"pt"));
 sel.replaceChildren(new Option("Todos",""),...tipos.map(t=>new Option(t,t)));
 sel.value=tipos.includes(actual)?actual:"";
}
function filtrarPorContrato(tipo){
 const sel=$("employee-contract");sel.value=sel.value===tipo?"":tipo;renderEmployees();renderContratos();
 $("employee-search").closest(".panel").scrollIntoView({behavior:"smooth",block:"start"});
 showToast(sel.value?"Lista filtrada: "+tipo+".":"Filtro de contrato removido.");
}
function renderContratos(){
 if(!dados.contratos&&!dados.funcionarios)return;
 showLoaded("contratos",true);
 const body=$("params-body");body.replaceChildren();
 if(!dados.contratos)emptyRow(body,6,"A carregar parâmetros de pagamento…","loading");
 else{
  const params=M.parametrosVigentes(linhas("contratos","tbl_parametros_pagamento"),hoje());
  if(!params.length)emptyRow(body,6,"Sem parâmetros vigentes hoje.");
  params.forEach(p=>{const tr=document.createElement("tr");cell(tr,p.regime,{strong:true});cell(tr,p.categoria||"Todas");cell(tr,M.formatarValor(p.valor),{num:true});cell(tr,p.unidade);cell(tr,M.formatarData(p.inicio));cell(tr,p.fim?M.formatarData(p.fim):"—");body.append(tr)});
 }
 const activos=dados.funcionarios?M.colaboradores(linhas("funcionarios","tbl_funcionarios")).filter(c=>M.activo(c.estado)):[];
 const escolhido=$("employee-contract").value;
 [["contract-types",c=>c.contrato||SEM_CONTRATO,true],["regimes",c=>c.regime,false]].forEach(([id,fn,clicavel])=>{const b=$(id);b.replaceChildren();
  if(!dados.funcionarios){emptyRow(b,2,"A carregar colaboradores…","loading");return}
  if(!activos.length){emptyRow(b,2,"Sem colaboradores activos.");return}
  M.contagem(activos,fn).forEach(([k,n])=>{const tr=document.createElement("tr");cell(tr,k);cell(tr,String(n),{num:true});
   if(clicavel){tr.title="Filtrar a lista de colaboradores por «"+k+"»";tr.classList.toggle("seleccionada",k===escolhido);tr.addEventListener("click",()=>filtrarPorContrato(k))}
   b.append(tr)})});
}
function renderAdendas(){
 if(!dados.contratos)return;
 showLoaded("adendas",true);
 const lista=M.adendas(linhas("contratos","tbl_adendas"));
 const filtro=$("addenda-filter");
 if(!filtro.dataset.real){fillSelect(filtro,M.contagem(lista,a=>a.estado).map(([k])=>k),"Todos os estados");filtro.dataset.real="1"}
 const termo=$("addenda-search").value.trim().toLocaleLowerCase("pt"),estado=filtro.value;
 const result=lista.filter(a=>(!estado||a.estado===estado)&&(!termo||[a.codigo,a.nome,a.campo,a.numero,a.motivo].some(x=>x.toLocaleLowerCase("pt").includes(termo))));
 const body=$("addenda-body");body.replaceChildren();
 if(!result.length)emptyRow(body,10,"Nenhuma adenda corresponde aos filtros.");
 const grupos=new Map(AD.agrupar(lista).flatMap(g=>g.linhas.map(l=>[l,g])));
 result.slice(0,MAX_LINHAS).forEach(a=>{const tr=document.createElement("tr");const g=grupos.get(a);cell(tr,a.numero||a.id);cell(tr,[a.codigo,a.nome].filter(Boolean).join(" · "),{strong:true});cell(tr,a.motivo||"—");cell(tr,a.campo);cell(tr,a.anterior);cell(tr,a.novo);cell(tr,M.formatarData(a.inicio));cell(tr,a.fim?M.formatarData(a.fim):"—");cell(tr,a.estado);
  const pend=!/anulad/i.test(a.estado)&&!/^sim$/i.test(a.aplicada);cell(tr,pend?"Pendente":(a.aplicada||"—"));if(pend)tr.lastChild.classList.add("ad-pendente");
  tr.tabIndex=0;tr.title="Ver a adenda";const abre=()=>g&&adn.detalhe(g);tr.addEventListener("click",abre);tr.addEventListener("keydown",e=>{if(e.key==="Enter")abre()});body.append(tr)});
 $("addenda-count").textContent=result.length+" de "+lista.length+" adenda(s)"+(result.length>MAX_LINHAS?" · a mostrar "+MAX_LINHAS:"");
}
// ---------- colunas da tabela de lançamentos ----------
let colunasLanc=LC.normalizar(LC.lerPreferencias(),[...LC.PADRAO]),catLanc=[...LC.PADRAO],arrastada=null;
function mudarColunas(novo){colunasLanc=novo;LC.guardarPreferencias(colunasLanc);renderSalarios();renderPainelColunas()}
function moverColuna(id,destino){const c=[...colunasLanc.colunas],i=c.indexOf(id);if(i<0||destino<0||destino>=c.length||i===destino)return;c.splice(i,1);c.splice(destino,0,id);mudarColunas({...colunasLanc,colunas:c})}
// ---------- filtro do cabeçalho (ordenar + valores a mostrar, como no Excel) ----------
let filtrosCab={},baseCab=[],porIdCab=new Map();
function fecharFiltroCab(){const p=document.getElementById("pay-filtro");if(p)p.remove();document.removeEventListener("mousedown",foraFiltroCab,true)}
function foraFiltroCab(e){const p=document.getElementById("pay-filtro");if(p&&!p.contains(e.target)&&!e.target.closest(".th-filtro"))fecharFiltroCab()}
function abrirFiltroCab(c,th){
 const ja=document.getElementById("pay-filtro");if(ja&&ja.dataset.col===c.id){fecharFiltroCab();return}fecharFiltroCab();
 const valores=LC.valoresColuna(LC.filtrarCabecalho(baseCab,filtrosCab,porIdCab,c.id),c);
 const sel=new Set(filtrosCab[c.id]||valores.map(v=>v.valor));
 const p=document.createElement("div");p.id="pay-filtro";p.className="filtro-cab";p.dataset.col=c.id;p.setAttribute("role","dialog");p.setAttribute("aria-label","Filtrar "+c.rotulo);
 const txt=c.tipo==="numero"?["Do menor para o maior","Do maior para o menor"]:c.tipo==="data"?["Da mais antiga para a mais recente","Da mais recente para a mais antiga"]:["De A a Z","De Z a A"];
 const ordenar=dir=>{fecharFiltroCab();mudarColunas({...colunasLanc,ordem:{id:c.id,dir}})};
 const b=(cls,t,fn)=>{const x=document.createElement("button");x.type="button";x.className=cls;x.textContent=t;x.addEventListener("click",fn);return x};
 const o=colunasLanc.ordem&&colunasLanc.ordem.id===c.id?colunasLanc.ordem.dir:"";
 const ord=document.createElement("div");ord.className="fc-ordem";
 ord.append(b("fc-op"+(o==="asc"?" activo":""),"▲ "+txt[0],()=>ordenar("asc")),b("fc-op"+(o==="desc"?" activo":""),"▼ "+txt[1],()=>ordenar("desc")));
 if(o)ord.append(b("fc-op","Retirar ordenação",()=>{fecharFiltroCab();mudarColunas({...colunasLanc,ordem:null})}));
 const limpar=b("fc-op","✕ Limpar filtro de «"+c.rotulo+"»",()=>{delete filtrosCab[c.id];fecharFiltroCab();renderSalarios()});limpar.disabled=!filtrosCab[c.id];
 const procura=document.createElement("input");procura.type="search";procura.placeholder="Procurar";procura.className="fc-procura";procura.setAttribute("aria-label","Procurar valores");
 const lista=document.createElement("div");lista.className="fc-lista";
 const tudo=document.createElement("label");tudo.className="fc-tudo";const ct=document.createElement("input");ct.type="checkbox";tudo.append(ct," (Seleccionar tudo)");
 const ok=b("primary small","OK",aplicar),cancelar=b("outline small","Cancelar",fecharFiltroCab);
 const visiveis=()=>{const q=procura.value.trim().toLowerCase();return valores.filter(v=>!q||(v.valor||"(vazias)").toLowerCase().includes(q))};
 function desenhar(){
  lista.replaceChildren();const vis=visiveis();
  vis.slice(0,500).forEach(v=>{const l=document.createElement("label");const cb=document.createElement("input");cb.type="checkbox";cb.checked=sel.has(v.valor);
   cb.addEventListener("change",()=>{cb.checked?sel.add(v.valor):sel.delete(v.valor);estado()});
   const n=document.createElement("small");n.textContent=String(v.n);l.append(cb," ",v.valor===""?"(Vazias)":v.valor,n);lista.append(l)});
  if(vis.length>500){const m=document.createElement("p");m.className="help";m.textContent="A mostrar 500 de "+vis.length+" valores; use «Procurar».";lista.append(m)}
  if(!vis.length){const m=document.createElement("p");m.className="help";m.textContent="Nenhum valor.";lista.append(m)}
  estado();
 }
 function estado(){const vis=visiveis(),n=vis.filter(v=>sel.has(v.valor)).length;ct.checked=n===vis.length&&n>0;ct.indeterminate=n>0&&n<vis.length;ok.disabled=n===0}
 ct.addEventListener("change",()=>{visiveis().forEach(v=>ct.checked?sel.add(v.valor):sel.delete(v.valor));desenhar()});
 procura.addEventListener("input",desenhar);
 function aplicar(){
  // Com pesquisa, como no Excel, ficam só os valores encontrados e marcados.
  const q=procura.value.trim(),escolha=(q?visiveis():valores).filter(v=>sel.has(v.valor)).map(v=>v.valor);
  if(!q&&escolha.length===valores.length)delete filtrosCab[c.id];else filtrosCab[c.id]=escolha;
  fecharFiltroCab();renderSalarios();
 }
 const acc=document.createElement("div");acc.className="fc-accoes";acc.append(cancelar,ok);
 const tit=document.createElement("b");tit.className="fc-titulo";tit.textContent=c.rotulo;
 p.append(tit,ord,limpar,procura,tudo,lista,acc);
 p.addEventListener("keydown",e=>{if(e.key==="Escape"){fecharFiltroCab();th.querySelector(".th-filtro")?.focus()}if(e.key==="Enter"&&e.target===procura&&!ok.disabled)aplicar()});
 document.body.append(p);desenhar();
 const r=th.getBoundingClientRect(),w=Math.min(300,innerWidth-24);p.style.width=w+"px";
 p.style.left=Math.max(12,Math.min(r.left+scrollX,scrollX+innerWidth-w-12))+"px";p.style.top=(r.bottom+scrollY+4)+"px";
 procura.focus();setTimeout(()=>document.addEventListener("mousedown",foraFiltroCab,true));
}
function renderCabecalhoLanc(cols,cat){
 catLanc=cat;const head=$("pay-head"),o=colunasLanc.ordem;
 cabecalhoOrdenavel(head,cols,o,c=>mudarColunas({...colunasLanc,ordem:LC.proximaOrdem(colunasLanc.ordem,c.id)}),(th,c)=>{
  const i=cols.indexOf(c);th.querySelector("button").title+=(c.origem==="funcionarios"?" · coluna do cadastro (tbl_funcionarios)":c.extra?" · coluna adicionada":"")+" · arraste para mudar de posição";
  if(c.extra)th.classList.add(c.origem==="funcionarios"?"col-cadastro":"col-extra");
  const fb=document.createElement("button");fb.type="button";fb.className="th-filtro"+(filtrosCab[c.id]?" activo":"");fb.textContent="▾";
  fb.title=filtrosCab[c.id]?"Filtrado · clique para alterar":"Ordenar e filtrar";fb.setAttribute("aria-label","Ordenar e filtrar «"+c.rotulo+"»");fb.setAttribute("aria-haspopup","dialog");
  fb.addEventListener("click",e=>{e.stopPropagation();abrirFiltroCab(c,th)});th.querySelector(".th-ordem").after(fb);
  // arrastar o cabeçalho para outra posição
  th.draggable=true;
  th.addEventListener("dragstart",e=>{arrastada=c.id;th.classList.add("a-arrastar");e.dataTransfer.effectAllowed="move";try{e.dataTransfer.setData("text/plain",c.id)}catch{}});
  th.addEventListener("dragend",()=>{arrastada=null;head.querySelectorAll("th").forEach(x=>x.classList.remove("a-arrastar","alvo"))});
  th.addEventListener("dragover",e=>{if(arrastada&&arrastada!==c.id){e.preventDefault();th.classList.add("alvo")}});
  th.addEventListener("dragleave",()=>th.classList.remove("alvo"));
  th.addEventListener("drop",e=>{e.preventDefault();if(arrastada)moverColuna(arrastada,colunasLanc.colunas.indexOf(c.id))})});
 const oc=o&&cat.find(c=>c.id===o.id);
 $("pay-ordem").textContent=oc?"Ordenado por «"+oc.rotulo+"» "+(o.dir==="asc"?"▲ crescente":"▼ decrescente")+" · clique de novo para inverter ou retirar":"Clique num cabeçalho para ordenar · arraste-o para mudar de posição";
 $("pay-cols-reset").hidden=LC.eDefault(colunasLanc);
}
function renderPainelColunas(){
 if($("pay-cols").hidden)return;
 const porId=new Map(catLanc.map(c=>[c.id,c])),vis=$("pay-cols-visiveis");vis.replaceChildren();
 const ids=colunasLanc.colunas;
 ids.forEach((id,i)=>{const c=porId.get(id);if(!c)return;const li=document.createElement("li");li.draggable=true;li.dataset.id=id;
  const nome=document.createElement("span");nome.textContent=c.rotulo;if(c.extra){const s=document.createElement("small");s.textContent=c.origem==="funcionarios"?"cadastro":"adicionada";nome.append(" ",s)}
  const btn=(txt,tit,fn,off)=>{const b=document.createElement("button");b.type="button";b.textContent=txt;b.title=tit;b.setAttribute("aria-label",tit+": "+c.rotulo);b.disabled=Boolean(off);b.addEventListener("click",fn);return b};
  li.append(nome,btn("↑","Subir",()=>moverColuna(id,i-1),i===0),btn("↓","Descer",()=>moverColuna(id,i+1),i===ids.length-1),
   btn("✕",c.fixa?"O nome não pode ser retirado":"Retirar coluna",()=>mudarColunas({colunas:ids.filter(x=>x!==id),ordem:colunasLanc.ordem?.id===id?null:colunasLanc.ordem}),c.fixa));
  li.addEventListener("dragstart",e=>{arrastada=id;li.classList.add("a-arrastar");try{e.dataTransfer.setData("text/plain",id)}catch{}});
  li.addEventListener("dragend",()=>{arrastada=null;li.classList.remove("a-arrastar")});
  li.addEventListener("dragover",e=>{if(arrastada&&arrastada!==id){e.preventDefault();li.classList.add("alvo")}});
  li.addEventListener("dragleave",()=>li.classList.remove("alvo"));
  li.addEventListener("drop",e=>{e.preventDefault();li.classList.remove("alvo");if(arrastada)moverColuna(arrastada,i)});
  vis.append(li)});
 const termo=$("pay-cols-procura").value.trim().toLocaleLowerCase("pt"),disp=$("pay-cols-disponiveis");disp.replaceChildren();
 const livres=catLanc.filter(c=>!ids.includes(c.id)&&(!termo||c.rotulo.toLocaleLowerCase("pt").includes(termo)));
 [["Da estrutura padrão",livres.filter(c=>!c.extra)],["Do lançamento (tbl_lançamento)",livres.filter(c=>c.origem==="lancamento")],["Do cadastro (tbl_funcionarios)",livres.filter(c=>c.origem==="funcionarios")]].forEach(([titulo,lst])=>{
  if(!lst.length)return;const h=document.createElement("small");h.className="cols-grupo";h.textContent=titulo;disp.append(h);
  lst.forEach(c=>{const b=document.createElement("button");b.type="button";b.className="cols-add";b.textContent="+ "+c.rotulo;
   const tp=document.createElement("small");tp.textContent=c.tipo==="numero"?"número":c.tipo==="data"?"data":"texto";b.append(tp);
   // colunas da estrutura padrão voltam à sua posição de origem; as outras entram no fim
   b.addEventListener("click",()=>{const novo=[...ids];if(c.extra)novo.push(c.id);else{const pos=LC.PADRAO_IDS.indexOf(c.id);let j=novo.findIndex(x=>LC.PADRAO_IDS.includes(x)&&LC.PADRAO_IDS.indexOf(x)>pos);if(j<0)j=novo.length;novo.splice(j,0,c.id)}mudarColunas({...colunasLanc,colunas:novo})});
   disp.append(b)})});
 if(!disp.children.length){const p=document.createElement("small");p.className="cols-grupo";p.textContent=catLanc.length?"Todas as colunas já estão na tabela.":"Carregue um mês para ver as colunas do sistema.";disp.append(p)}
}
function abrirPainelColunas(abrir){const p=$("pay-cols");p.hidden=!abrir;$("pay-cols-btn").setAttribute("aria-expanded",String(abrir));if(abrir){renderPainelColunas();$("pay-cols-procura").focus()}}
$("pay-cols-btn").addEventListener("click",e=>{e.stopPropagation();abrirPainelColunas($("pay-cols").hidden)});
$("pay-cols-fechar").addEventListener("click",()=>abrirPainelColunas(false));
$("pay-cols-procura").addEventListener("input",renderPainelColunas);
const reporColunas=()=>{mudarColunas({colunas:[...LC.PADRAO_IDS],ordem:null});showToast("Tabela reposta na estrutura padrão.")};
$("pay-cols-padrao").addEventListener("click",reporColunas);$("pay-cols-reset").addEventListener("click",reporColunas);
document.addEventListener("click",e=>{const p=$("pay-cols");if(!p.hidden&&!p.contains(e.target)&&e.target!==$("pay-cols-btn"))abrirPainelColunas(false)});
document.addEventListener("keydown",e=>{if(e.key==="Escape"&&!$("pay-cols").hidden)abrirPainelColunas(false)});
function renderSalarios(){
 if(!dados.lancamentos)return;
 const todas=linhas("lancamentos","tbl_lançamento");
 showLoaded("lancamentos",true);
 const per=dados.lancamentos.periodo||{ano:Number(year.value),mes:Number(month.value)};
 const lista=M.lancamentos(todas,per.ano,per.mes);
 const emp=$("pay-company"),dep=$("pay-department"),col=$("pay-employee");cascata(lista,emp,dep);
 {const atual=col.value;const op=lista.filter(l=>(!emp.value||l.empresa===emp.value)&&(!dep.value||l.departamento===dep.value)).sort((a,b)=>a.codigo.localeCompare(b.codigo));
  col.replaceChildren(new Option("Todos",""),...op.map(l=>new Option(l.codigo+" · "+l.nome,l.codigo)));if(op.some(l=>l.codigo===atual))col.value=atual}
 const doTopo=M.filtrarColaboradores(lista,$("pay-search").value,"",{empresa:emp.value,departamento:dep.value}).filter(l=>!col.value||l.codigo===col.value);
 // Filtros no cabeçalho (como no Excel), sobre o resultado dos filtros de cima.
 const cat=LC.catalogo(todas,dados.funcionarios?linhas("funcionarios","tbl_funcionarios"):[]),porId=new Map(cat.map(c=>[c.id,c]));
 baseCab=doTopo;porIdCab=porId;
 const result=LC.filtrarCabecalho(doTopo,filtrosCab,porId);
 $("pay-badge").textContent=M.NOME_MES[per.mes-1]+" "+per.ano+" · "+lista.length+" lançamento(s)";
 $("p-count").textContent=String(result.length);
 $("p-states").textContent=M.contagem(result,l=>l.estado).map(([k,n])=>k+": "+n).join(" · ")||"Sem lançamentos";
 $("p-acr").textContent=fmt(M.totais(result,"acrescimos"));$("p-desc").textContent=fmt(M.totais(result,"descontos"));$("p-liq").textContent=fmt(M.totais(result,"liquido"));
 // Colunas escolhidas pelo utilizador (estrutura padrão por omissão) e ordenação pelo cabeçalho.
 colunasLanc=LC.normalizar(colunasLanc,cat);
 const cols=colunasLanc.colunas.map(id=>porId.get(id)).filter(Boolean);
 renderCabecalhoLanc(cols,cat);
 const ordem=colunasLanc.ordem,ordenada=ordem?LC.ordenar(result,porId.get(ordem.id),ordem.dir):result;
 const body=$("pay-body");body.replaceChildren();
 if(!result.length)emptyRow(body,cols.length,lista.length?"Nenhum lançamento corresponde aos filtros.":"Sem lançamentos para este mês.");
 const nf=LC.filtrosActivos(filtrosCab);$("pay-filtros-limpar").hidden=!nf;$("pay-filtros-limpar").textContent="Limpar filtros ("+nf+")";
 ordenada.slice(0,MAX_LINHAS).forEach(l=>{const tr=document.createElement("tr");let tdNome=null,badge=null;
  cols.forEach(c=>{
   if(c.tipo==="estado"){stateCell(tr,l.estado);badge=tr.lastChild.firstChild;badge.classList.toggle("off",!/finaliz/i.test(l.estado));return}
   cell(tr,LC.formatar(c,l),{num:c.tipo==="numero",strong:c.id==="nome"||c.destaque});if(c.id==="nome")tdNome=tr.lastChild});
  const pk=per.ano+"-"+per.mes+"|"+M.chaveRH(M.campo(l.linha,"Empresa"),M.campo(l.linha,"Codigo")),pp=pendentes.get(pk);
  if(pp){const cls=pp.erro?"erro":pp.fim?"feito":"gravando";
   if(badge){badge.dataset.pendente=pk;badge.textContent=rotuloPendente(pp);badge.classList.add(cls);if(pp.erro)badge.title=pp.erro}
   if(tdNome){const n=document.createElement("small");n.className="pend state "+cls;n.dataset.pendente=pk;n.textContent=rotuloPendente(pp);if(pp.erro)n.title=pp.erro;tdNome.append(n)}
   tr.classList.add("linha-"+cls)}
  tr.classList.add("clickable");tr.tabIndex=0;tr.title="Abrir lançamento";const abre=()=>operacaoMes?showToast("Aguarde a operação do mês terminar."):gravacaoActiva(pk)?showToast("Este lançamento ainda está a ser gravado ("+segs(Date.now()-pp.inicio)+" s)."):lanc.editar(l.linha);tr.addEventListener("click",abre);tr.addEventListener("keydown",e=>{if(e.key==="Enter")abre()});body.append(tr)});
 const foot=$("pay-foot");foot.replaceChildren();
 if(result.length){const tr=document.createElement("tr");let rotulo=false;
  cols.forEach(c=>{if(c.tipo==="numero"&&c.total){cell(tr,fmt(LC.somar(result,c)),{num:true,strong:true});return}
   cell(tr,rotulo?"":"Totais",{strong:true});rotulo=true});
  foot.append(tr)}
 $("pay-count").textContent=result.length+" de "+lista.length+" lançamento(s)"+(result.length>MAX_LINHAS?" · a mostrar "+MAX_LINHAS:"")+" · INSS empresa: "+fmt(M.totais(result,"inssEmpresa"))+" MT";
}
function renderFerias(){
 if(!dados.ferias)return;
 showLoaded("ferias",true);
 const reg=linhas("ferias","tbl_ferias"),cols=M.colunas(reg).slice(0,8),head=$("leave-head"),body=$("leave-body");
 head.replaceChildren();body.replaceChildren();
 (cols.length?cols:["Registos"]).forEach(c=>{const th=document.createElement("th");th.textContent=c;head.append(th)});
 if(!reg.length)emptyRow(body,1,"Ainda não existem registos de férias.");
 reg.slice(0,MAX_LINHAS).forEach(r=>{const tr=document.createElement("tr");cols.forEach(c=>cell(tr,/data|inicio|fim/i.test(c)?M.formatarData(r[c]):r[c]));body.append(tr)});
 const fb=$("holiday-body");fb.replaceChildren();
 const fs=M.feriados(linhas("ferias","tbl_feriados"));
 if(!fs.length)emptyRow(fb,2,"Sem feriados registados.");
 fs.forEach(f=>{const tr=document.createElement("tr");cell(tr,String(f.dia).padStart(2,"0")+"/"+String(f.mes).padStart(2,"0"));cell(tr,f.nome);fb.append(tr)});
}
function renderDashboard(){
 if(dados.funcionarios){const l=M.colaboradores(linhas("funcionarios","tbl_funcionarios"));$("m-activos").textContent=String(l.filter(c=>M.activo(c.estado)).length);$("m-activos-sub").textContent="de "+l.length+" registados"}
 if(dados.contratos){const a=M.adendas(linhas("contratos","tbl_adendas"));$("m-adendas").textContent=String(a.length);$("m-adendas-sub").textContent=a.filter(x=>M.activo(x.estado)||/vigor/i.test(x.estado)).length+" em vigor"}
 if(dados.ferias){const n=linhas("ferias","tbl_ferias").length;$("m-ferias").textContent=String(n);$("m-ferias-sub").textContent=n?"registados":"Sem registos"}
 if(dados.lancamentos){const p=dados.lancamentos.periodo||M.periodos(linhas("lancamentos","tbl_lançamento"))[0];if(p){const l=M.lancamentos(linhas("lancamentos","tbl_lançamento"),p.ano,p.mes);$("m-mes").textContent=M.NOME_MES[p.mes-1].slice(0,3)+" "+p.ano;if(!l.length){$("m-mes-sub").textContent="Sem lançamentos nos últimos meses";}else $("m-mes-sub").textContent=l.length+" lançamentos · "+(M.contagem(l,x=>x.estado)[0]?.[0]||"")}}
 if(Object.keys(dados).length)$("dash-badge").textContent="Dados reais";
}
function render(){ficha.actualizar();renderEmployees();renderContratos();renderAdendas();renderSalarios();renderFerias();renderDashboard()}

$("employee-search").addEventListener("input",renderEmployees);
["employee-filter","employee-department"].forEach(id=>$(id).addEventListener("change",renderEmployees));
$("employee-company").addEventListener("change",()=>{$("employee-department").value="";renderEmployees()});
$("employee-contract").addEventListener("change",()=>{renderEmployees();renderContratos()});
$("employee-clear").addEventListener("click",()=>{["employee-search","employee-company","employee-department","employee-contract","employee-filter"].forEach(id=>$(id).value="");renderEmployees();renderContratos()});
$("pay-company").addEventListener("change",()=>{$("pay-department").value="";$("pay-employee").value="";renderSalarios()});
$("pay-department").addEventListener("change",()=>{$("pay-employee").value="";renderSalarios()});
$("pay-employee").addEventListener("change",renderSalarios);
$("pay-filtros-limpar").addEventListener("click",()=>{filtrosCab={};fecharFiltroCab();renderSalarios()});
$("addenda-search").addEventListener("input",renderAdendas);
$("addenda-filter").addEventListener("change",renderAdendas);
$("pay-search").addEventListener("input",renderSalarios);
document.querySelectorAll("[data-reload]").forEach(b=>b.addEventListener("click",()=>carregar(b.dataset.reload,true)));
const month=$("pay-month"),year=$("pay-year");
M.NOME_MES.forEach((m,i)=>{const op=document.createElement("option");op.value=String(i+1);op.textContent=m;month.appendChild(op)});
const now=new Date();month.value=String(now.getMonth()+1);
for(let y=now.getFullYear()-2;y<=now.getFullYear()+1;y++){const op=document.createElement("option");op.value=String(y);op.textContent=String(y);year.appendChild(op)}year.value=String(now.getFullYear());
[month,year].forEach(s=>s.addEventListener("change",()=>{if(ligado)carregarLancamentos({ano:Number(year.value),mes:Number(month.value)}).catch(()=>{});else renderSalarios()}));
// Só o clique explícito em Carregar mês recalcula. Consultas, relatórios e refresh pós-gravação não escrevem.
async function operarMes(acao) {
 if(operacaoMes || [...pendentes.keys()].some(gravacaoActiva))throw Error("Aguarde as gravações em curso antes de continuar.");
 operacaoMes=true;
 const controles=[month,year,$("load-month"),$("novo-mes"),$("btn-finalizar")];
 const estados=controles.map(b=>b.disabled), botao=$("load-month"), texto=botao.textContent;
 controles.forEach(b=>b.disabled=true);
 try{return await acao()}finally{operacaoMes=false;controles.forEach((b,i)=>b.disabled=estados[i]);botao.textContent=texto}
}
$("load-month").addEventListener("click",async()=>{
 if(operacaoMes)return;
 if(!ligado){abrirAcesso();return}
 let progresso;
 try{await operarMes(async()=>{
  progresso=criarProgresso($("pay-progresso"),"Carregar mês",7);
  const ano=Number(year.value),mes=Number(month.value),sessao=sessaoAcesso();
  $("load-month").textContent="A carregar…";
  if(pedidos.lancamentos)await pedidos.lancamentos;
  await carregarLancamentos({ano,mes});
  progresso.actualizar(1,"Mês consultado. A ler colaboradores, contratos e o mês anterior…");
  if(!podeGravar()){progresso.concluir("Mês carregado em consulta; perfil sem permissão de recálculo.");showToast("Mês carregado em consulta. O seu perfil não permite recalcular.");return}
  if(!sessao)throw Error("Inicie sessão com o código de acesso para recalcular lançamentos.");
  if(!urlGravacao())throw Error("Mês carregado, sem recálculo: configure o endereço RH_API_Actualizar numa ficha de lançamento.");
  $("load-month").textContent="A actualizar o mês…";
  const ant=mes===1?{ano:ano-1,mes:12}:{ano,mes:mes-1};
  const [,,mesAnterior]=await Promise.all([carregar("funcionarios",true),carregar("contratos",true),carregarMes(ant.ano,ant.mes).catch(()=>[])]);
  progresso.actualizar(2,"Dados recebidos. A comparar o mês com o cadastro…");
  if(!ligado||sessaoAcesso()?.chave!==sessao?.chave||sessaoAcesso()?.email!==sessao?.email||!podeGravar())throw Error("A sessão mudou. Carregue novamente o mês.");
  const doMes=doPeriodo(linhas("lancamentos","tbl_lançamento"),ano,mes);
  const r=prepararSincronizacao({ano,mes,lancamentos:doMes,lancamentosAnterior:mesAnterior,
   funcionarios:linhas("funcionarios","tbl_funcionarios"),
   adendas:unirAdendas(linhas("contratos","tbl_adendas"),linhas("contratos","tbl_adendas_colaborador"),linhas("contratos","tbl_adendas_detalhes")),
   parametros:linhas("contratos","tbl_parametros_pagamento"),utilizador:sessao?.email||""});
  // Mês sem lançamentos: a criação completa é feita no «Novo mês», com a verificação própria.
  if(!doMes.length){r.introduzir=[];r.naoIntroduzidos=[];}
  let retirar=r.retirar,introduzir=r.introduzir,escolhaFeita="aplicar";
  let marcar=r.aRever;
  if(retirar.length||introduzir.length||marcar.length){
   progresso.actualizar(2,"A aguardar a sua confirmação: "+(retirar.length+marcar.length)+" a retirar, "+introduzir.length+" a introduzir…");
   const escolha=await lanc.confirmarSincronizacao({ano,mes,retirar,introduzir,aRever:r.aRever,recalcular:r.atualizacoes.length,naoIntroduzidos:r.naoIntroduzidos});
   if(!escolha){progresso.falhar("Cancelado: nada foi gravado.");showToast("Carregar mês cancelado. Nada foi gravado.");return}
   escolhaFeita=escolha;if(escolha==="recalcular"){retirar=[];introduzir=[];marcar=[]}
  }
  const transp={credenciais:sessao,url:urlGravacao()},nomeMes=M.NOME_MES[mes-1],partes=[],avisos=[];
  if(retirar.length){
   progresso.actualizar(3,"A retirar "+retirar.length+" lançamento(s) sem contrato no período…");
   const x=await operarLancamentos("retirar_pendentes",{ano,mes,mesNome:nomeMes,retirar:retirar.map(({Empresa,Codigo})=>({Empresa,Codigo}))},transp);
   partes.push(x.alteradas+" retirado(s)");if(x.ignoradas)avisos.push(x.ignoradas+" não retirado(s) porque já não estavam Pendentes.");
  }
  if(marcar.length){
   progresso.actualizar(3,"A retirar "+marcar.length+" lançamento(s) Alterado(s)/Finalizado(s) sem contrato no período…");
   const x=await operarLancamentos("retirar_sem_contrato",{ano,mes,mesNome:nomeMes,retirar:marcar.map(({Empresa,Codigo})=>({Empresa,Codigo}))},transp);
   partes.push(x.alteradas+" Alterado(s)/Finalizado(s) retirado(s)");if(x.ignoradas)avisos.push(x.ignoradas+" não retirado(s): o estado no Excel mudou entretanto.");
  }
  let falhasRecalculo=[];
  if(r.atualizacoes.length){
   // Em lotes (cada execução do script fica curta); um lote que falhe é dividido até isolar a linha problemática.
   const total=r.atualizacoes.length;
   progresso.actualizar(4,"A recalcular Pendentes no Excel: 0 de "+total+"…");
   const x=await recalcularEmLotes({linhas:r.atualizacoes,lote:LOTE_RECALCULO,
    operar:lote=>operarLancamentos("recalcular_pendentes",{ano,mes,mesNome:nomeMes,atualizacoes:lote,utilizador:sessao.email},transp),
    aoProgresso:(feitos,tot,f)=>progresso.actualizar(4,"A recalcular Pendentes no Excel: "+feitos+" de "+tot+(f?" ("+f+" com erro)":"")+"…")});
   falhasRecalculo=x.falhas;
   partes.push(x.alteradas+" Pendente(s) recalculado(s)");
  }
  if(introduzir.length){
   progresso.actualizar(5,"A introduzir "+introduzir.length+" colaborador(es) em falta…");
   const x=await operarLancamentos("introduzir_lancamentos",{ano,mes,mesNome:nomeMes,linhas:introduzir},transp);
   partes.push(x.alteradas+" introduzido(s)");
  }
  if(falhasRecalculo.length)avisos.push(falhasRecalculo.length+" Pendente(s) com erro no Excel, não recalculado(s): "+falhasRecalculo.slice(0,5).map(f=>f.chave).join(", ")+(falhasRecalculo.length>5?" e mais "+(falhasRecalculo.length-5):"")+". Motivo: "+falhasRecalculo[0].motivo);
  if(r.erros.length)avisos.push(r.erros.length+" Pendente(s) não actualizado(s), reveja: "+r.erros.slice(0,3).join(" ")+(r.erros.length>3?" E mais "+(r.erros.length-3)+".":""));
  if(r.naoIntroduzidos.length)avisos.push(r.naoIntroduzidos.length+" activo(s) sem lançamento e não introduzido(s): "+r.naoIntroduzidos.slice(0,5).map(x=>x.Empresa+" | "+x.Codigo+" "+x.nome+" — "+x.motivo).join("; ")+(r.naoIntroduzidos.length>5?"; e mais "+(r.naoIntroduzidos.length-5)+".":"."));
  if(partes.length){
   progresso.actualizar(6,"Gravado. A actualizar os dados apresentados…");
   meses.delete(ano+"-"+mes);mesesCompletos=false;
   await carregarLancamentos({ano,mes});
  }
  const fim=(partes.length?partes.join(" · ")+".":"Mês carregado; não havia nada a actualizar.")+(avisos.length?" "+avisos.join(" "):"");
  progresso.concluir(fim);if(avisos.length)progresso.falhar(fim); // 100% com destaque: há lançamentos a rever
  showToast(fim);
 })}catch(e){progresso?.falhar(e.message);setSource("lancamentos",e.message);showToast(e.message)}
});

// ---------- sessão ----------
// Dois caminhos: código de acesso pessoal (fluxo RH_API_Acesso, independente do Entra)
// ou conta Microsoft (quando o clientId estiver configurado).
function transporte(){const s=sessaoAcesso();return s?{credenciais:s,url:urlGuardada()}:{getToken}}
function estadoLigacao(tipo,titulo,texto){
 ["source-dot","status-pill","auth-notice"].forEach(id=>{$(id).classList.toggle("live",tipo==="live");$(id).classList.toggle("error",tipo==="error")});
 $("notice-title").textContent=titulo;$("notice-text").textContent=texto;
}
function mostrarUtilizador(u){
 utilizadorActual=u;
 $("avatar").textContent=(u.nome||u.email||"RH").split(/\s+/).map(p=>p[0]).join("").slice(0,2).toUpperCase();
 $("avatar").title=(u.nome||u.email)+" · "+u.perfil;
 $("source-sub").textContent=u.perfil+(u.propor?"":" · só consulta");
 $("nav-acessos").hidden=!(sessaoAcesso()&&u.perfil==="Superadministrador");
 $("nav-config").hidden=u.perfil!=="Superadministrador";
 $("trocar-codigo").hidden=!(sessaoAcesso()&&PODE_TROCAR_CODIGO(u));
 if(u.trocarCodigo&&PODE_TROCAR_CODIGO(u)&&sessaoAcesso()&&ecra.hidden)abrirTroca("obrigatoria");
}
function botoes(){const conta=Boolean(currentAccount()),codigo=Boolean(sessaoAcesso());
 $("code-signin").hidden=conta||codigo;$("signin").hidden=conta||codigo||!authConfigured();$("signout").hidden=!(conta||codigo);$("trocar-codigo").hidden=!(codigo&&PODE_TROCAR_CODIGO(utilizadorActual));
 document.querySelectorAll("[data-reload]").forEach(b=>b.hidden=!(conta||codigo))}
let arranqueActivo = null, arranqueGeracao = 0, entradaActual = null, arranqueEstados = new Map();
function fecharArranque(){
 $("arranque").hidden=true;document.body.classList.remove("a-iniciar");document.querySelector(".app").inert=false;
}
// Página de carregamento: separada do portal, descreve cada parte que está a ser carregada e o seu estado.
const ETAPAS_ARRANQUE=[
 {id:"sessao",titulo:"Sessão e permissões",desc:"Confirma o seu acesso e o seu perfil de utilizador."},
 {id:"funcionarios",titulo:"Colaboradores",desc:"Cadastro de colaboradores, usado em todas as páginas."},
 {id:"contratos",titulo:"Contratos e adendas",desc:"Condições contratuais e adendas registadas."},
 {id:"ferias",titulo:"Férias e feriados",desc:"Registos de férias e calendário de feriados."},
 {id:"lancamentos",titulo:"Lançamento salarial",desc:"Mês de processamento mais recente."},
 {id:"indemnizacoes",titulo:"Indemnizações e prestações",desc:"Planos de indemnização e prestações a pagar."},
 {id:"painel",titulo:"Dashboard RH",desc:"Histórico dos últimos 12 meses para os gráficos."}];
const ICONE_ETAPA={espera:"○",carregar:"◌",ok:"✓",erro:"✕",ignorado:"–"};
const TEXTO_ETAPA={espera:"Em espera",carregar:"A carregar…",ok:"Carregado",erro:"Erro",ignorado:"Não carregado"};
function desenharEtapa(id,estado,detalhe=""){
 const li=$("arranque-etapa-"+id);if(!li)return;
 li.className="etapa etapa-"+estado;
 li.querySelector(".etapa-ico").textContent=ICONE_ETAPA[estado];
 li.querySelector(".etapa-estado").textContent=TEXTO_ETAPA[estado];
 li.querySelector(".etapa-detalhe").textContent=detalhe;
}
function desenharListaArranque(){
 $("arranque-lista").replaceChildren(...ETAPAS_ARRANQUE.map(e=>{
  const li=document.createElement("li");li.id="arranque-etapa-"+e.id;
  li.innerHTML='<span class="etapa-ico" aria-hidden="true"></span><div class="etapa-texto"><b></b><small></small><span class="etapa-detalhe"></span></div><span class="etapa-estado"></span>';
  li.querySelector("b").textContent=e.titulo;li.querySelector("small").textContent=e.desc;
  return li;
 }));
 ETAPAS_ARRANQUE.forEach(e=>desenharEtapa(e.id,"espera"));
}
function podeIndemnizacoes(){return Boolean(sessaoAcesso()&&urlIndemnizacoes()&&utilizadorActual?.propor)}
function ligar(quem,via){
 if(arranqueActivo)return arranqueActivo;
 entradaActual={quem,via};
 const geracao=++arranqueGeracao;
 $("arranque").hidden=false;document.body.classList.add("a-iniciar");document.querySelector(".app").inert=true;
 $("arranque-accoes").hidden=true;$("arranque-entrar").hidden=true;$("arranque-config").hidden=true;$("arranque-titulo").focus();
 desenharListaArranque();
 const estados=new Map(ETAPAS_ARRANQUE.map(e=>[e.id,"espera"]));arranqueEstados=estados;
 const progresso=criarProgresso($("arranque-progresso"),"Preparar sistema",ETAPAS_ARRANQUE.length);
 const activa=()=>geracao===arranqueGeracao;
 const verificar=()=>{if(!activa())throw Error("Sessão interrompida.");};
 let fracPainel=0;
 const avancar=()=>{
  if(!activa())return;
  const feitas=[...estados.values()].filter(v=>v!=="espera"&&v!=="carregar").length+(estados.get("painel")==="carregar"?fracPainel:0);
  const emCurso=ETAPAS_ARRANQUE.filter(e=>estados.get(e.id)==="carregar").map(e=>e.titulo);
  progresso.actualizar(feitas,emCurso.length?"A carregar: "+emCurso.join(", ")+"…":"A concluir…");
 };
 const marcar=(id,estado,detalhe)=>{if(!activa())return;estados.set(id,estado);desenharEtapa(id,estado,detalhe);avancar();};
 const segs=t0=>Math.round((Date.now()-t0)/1000)+" s";
 const etapa=async(id,fn,resumo=()=>"")=>{
  const t0=Date.now();marcar(id,"carregar","");
  try{const r=await fn();verificar();let txt="";try{txt=resumo(r)||""}catch{}marcar(id,"ok",(txt?txt+" · ":"")+segs(t0));return r}
  catch(e){marcar(id,"erro",e.message||String(e));throw e}
 };
 arranqueActivo=(async()=>{
  try{
   const config=await etapa("sessao",()=>loadConfiguracoes(transporte()),c=>c.utilizador?.perfil||"");
   if(config.utilizador?.trocarCodigo&&PODE_TROCAR_CODIGO(config.utilizador)&&sessaoAcesso()){
    entradaPendente={email:quem};fecharArranque();abrirTroca("obrigatoria");return;
   }
   ligado=true;fecharAcesso();botoes();if(config.utilizador)mostrarUtilizador(config.utilizador);
   $("status-pill").textContent="● Ligado";$("source-title").textContent="Sessão iniciada";$("source-sub").textContent=quem;
   estadoLigacao("live","Sessão iniciada: "+quem,"Entrada por "+via+".");
   // Cadastro, contratos, férias e o mês salarial são independentes: carregam em paralelo.
   await Promise.allSettled([
    etapa("funcionarios",()=>carregar("funcionarios"),()=>{const l=M.colaboradores(linhas("funcionarios","tbl_funcionarios"));return l.length+" colaboradores ("+l.filter(c=>M.activo(c.estado)).length+" activos)"}),
    etapa("contratos",()=>carregar("contratos"),()=>M.adendas(linhas("contratos","tbl_adendas")).length+" adendas"),
    etapa("ferias",()=>carregar("ferias"),()=>linhas("ferias","tbl_ferias").length+" registos de férias"),
    etapa("lancamentos",()=>carregar("lancamentos"),()=>{const p=dados.lancamentos?.periodo;return p?M.NOME_MES[p.mes-1]+" "+p.ano+" · "+M.lancamentos(linhas("lancamentos","tbl_lançamento"),p.ano,p.mes).length+" lançamentos":""})]);
   verificar();
   // Indemnizações: só para os perfis que o fluxo aceita (Superadministrador e Administrador RH).
   if(podeIndemnizacoes())await etapa("indemnizacoes",()=>indemn.preparar().then(()=>indemn.dados()),d=>d?d.lista.length+" plano(s) · "+d.prest.length+" prestação(ões)":"").catch(()=>{});
   else if(!utilizadorActual?.propor)marcar("indemnizacoes","ignorado","Não se aplica ao seu perfil.");
   else if(!sessaoAcesso())marcar("indemnizacoes","ignorado","Disponível só com entrada por código de acesso.");
   else{marcar("indemnizacoes","ignorado","Endereço de gestão não configurado neste navegador.");$("arranque-config").hidden=false;}
   verificar();
   await etapa("painel",()=>painel.abrir(false,{estrito:true,progresso:(n,total)=>{if(!activa())return;fracPainel=Math.min(1,n/total);desenharEtapa("painel","carregar",n+" de "+total+" meses lidos");avancar();}}),()=>"12 meses lidos").catch(()=>{});
   verificar();
   render();
   const falhas=ETAPAS_ARRANQUE.filter(e=>estados.get(e.id)==="erro");
   if(!falhas.length){
    progresso.concluir("Tudo carregado.");
    await new Promise(ok=>requestAnimationFrame(()=>requestAnimationFrame(ok)));verificar();
    entrarNoPortal();
    return;
   }
   progresso.falhar(falhas.length+" parte(s) não foram carregadas: "+falhas.map(e=>e.titulo).join(", ")+". Pode tentar novamente ou entrar mesmo assim.");
   $("arranque-entrar").hidden=false;$("arranque-accoes").hidden=false;$("arranque-accoes").scrollIntoView({block:"nearest"});
  }catch(e){
   if(!activa())return;
   progresso.falhar(e.message||String(e));$("arranque-accoes").hidden=false;$("arranque-accoes").scrollIntoView({block:"nearest"});
  }
 })().finally(()=>{if(geracao===arranqueGeracao)arranqueActivo=null;});
 return arranqueActivo;
}
function entrarNoPortal(){fecharArranque();$("crumb").setAttribute("tabindex","-1");$("crumb").focus();}
$("arranque-entrar").addEventListener("click",()=>{if(!ligado)return;entrarNoPortal();showToast("Algumas partes não foram carregadas; as respectivas páginas indicam o erro.");});
// Tentar novamente: o que já foi carregado vem da memória; só as partes com erro voltam a ser pedidas.
$("arranque-repetir").addEventListener("click",()=>{if(arranqueEstados.get("painel")==="erro")painel.limpar();if(entradaActual)ligar(entradaActual.quem,entradaActual.via);});
$("arranque-config").addEventListener("submit",ev=>{ev.preventDefault();try{guardarUrlIndemnizacoes($("arranque-url").value);$("arranque-url").value="";$("arranque-repetir").click();}catch(e){showToast(e.message)}});
$("arranque-sair").addEventListener("click",()=>{
 if(sessaoAcesso()){sairAcesso();desligar();abrirAcesso();}else signOut().catch(e=>showToast(e.message));
});

function desligar(){
 arranqueGeracao++;arranqueActivo=null;fecharArranque();
 painel.limpar();relatorios.limpar();indemn.limpar();cacheIndemn=null;
 ligado=false;Object.keys(dados).forEach(k=>delete dados[k]);botoes();$("nav-acessos").hidden=true;$("nav-config").hidden=true;if(paginaActual==="acessos")go("dashboard");
 $("status-pill").textContent="● Ambiente de demonstração";$("source-title").textContent="Modo demonstração";$("source-sub").textContent="Sem ligação";$("avatar").textContent="RH";$("avatar").title="";
 ["contratos","adendas","lancamentos","ferias"].forEach(p=>showLoaded(p,false));
 ["employee-company","employee-department","employee-contract","pay-company","pay-department","pay-employee"].forEach(id=>$(id).value="");meses.clear();mesesCompletos=false;
 if(ficha.aberta())document.getElementById("ficha").close();
 render();
}
// ---------- Ecrã de entrada (código de acesso pessoal, fluxo RH_API_Acesso) ----------
// O login é confirmado logo no Excel (acção "configuracoes", a mais leve). Com Trocar_Codigo = Sim (código
// temporário definido pelo Superadministrador) o utilizador tem de escolher o seu código antes de continuar.
const ecra=$("login-screen");let modoTroca=null; // null | "obrigatoria" | "voluntaria"
function mostrarCampoUrl(mostrar){$("access-url-field").hidden=!mostrar;$("access-change-url").hidden=mostrar||Boolean(modoTroca)}
function passo(troca){
 modoTroca=troca;$("login-passo-entrar").hidden=Boolean(troca);$("login-passo-trocar").hidden=!troca;
 $("troca-actual-campo").hidden=troca!=="voluntaria";$("troca-cancelar").hidden=troca!=="voluntaria";
 $("troca-title").textContent=troca==="voluntaria"?"Alterar o código de acesso":"Definir o seu código de acesso";
 $("troca-intro").textContent=troca==="voluntaria"?"Escreva o código actual e o novo (pelo menos "+CODIGO_MINIMO+" caracteres).":"Está a usar um código temporário. Escolha agora um código pessoal (pelo menos "+CODIGO_MINIMO+" caracteres) que só você conheça.";
 $("access-submit").textContent=troca?"Guardar novo código":"Entrar";
 $("login-ms").hidden=Boolean(troca)||!authConfigured();$("access-change-url").hidden=Boolean(troca)||$("access-url-field").hidden===false;
 document.querySelector(".login-esqueci").hidden=Boolean(troca);
 ["troca-actual","troca-novo","troca-confirmar"].forEach(id=>$(id).value="");
}
function abrirAcesso(erro=""){
 fecharArranque();
 passo(null);mostrarCampoUrl(!urlGuardada());$("access-error").textContent=erro;$("access-code").value="";
 ecra.hidden=false;document.body.classList.add("sem-sessao");
 ($("access-email").value?$("access-code"):$("access-email")).focus();
}
function fecharAcesso(){ecra.hidden=true;document.body.classList.remove("sem-sessao")}
function abrirTroca(modo){passo(modo);$("access-error").textContent="";ecra.hidden=false;document.body.classList.add("sem-sessao");$(modo==="voluntaria"?"troca-actual":"troca-novo").focus()}
let entradaPendente=null; // {email} à espera da troca obrigatória
async function entrar(){
 const s=await entrarComCodigo({email:$("access-email").value,codigo:$("access-code").value,url:$("access-url-field").hidden?"":$("access-url").value});
 let r;
 try{r=await loadConfiguracoes({credenciais:s,url:urlGuardada()})}
 catch(e){sairAcesso();throw e.code==="RH_FORBIDDEN"?Error("E-mail ou código de acesso errados, ou conta inactiva."):e}
 $("access-code").value="";$("access-url").value="";$("login-config").hidden=true;
 // Só os perfis que o fluxo de gestão aceita (Superadministrador, Administrador RH) podem trocar o código no site.
 if(r.utilizador.trocarCodigo&&PODE_TROCAR_CODIGO(r.utilizador)){entradaPendente={email:s.email};abrirTroca("obrigatoria");return}
 if(r.utilizador.trocarCodigo)setTimeout(()=>showToast("Está a usar um código temporário. Peça ao Superadministrador para o substituir."),800);
 await concluirEntrada(s.email);
}
function concluirEntrada(email){fecharAcesso();entradaPendente=null;return ligar(email,"código de acesso")}
async function trocar(){
 const s=sessaoAcesso();if(!s)throw Error("A sessão terminou. Entre de novo.");
 const novo=$("troca-novo").value,conf=$("troca-confirmar").value;
 if(!validarCodigo(novo))throw Error("O novo código tem de ter pelo menos "+CODIGO_MINIMO+" caracteres.");
 if(novo!==conf)throw Error("A confirmação não coincide com o novo código.");
 if(modoTroca==="voluntaria"&&await chaveAcesso(s.email,$("troca-actual").value)!==s.chave)throw Error("O código actual não está certo.");
 const chaveNova=await chaveAcesso(s.email,novo);
 if(chaveNova===s.chave)throw Error("O novo código tem de ser diferente do actual.");
 if(!urlIndemnizacoes())throw Error("Este navegador não tem o endereço de gestão. Abra o link de primeiro acesso enviado pelo Superadministrador.");
 await acessoTrocar({chaveActual:s.chave,chaveNova},{credenciais:s,url:urlIndemnizacoes()});
 actualizarChaveSessao(chaveNova);
 showToast("Código de acesso alterado.");
 if(modoTroca==="obrigatoria")await concluirEntrada(s.email);else fecharAcesso();
}
$("code-signin").addEventListener("click",()=>abrirAcesso());
$("trocar-codigo").addEventListener("click",()=>abrirTroca("voluntaria"));
$("troca-cancelar").addEventListener("click",fecharAcesso);
$("access-change-url").addEventListener("click",()=>{mostrarCampoUrl(true);$("access-url").focus()});
$("login-ms").addEventListener("click",()=>signIn().catch(e=>{$("access-error").textContent=e.message}));
document.querySelectorAll("[data-mostrar]").forEach(b=>b.addEventListener("click",()=>{const i=$(b.dataset.mostrar),v=i.type==="password";i.type=v?"text":"password";b.textContent=v?"Esconder":"Mostrar"}));
$("access-form").addEventListener("submit",async ev=>{
 ev.preventDefault();const btn=$("access-submit");btn.disabled=true;$("access-error").textContent="";const t=btn.textContent;btn.textContent=modoTroca?"A guardar…":"A verificar…";
 try{if(modoTroca)await trocar();else await entrar()}
 catch(e){$("access-error").textContent=e.message}
 finally{btn.disabled=false;btn.textContent=t}
});
$("signin").addEventListener("click",()=>signIn().catch(e=>estadoLigacao("error","Sessão não iniciada",e.message)));
$("signout").addEventListener("click",()=>{
 if(sessaoAcesso()){sairAcesso();desligar();estadoLigacao("","Sessão terminada","Entre com o seu código de acesso para ver os dados.");abrirAcesso();return}
 signOut().catch(e=>estadoLigacao("error","Erro ao terminar sessão",e.message));
});

// ---------- ficha do colaborador (gravação via RH_API_Actualizar) ----------
function podeGravar(){return Boolean(sessaoAcesso()&&utilizadorActual?.propor)}
const ficha=criarFicha({
 funcionarios:()=>linhas("funcionarios","tbl_funcionarios"),
 adendas:()=>dados.contratos?linhas("contratos","tbl_adendas"):null,
 parametros:()=>dados.contratos?linhas("contratos","tbl_parametros_pagamento"):null,
 carregarContratos:()=>carregar("contratos"),
 podeGravar,
 utilizador:()=>sessaoAcesso()?.email||"",
 urlGravacao,guardarUrlGravacao,
 gravar:(modo,pedido)=>gravarFicha(modo,pedido),
 // Transferência entre empresas do grupo (Office Script RHIndemnizacoes, pelo mesmo fluxo das adendas).
 transferir:p=>transferirColaborador(p,transpAd()),
 recarregar:()=>carregar("funcionarios",true),
 aviso:showToast
});
$("new-employee").addEventListener("click",()=>{
 if(!ligado){abrirAcesso("Entre com o seu código de acesso para criar colaboradores.");return}
 if(!podeGravar()){showToast("O seu perfil ("+(utilizadorActual?.perfil||"desconhecido")+") só permite consultar. Gravar exige Superadministrador ou Administrador RH.");return}
 carregar("funcionarios").then(()=>ficha.novo()).catch(()=>{});
});

// ---------- lançamento salarial: folha, comparativo e Novo mês ----------
const lanc=iniciarLancamentos({
 periodo:()=>dados.lancamentos?.periodo||{ano:Number(year.value),mes:Number(month.value)},
 periodoMaisRecente:()=>dados.lancamentos?.periodo||null,
 lancamentosMes:()=>{const p=dados.lancamentos?.periodo;return p?doPeriodo(linhas("lancamentos","tbl_lançamento"),p.ano,p.mes):[]},
 filtros:()=>({empresa:$("pay-company").value,departamento:$("pay-department").value,codigo:$("pay-employee").value}),
 // A folha segue a tabela: mesma ordenação e, se a estrutura foi alterada, as mesmas colunas pela mesma ordem.
 vistaTabela:()=>{const cat=LC.catalogo(linhas("lancamentos","tbl_lançamento"),dados.funcionarios?linhas("funcionarios","tbl_funcionarios"):[]),porId=new Map(cat.map(c=>[c.id,c]));const p=LC.normalizar(colunasLanc,cat);
  return {colunas:p.colunas.map(id=>porId.get(id)).filter(Boolean),ordem:p.ordem&&porId.get(p.ordem.id)?{col:porId.get(p.ordem.id),dir:p.ordem.dir}:null,personalizada:!LC.eDefault({...p,ordem:null}),
   filtrar:brutas=>LC.filtrarCabecalho(M.lancamentos(brutas),filtrosCab,porId).map(m=>m.linha),
   filtrosTexto:Object.entries(filtrosCab).filter(([id])=>porId.has(id)).map(([id,v])=>porId.get(id).rotulo+": "+(v.length>3?v.length+" valores":v.map(x=>x||"(vazias)").join(", "))).join(" · ")}},
 operarMes,carregarMes,esquecerMes:(a,m)=>{meses.delete(a+"-"+m);mesesCompletos=false},
 funcionarios:forcar=>carregar("funcionarios",forcar).then(()=>linhas("funcionarios","tbl_funcionarios")),
 contratos:forcar=>carregar("contratos",forcar).then(()=>({adendas:unirAdendas(linhas("contratos","tbl_adendas"),linhas("contratos","tbl_adendas_colaborador"),linhas("contratos","tbl_adendas_detalhes")),parametros:linhas("contratos","tbl_parametros_pagamento")})),
 podeGravar,utilizador:()=>sessaoAcesso()?.email||"",urlGravacao,guardarUrlGravacao,
 gravarMes:pedido=>gravarNovoMes(pedido,{credenciais:sessaoAcesso(),url:urlGravacao()}),
 gravarLancamento:pedido=>gravarLancamento(pedido,{credenciais:sessaoAcesso(),url:urlGravacao()}),
 gravarEmFundo,
 reporInicial:({ano,mes,Empresa,Codigo})=>operarMes(async()=>{
  if(!podeGravar())throw Error("O seu perfil não permite repor lançamentos.");
  const r=await operarLancamentos("repor_inicial",{ano,mes,mesNome:M.NOME_MES[mes-1],Empresa,Codigo,utilizador:sessaoAcesso()?.email||""},
   {credenciais:sessaoAcesso(),url:urlGravacao()});
  meses.delete(ano+"-"+mes);mesesCompletos=false;
  await carregarLancamentos({ano,mes});
  return r;
 }),
 finalizarMes:pedido=>finalizarMes(pedido,{credenciais:sessaoAcesso(),url:urlGravacao()}),
 recarregarMes:(ano,mes)=>{meses.delete(ano+"-"+mes);mesesCompletos=false;carregarLancamentos({ano,mes}).catch(()=>{})},
 mostrarMes:(ano,mes)=>{year.value=String(ano);month.value=String(mes);carregarLancamentos({ano,mes}).catch(()=>{})},
 aviso:showToast
});
// ---------- Dashboard RH (Streamlit no navegador) ----------
const painel=iniciarPainel({
 ligado:()=>ligado,
 funcionarios:forcar=>carregar("funcionarios",forcar).then(()=>linhas("funcionarios","tbl_funcionarios")),
 carregarMes:(ano,mes,forcar)=>carregarMes(ano,mes,forcar),
 periodoMaisRecente:()=>carregar("lancamentos").then(d=>d?.periodo||null).catch(()=>null),
 // O Dashboard abre sem indemnizações se o perfil não as tiver ou se falharem (o erro fica indicado na própria área).
 indemnizacoes:forcar=>podeIndemnizacoes()?lerIndemnizacoes(forcar).catch(()=>null):Promise.resolve(null)
});
// ---------- Relatórios formais (PDF e Word) ----------
const relatorios=iniciarRelatorios({
 ligado:()=>ligado,
 funcionarios:()=>carregar("funcionarios").then(()=>linhas("funcionarios","tbl_funcionarios")),
 // Relatórios sem os lançamentos Retirados (sem contrato no período).
 carregarMes:(ano,mes)=>carregarMes(ano,mes).then(semRetirados),
 periodoMaisRecente:()=>carregar("lancamentos").then(d=>d?.periodo||null).catch(()=>null),
 utilizador:()=>utilizadorActual?.nome||sessaoAcesso()?.email||"",
 indemnizacoes:()=>lerIndemnizacoes(true),
 aviso:showToast
});
// Gravação de uma ficha. Se a edição for recusada porque a linha não tem Chave_RH, preenche as chaves em falta
// (Office Script, modo "chaves", pelo fluxo RH_API_Indemnizacoes) e tenta outra vez, uma única vez.
async function gravarFicha(modo,pedido){
 const t={credenciais:sessaoAcesso(),url:urlGravacao()};
 try{return await gravarColaborador(modo,pedido,t)}
 catch(e){
  if(modo!=="editar"||e?.status!==409||!urlIndemnizacoes())throw e;
  const r=await colaboradoresChaves({credenciais:sessaoAcesso(),url:urlIndemnizacoes()});
  if(!r.preenchidas)throw e;
  return gravarColaborador(modo,pedido,t);
 }
}
// Leitura partilhada das indemnizações (Dashboard e Relatórios). Sem sessão por código ou sem o endereço do fluxo → null.
let cacheIndemn=null;
function lerIndemnizacoes(forcar=false){
 if(!sessaoAcesso()||!urlIndemnizacoes())return Promise.resolve(null);
 if(!cacheIndemn||forcar)cacheIndemn=indemnizacoesListar({credenciais:sessaoAcesso(),url:urlIndemnizacoes()}).catch(e=>{cacheIndemn=null;throw e});
 return cacheIndemn;
}
// ---------- Indemnizações (fluxo próprio RH_API_Indemnizacoes) ----------
const indemn=iniciarIndemnizacoes({
 ligado:()=>ligado,
 ler:forcar=>lerIndemnizacoes(forcar),
 temUrl:()=>Boolean(sessaoAcesso()&&urlIndemnizacoes()),
 guardarUrl:url=>guardarUrlIndemnizacoes(url),
 transporte:()=>({credenciais:sessaoAcesso(),url:urlIndemnizacoes()}),
 funcionarios:()=>dados.funcionarios?linhas("funcionarios","tbl_funcionarios"):[],
 podeGravar,
 utilizador:()=>sessaoAcesso()?.email||"",
 // Saída do colaborador antes da indemnização: Estado = Inactivo + Data de Saída + Motivo, pelo mesmo caminho da ficha (RH_API_Actualizar).
 registarSaida:async(linha,{data,motivo})=>{
  if(!urlGravacao())throw Error("Falta o endereço de gravação para gravar a saída (cole-o uma vez na ficha de um colaborador).");
  const original=M.linhaParaFormulario(linha),entrada={...original,Estado:"Inactivo","Data de Saída":data,Motivo:motivo};
  const funcs=linhas("funcionarios","tbl_funcionarios");
  const {dados:d,erros}=M.validarColaborador(entrada,"editar",{original,existentes:funcs});
  if(erros.length)throw Error(erros.join(" "));
  const pedido=M.prepararGravacao("editar",d,{original,cabecalhos:M.colunas(funcs),utilizador:sessaoAcesso()?.email||""});
  if(pedido.ignorados.length)throw Error("O cadastro não tem a coluna de: "+pedido.ignorados.join(", ")+". A saída não foi gravada.");
  if(!pedido.alteracoes)return;
  await gravarFicha("editar",pedido);
  carregar("funcionarios",true).catch(()=>{});
 },
 aviso:showToast
});
// ---------- Adendas (escritas pelo Office Script através do fluxo RH_API_Indemnizacoes) ----------
const transpAd=()=>({credenciais:sessaoAcesso(),url:urlIndemnizacoes()});
const adn=AD.iniciarAdendas({
 ligado:()=>ligado,
 podeGravar,
 temUrl:()=>Boolean(sessaoAcesso()&&urlIndemnizacoes()),
 funcionarios:()=>dados.funcionarios?linhas("funcionarios","tbl_funcionarios"):[],
 registar:p=>adendaRegistar(p,transpAd()),
 aplicar:p=>adendaAplicar(p,transpAd()),
 revogar:p=>adendaRevogar(p,transpAd()),
 recarregar:()=>Promise.all([carregar("contratos",true),carregar("funcionarios",true)]).catch(e=>showToast(e.message)),
 aviso:showToast
});
$("nova-adenda").addEventListener("click",()=>{if(!ligado){abrirAcesso("Entre com o seu código de acesso para registar adendas.");return}carregar("funcionarios");adn.nova()});
$("btn-preview").addEventListener("click",()=>lanc.preVisualizar());
$("btn-pdf").addEventListener("click",e=>{const b=e.currentTarget;b.disabled=true;lanc.exportarFolha("pdf").catch(x=>showToast(x.message)).finally(()=>b.disabled=false)});
$("btn-xlsx").addEventListener("click",e=>{const b=e.currentTarget;b.disabled=true;lanc.exportarFolha("xlsx").catch(x=>showToast(x.message)).finally(()=>b.disabled=false)});
$("btn-comparativo").addEventListener("click",()=>lanc.comparativo());
$("btn-finalizar").addEventListener("click",()=>{if(!ligado){abrirAcesso("Entre com o seu código de acesso para finalizar o mês.");return}lanc.finalizar()});
$("novo-mes").addEventListener("click",()=>{if(!ligado){abrirAcesso("Entre com o seu código de acesso para criar um novo mês.");return}lanc.novoMes()});

// ---------- Acessos (só Superadministrador) ----------
const acessosPag=iniciarAcessos({
 temUrl:()=>Boolean(sessaoAcesso()&&urlIndemnizacoes()),
 guardarUrl:url=>guardarUrlIndemnizacoes(url),
 listar:()=>acessosListar({credenciais:sessaoAcesso(),url:urlIndemnizacoes()}),
 gravar:u=>acessosGravar(u,{credenciais:sessaoAcesso(),url:urlIndemnizacoes()}),
 codigo:p=>acessosCodigo(p,{credenciais:sessaoAcesso(),url:urlIndemnizacoes()}),
 chave:(email,codigo)=>chaveAcesso(email,codigo),
 gerarCodigo:()=>gerarCodigoTemporario(),
 minimo:CODIGO_MINIMO,
 eu:()=>sessaoAcesso()?.email||"",
 empresas:()=>dados.funcionarios?[...new Set(linhas("funcionarios","tbl_funcionarios").map(f=>String(f.Empresa??"").trim()).filter(Boolean))].sort():[],
 // Só os perfis que gravam recebem os endereços de gestão e de gravação; os restantes só o de consulta.
 link:u=>{const adm=/administrador/i.test(u.perfil);return linkConfiguracao(location.origin+location.pathname,{gravacao:adm,gestao:adm,email:u.email})},
 aviso:showToast
});
render();
(async()=>{
 // Link de primeiro acesso (#config=…): guarda os endereços dos fluxos neste navegador e limpa a barra de endereço.
 try{
  const c=lerConfiguracaoDoLink(location.hash);
  if(c){history.replaceState(null,"",location.pathname);if(c.email)$("access-email").value=c.email;
   $("login-config").hidden=false;$("login-config").textContent="Este navegador ficou configurado para o Sistema RH. Entre com o código que recebeu.";}
 }catch(e){history.replaceState(null,"",location.pathname);$("access-error").textContent=e.message}
 const s=sessaoAcesso();
 if(s&&urlGuardada()){ligar(s.email,"código de acesso");return}
 if(location.hash==="#entrar")history.replaceState(null,"",location.pathname);
 botoes();
 if(authConfigured()){
  try{
   await initAuth();botoes();
   const conta=currentAccount();
   if(conta){ligar(conta.username,"conta Microsoft");return}
  }catch(e){estadoLigacao("error","Erro de autenticação",e.message)}
 }
 const erro=$("access-error").textContent;abrirAcesso(erro);
})();
