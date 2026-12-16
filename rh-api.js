import {RH_CONFIG} from './rh-config.js';
import {readTables} from './rh-data.js';

// Perfis definidos em tbl_utilizadores_RH. A interface usa-os apenas para orientar o utilizador;
// a autorização efectiva é verificada no fluxo Power Automate.
const PERFIS = {
  'superadministrador': {perfil: 'Superadministrador', consultar: true, propor: true, aprovar: true},
  'administrador rh': {perfil: 'Administrador RH', consultar: true, propor: true, aprovar: false},
  'tecnico rh': {perfil: 'Técnico RH', consultar: true, propor: false, aprovar: false},
  'gestor': {perfil: 'Gestor', consultar: true, propor: false, aprovar: false}
};

const key = value => String(value ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();

export function permissoes(perfil) {
  return PERFIS[key(perfil)] || {perfil: String(perfil ?? ''), consultar: false, propor: false, aprovar: false};
}

export class ApiError extends Error {
  constructor(message, status, code) {
    super(message);
    this.status = status;
    this.code = code;
  }
}

// Dois modos de autenticação:
//  - getToken: token Microsoft Entra (fluxos "Any user in my tenant");
//  - credenciais {email, chave}: código pessoal (fluxo RH_API_Acesso), sem login Microsoft.
export async function callApi(action, {getToken, credenciais, params, fetchImpl = globalThis.fetch, url = RH_CONFIG.apiUrl} = {}) {
  const headers = {'Content-Type': 'application/json'};
  // params: filtros opcionais (ex.: {ano, mes} para lançamentos); não podem substituir a acção nem as credenciais.
  const pedido = {...(params || {}), action};
  if (credenciais) {
    if (!credenciais.email || !credenciais.chave) throw new ApiError('Inicie sessão com o seu e-mail e código de acesso.', 0, 'RH_AUTH');
    if (!url) throw new ApiError('Falta o endereço de acesso.', 0, 'RH_AUTH');
    pedido.email = credenciais.email;
    pedido.chave = credenciais.chave;
  } else {
    if (typeof getToken !== 'function') throw new ApiError('Autenticação indisponível.', 0, 'RH_AUTH');
    headers.Authorization = 'Bearer ' + await getToken();
  }
  let response;
  try {
    response = await fetchImpl(url, {method: 'POST', headers, body: JSON.stringify(pedido)});
  } catch {
    throw new ApiError('Não foi possível contactar o servidor. Verifique a ligação.', 0, 'RH_NETWORK');
  }
  let body = null, texto = '';
  if (typeof response.text === 'function') {
    try { texto = await response.text(); } catch { texto = ''; }
    try { body = texto ? JSON.parse(texto) : null; } catch { body = null; }
  } else { try { body = await response.json(); } catch { body = null; } }
  if (response.status === 401) throw new ApiError('Sessão Microsoft inválida ou expirada. Inicie sessão novamente.', 401, 'RH_AUTH');
  if (response.status === 403) {
    if (credenciais && body?.erro) throw new ApiError(body.erro, 403, 'RH_FORBIDDEN');
    if (credenciais) throw new ApiError('E-mail ou código de acesso inválidos, ou conta não activa.', 403, 'RH_FORBIDDEN');
    const quem = body?.email ? ' (' + body.email + ')' : '';
    throw new ApiError('A sua conta' + quem + ' não está autorizada no Sistema RH. Peça acesso a um Superadministrador.', 403, 'RH_FORBIDDEN');
  }
  const razao = motivoErro(body, texto);
  if (response.status === 400) throw new ApiError(razao || 'Pedido inválido.', 400, 'RH_ACTION');
  if (!response.ok && razao) throw new ApiError(razao + ' (' + response.status + ')', response.status, response.status === 409 ? 'RH_CONFLITO' : 'RH_NAO_ENCONTRADO');
  if (!response.ok || !body || body.ok !== true) {
    throw new ApiError(razao ? razao + ' (' + response.status + ')' : 'O servidor devolveu uma resposta inválida (' + response.status + ').', response.status, 'RH_RESPONSE');
  }
  return body;
}

// Motivo de uma resposta de erro, venha ele do fluxo ({erro}), do Office Script ({erros}, também dentro de
// "resultado" ou em texto JSON) ou do próprio Power Automate ({error:{code,message}}).
export function motivoErro(body, texto = '') {
  const lista = v => { if (typeof v === 'string') { try { v = JSON.parse(v); } catch { return v.trim() ? [v.trim()] : []; } }
    return Array.isArray(v) ? v.map(x => String(x ?? '').trim()).filter(Boolean) : []; };
  if (body && typeof body === 'object') {
    if (typeof body.erro === 'string' && body.erro.trim()) return body.erro.trim();
    let r = body.resultado;
    if (typeof r === 'string') { try { r = JSON.parse(r); } catch { r = null; } }
    const erros = [...lista(body.erros), ...(r && typeof r === 'object' ? [...lista(r.erros), ...(typeof r.erro === 'string' ? [r.erro] : [])] : [])];
    if (erros.length) return [...new Set(erros)].slice(0, 5).join('; ') + (erros.length > 5 ? ' (e mais ' + (erros.length - 5) + ')' : '');
    const e = body.error;
    if (e && typeof e === 'object' && (e.message || e.code)) return 'Power Automate: ' + [e.code, e.message].filter(Boolean).join(' — ');
    return '';
  }
  const t = String(texto || '').replace(/\s+/g, ' ').trim();
  return t ? t.slice(0, 200) : '';
}

export async function loadConfiguracoes(deps = {}) {
  const body = await callApi('configuracoes', deps);
  // O fluxo de acesso por código devolve {tabelas:[{tabela, linhas}]}; o fluxo Entra devolve as tabelas no topo.
  if (Array.isArray(body.tabelas)) {
    for (const item of body.tabelas) if (item && typeof item.tabela === 'string' && Array.isArray(item.linhas)) body[item.tabela] = item.linhas;
  }
  const user = body.utilizador || {};
  return {
    utilizador: {nome: user.Nome || '', email: user.Email || '', empresa: user.Empresa || '', ...permissoes(user.Perfil), trocarCodigo: /^sim$/i.test(String(user.Trocar_Codigo ?? '').trim())},
    tables: readTables(body)
  };
}

// Módulos servidos pelo fluxo RH_API_Consultar e as tabelas que cada um devolve.
// A lista oficial está no próprio fluxo; aqui serve para validar a resposta.
export const MODULOS = Object.freeze({
  funcionarios: ['tbl_funcionarios'],
  contratos: ['tbl_adendas', 'tbl_parametros_pagamento'],
  lancamentos: ['tbl_lançamento', 'Table1', 'tbl_arredondamento'],
  ferias: ['tbl_ferias', 'tbl_feriados']
});

export async function loadModulo(action, deps = {}) {
  const esperadas = MODULOS[action];
  if (!esperadas) throw new ApiError('Módulo desconhecido: ' + action, 0, 'RH_ACTION');
  const body = await callApi(action, {url: RH_CONFIG.apiConsultarUrl, ...deps});
  if (!Array.isArray(body.tabelas)) throw new ApiError('Resposta sem tabelas.', 200, 'RH_RESPONSE');
  const tabelas = {};
  for (const item of body.tabelas) {
    if (!item || typeof item.tabela !== 'string' || !Array.isArray(item.linhas)) throw new ApiError('Tabela com formato inválido.', 200, 'RH_RESPONSE');
    tabelas[item.tabela] = item.linhas.map(linha => ({...linha}));
  }
  const faltam = esperadas.filter(nome => !(nome in tabelas));
  if (faltam.length) throw new ApiError('Resposta incompleta: ' + faltam.join(', ') + '.', 200, 'RH_RESPONSE');
  const user = body.utilizador || {};
  return {
    utilizador: {nome: user.Nome || '', email: user.Email || '', empresa: user.Empresa || '', ...permissoes(user.Perfil), trocarCodigo: /^sim$/i.test(String(user.Trocar_Codigo ?? '').trim())},
    action,
    tabelas
  };
}

// Gravação directa de um colaborador (fluxo RH_API_Actualizar). modo: 'criar' | 'editar'.
// O colaborador é identificado por Empresa + Código (alvo); dados usa os cabeçalhos reais da tabela.
// O fluxo só aceita perfis Superadministrador ou Administrador RH.
export async function gravarColaborador(modo, {alvo, dados} = {}, deps = {}) {
  if (!['criar', 'editar'].includes(modo)) throw new ApiError('Modo de gravação inválido.', 0, 'RH_ACTION');
  if (!alvo?.Empresa || !alvo?.Codigo) throw new ApiError('Falta a Empresa ou o Código do colaborador.', 0, 'RH_ACTION');
  const body = await callApi('colaborador_gravar', {...deps, params: {modo, alvo, dados}});
  return {modo: body.modo || modo, codigo: body.codigo || alvo.Codigo, empresa: body.empresa || alvo.Empresa};
}

// Novo mês (fluxo RH_API_Actualizar, acção lancamento_novo_mes): o site prepara as linhas com as regras do VBA
// (rh-folha.js) e o fluxo responde 202 logo que aceita o pedido; a gravação continua no Power Automate.
export async function gravarNovoMes({ano, mes, mesNome, linhas} = {}, deps = {}) {
  if (!Array.isArray(linhas) || !linhas.length) throw new ApiError('Não há lançamentos para gravar.', 0, 'RH_ACTION');
  const body = await callApi('lancamento_novo_mes', {...deps, params: {ano: Number(ano), mes: Number(mes), mesNome, linhas}});
  return {total: Number(body.total) || linhas.length, modo: body.modo};
}

// Edição de um lançamento do mês (Office Script, modo "editar"): só as entradas mensais e as condições
// sincronizadas com o contrato. O fluxo responde com o resultado do script ({ok, alteradas}).
export async function gravarLancamento({ano, mes, mesNome, linha} = {}, deps = {}) {
  if (!linha || !linha.Empresa || !linha.Codigo) throw new ApiError('Lançamento sem Empresa/Código.', 0, 'RH_ACTION');
  const body = await callApi('lancamento_editar', {...deps, params: {ano: Number(ano), mes: Number(mes), mesNome, linhas: [linha]}});
  // O script devolve a linha recalculada (body.linha); sem ela o site relê o mês.
  let linhaExcel = body.linha;
  if (typeof linhaExcel === 'string') { try { linhaExcel = JSON.parse(linhaExcel); } catch { linhaExcel = null; } }
  if (!linhaExcel || typeof linhaExcel !== 'object' || Array.isArray(linhaExcel)) linhaExcel = null;
  return {alteradas: Number(body.alteradas) || 1, linha: linhaExcel};
}

// Operações v2/v3 passam no ramo existente lancamento_editar, sem mudar os parâmetros do script.
// v2: recalcular_pendentes, repor_inicial. v3 (Carregar mês): retirar_pendentes, introduzir_lancamentos.
const VERSAO_OPERACAO = {recalcular_pendentes: 2, repor_inicial: 2, retirar_pendentes: 3, introduzir_lancamentos: 3, retirar_sem_contrato: 4};
export async function operarLancamentos(operacao, {ano, mes, mesNome, atualizacoes, retirar, linhas, Empresa, Codigo, utilizador = ""}, deps = {}) {
  const versao = VERSAO_OPERACAO[operacao];
  if (!versao) throw new ApiError("Operação inválida.", 0, "RH_ACTION");
  const envelope = {__rh_operacao: operacao};
  if (operacao === "retirar_pendentes" || operacao === "retirar_sem_contrato") envelope.retirar = retirar;
  else if (operacao === "introduzir_lancamentos") envelope.linhas = linhas;
  else Object.assign(envelope, {Empresa, Codigo, atualizacoes, "Utilizador Alteracao": utilizador, "Data Ultima Alteracao": Date.now() / 86400000 + 25569});
  const body = await callApi('lancamento_editar', {...deps, params: {ano: Number(ano), mes: Number(mes), mesNome, linhas: [envelope]}});
  let r = body.linha;
  if (typeof r === 'string') { try { r = JSON.parse(r); } catch { r = null; } }
  if (r?.versao !== versao || r.operacao !== operacao || !Array.isArray(r.linhas))
    throw new ApiError(versao >= 3
      ? "O script do Excel ainda não sabe retirar/introduzir lançamentos. Actualize o Office Script LancamentoNovoMes com a versão do GitHub."
      : "Resposta sem confirmação do recálculo/reposição. Actualize o Office Script LancamentoNovoMes e confirme a resposta do fluxo.", 0, "RH_SCRIPT_VERSION");
  return r;
}

// Finalizar mês (modo "finalizar"): todos os lançamentos do mês passam a Finalizado / Revisto = Sim.
export async function finalizarMes({ano, mes, mesNome, utilizador = '', agoraSerie = ''} = {}, deps = {}) {
  if (!mesNome) throw new ApiError('Mês inválido.', 0, 'RH_ACTION');
  const body = await callApi('lancamento_finalizar', {...deps, params: {ano: Number(ano), mes: Number(mes), mesNome,
    linhas: [{'Utilizador Alteracao': utilizador, 'Data Ultima Alteracao': agoraSerie}]}});
  return {alteradas: Number(body.alteradas) || 0};
}

// ---------- Indemnizações (fluxo RH_API_Indemnizacoes → Office Script RHIndemnizacoes) ----------
// O fluxo responde com o objecto do script ({ok, …}); aceita também {resultado: <objecto ou texto JSON>}.
function resultadoScript(body) {
  let r = body?.resultado ?? body;
  if (typeof r === 'string') { try { r = JSON.parse(r); } catch { throw new ApiError('Resposta do script inválida.', 200, 'RH_RESPONSE'); } }
  if (!r || r.ok !== true) throw new ApiError(r?.erro || 'O pedido foi recusado.', 409, 'RH_CONFLITO');
  return r;
}
const listaJson = v => { if (Array.isArray(v)) return v; try { const x = JSON.parse(v || '[]'); return Array.isArray(x) ? x : []; } catch { return []; } };
export async function indemnizacoesListar(deps = {}) {
  const r = resultadoScript(await callApi('indemnizacoes_listar', deps));
  return {indemnizacoes: listaJson(r.listaIndemnizacoes ?? r.indemnizacoes), prestacoes: listaJson(r.listaPrestacoes ?? r.prestacoes)};
}
export async function indemnizacaoGravar(pedido, deps = {}) {
  return resultadoScript(await callApi('indemnizacao_gravar', {...deps, params: {dados: JSON.stringify(pedido)}}));
}
export async function prestacaoPagar({id, paga = true, data = ''}, deps = {}) {
  return resultadoScript(await callApi('prestacao_pagar', {...deps, params: {dados: JSON.stringify({id, paga, data})}}));
}
// Preenche a Chave_RH (EMPRESA|CÓDIGO) onde estiver vazia; sem ela o RH_API_Actualizar não encontra a linha a editar.
export async function colaboradoresChaves(deps = {}) {
  const r = resultadoScript(await callApi('colaboradores_chaves', {...deps, params: {dados: '{}'}}));
  return {preenchidas: Number(r.preenchidas) || 0, semCodigo: Number(r.semCodigo) || 0};
}
// Escalões salariais por empresa (tbl_escaloes_lancamento), pelo mesmo fluxo e script. A acção é uma das que o
// fluxo já aceita; o script reconhece os escalões por dados.modulo = "escaloes".
const escaloesPedido = (dados, deps) => callApi('indemnizacoes_listar', {...deps, params: {dados: JSON.stringify({modulo: 'escaloes', ...dados})}}).then(resultadoScript);
export async function escaloesLer(deps = {}) {
  const r = await escaloesPedido({op: 'ler'}, deps);
  return listaJson(r.listaEscaloes);
}
export async function escaloesGravar({empresa, criterio, faixas}, deps = {}) {
  const r = await escaloesPedido({op: 'gravar', empresa, criterio, faixas}, deps);
  return {gravados: Number(r.alteradas) || 0, linhas: listaJson(r.listaEscaloes)};
}
export async function escaloesAplicarMes({ano, mesNome}, deps = {}) {
  const r = await escaloesPedido({op: 'aplicar', ano: Number(ano), mesNome}, deps);
  return {alteradas: Number(r.alteradas) || 0, semEscalao: Number(r.semEscalao) || 0};
}
// Vários meses de um ano; simular: só conta. porMes: [{mes, linhas, alterar, semEscalao, finalizadasMantidas}]
// (um script antigo ignora meses/simular: sem porMes, a interface recusa e pede a actualização do script).
export async function escaloesAplicar({ano, meses, incluirFinalizados = false, simular = false}, deps = {}) {
  const r = await escaloesPedido({op: 'aplicar', ano: Number(ano), meses, mesNome: meses[0], incluirFinalizados: Boolean(incluirFinalizados), simular: Boolean(simular)}, deps);
  let porMes = null;
  try { porMes = r.porMes ? JSON.parse(r.porMes) : null; } catch { porMes = null; }
  return {alteradas: Number(r.alteradas) || 0, semEscalao: Number(r.semEscalao) || 0, simulado: r.simulado === true, porMes};
}
// ---------- Acessos (tbl_utilizadores_RH) ----------
// Troca do próprio código (dados.modulo = "trocar"). O fluxo RH_API_Indemnizacoes só aceita os perfis com
// permissão de gravação (Superadministrador e Administrador RH); o script confirma que é o próprio e a chave actual.
export const PODE_TROCAR_CODIGO = u => Boolean(u?.propor);
export async function acessoEstado(deps = {}) {
  const r = resultadoScript(await callApi('indemnizacoes_listar', {...deps, params: {dados: JSON.stringify({modulo: 'trocar', op: 'estado'})}}));
  return {trocar: r.trocar === true};
}
export async function acessoTrocar({chaveActual, chaveNova}, deps = {}) {
  resultadoScript(await callApi('indemnizacoes_listar', {...deps, params: {dados: JSON.stringify({modulo: 'trocar', chaveActual, chaveNova})}}));
  return {ok: true};
}
// Gestão (só Superadministrador; o script confirma o perfil de quem pede).
const acessosPedido = (dados, deps) => callApi('indemnizacoes_listar', {...deps, params: {dados: JSON.stringify({modulo: 'acessos', ...dados})}})
  .then(resultadoScript).then(r => listaJson(r.listaUtilizadores));
export const acessosListar = (deps = {}) => acessosPedido({op: 'listar'}, deps);
export const acessosGravar = (u, deps = {}) => acessosPedido({op: 'gravar', ...u}, deps);
export const acessosCodigo = ({email, chave}, deps = {}) => acessosPedido({op: 'codigo', email, chave}, deps);
export async function adendaRegistar(pedido, deps = {}) {
  return resultadoScript(await callApi('adenda_registar', {...deps, params: {dados: JSON.stringify(pedido)}}));
}
export async function adendaAplicar({ids}, deps = {}) {
  return resultadoScript(await callApi('adenda_aplicar', {...deps, params: {dados: JSON.stringify({ids})}}));
}
export async function adendaRevogar({ids, motivo}, deps = {}) {
  return resultadoScript(await callApi('adenda_revogar', {...deps, params: {dados: JSON.stringify({ids, motivo})}}));
}
export async function indemnizacaoAnular({id, observacoes = ''}, deps = {}) {
  return resultadoScript(await callApi('indemnizacao_anular', {...deps, params: {dados: JSON.stringify({id, observacoes})}}));
}

// Transferência entre empresas do grupo (Office Script RHIndemnizacoes, accao/modulo "transferir"):
// origem fica Inactivo com Data de Saída; destino é criado com os mesmos dados, novo código e Data Entrada Empresa.
export async function transferirColaborador({empresa, codigo, empresaDestino, codigoDestino, dataSaida, dataEntrada}, deps = {}) {
  return callApi('indemnizacoes_listar', {...deps, params: {dados: JSON.stringify({modulo: 'transferir', empresa, codigo, empresaDestino, codigoDestino, dataSaida, dataEntrada})}}).then(resultadoScript);
}
