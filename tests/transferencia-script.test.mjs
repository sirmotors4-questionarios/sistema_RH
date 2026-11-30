import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {stripTypeScriptTypes} from 'node:module';
import vm from 'node:vm';
// Executa o Office Script RHIndemnizacoes (accao «transferir») sobre tabelas em memória.
const source = stripTypeScriptTypes(readFileSync(new URL('../office-scripts/RHIndemnizacoes.ts', import.meta.url), 'utf8'));
const ctx = vm.createContext({}); vm.runInContext(source, ctx);
function tabela(headers, rows) {
  const range = (r = 0, c = 0, nr = rows.length, nc = headers.length) => ({
    getValues: () => rows.slice(r, r + nr).map(l => l.slice(c, c + nc)),
    getFormulas: () => rows.slice(r, r + nr).map(l => l.slice(c, c + nc).map(v => typeof v === 'string' && v.startsWith('=') ? v : v)),
    getRow: i => range(r + i, c, 1, nc), getCell: (i, j) => ({...range(r + i, c + j, 1, 1), setNumberFormat: () => {}}),
    setValue: v => { rows[r][c] = v; }, setValues: vs => vs.forEach((l, i) => l.forEach((v, j) => rows[r + i][c + j] = v))});
  return {getHeaderRowRange: () => ({getValues: () => [headers]}), getRangeBetweenHeaderAndTotal: () => range(), getRowCount: () => rows.length,
    addColumn: (i, v, nome) => { headers.push(nome); rows.forEach(l => l.push('')); }, addRows: (i, vs) => rows.push(...vs.map(l => [...l])), rows, headers};
}
const CAB = ['Codigo', 'Chave_RH', 'Nome', 'Empresa', 'Estado', 'Data de Saída', 'Motivo', 'Data Admissao', 'Anos de Trabalho', 'Vencimento Base', 'NUIT', 'Data Ultima Alteracao', 'Utilizador Alteracao'];
function livro() {
  const func = tabela([...CAB], [
    ['0040', 'SIR|0040', 'Pessoa X', 'SIR', 'Activo', '', '', 40000, '=YEARFRAC([@[Data Admissao]],TODAY())', 25000, '123456789', '', ''],
    ['0300', 'METROBUS|0300', 'Outra', 'METROBUS', 'Activo', '', '', 45000, '=YEARFRAC([@[Data Admissao]],TODAY())', 9000, '', '', '']]);
  const util = tabela(['Email', 'Perfil', 'Estado', 'Codigo_Hash'], [['rh@sir.co.mz', 'Administrador RH', 'Activo', ''], ['ver@sir.co.mz', 'Gestor', 'Activo', '']]);
  const t = {tbl_funcionarios: func, tbl_utilizadores_RH: util};
  return {func, getTable: n => t[n]};
}
const transferir = (w, p, u = 'rh@sir.co.mz') => JSON.parse(JSON.stringify(ctx.main(w, 'transferir', JSON.stringify(p), u)));
const pedido = {empresa: 'SIR', codigo: '40', empresaDestino: 'METROBUS', codigoDestino: '301', dataSaida: '2026-11-20', dataEntrada: '2026-11-21'};
const ler = (w, i) => Object.fromEntries(w.func.headers.map((h, j) => [h, w.func.rows[i][j]]));

test('transferir: origem Inactivo com saída; destino com os mesmos dados, novo código, entrada e ligação', () => {
  const w = livro();
  const r = transferir(w, pedido);
  assert.equal(r.ok, true, r.erro); assert.equal(r.id, 'METROBUS|0301');
  const o = ler(w, 0), n = ler(w, 2);
  assert.equal(o.Estado, 'Inactivo'); assert.equal(o['Data de Saída'], 46346); assert.equal(o.Motivo, 'Transferência para METROBUS | 0301');
  assert.equal(n.Nome, 'Pessoa X'); assert.equal(n.Empresa, 'METROBUS'); assert.equal(n.Codigo, '0301'); assert.equal(n.Chave_RH, 'METROBUS|0301');
  assert.equal(n['Data Admissao'], 40000); assert.equal(n['Vencimento Base'], 25000); assert.equal(n.NUIT, '123456789');
  assert.equal(n['Anos de Trabalho'], '=YEARFRAC([@[Data Admissao]],TODAY())');
  assert.equal(n.Estado, 'Activo'); assert.equal(n['Data de Saída'], ''); assert.equal(n.Motivo, '');
  assert.equal(n['Data Entrada Empresa'], 46347); assert.equal(n['Empresa Anterior'], 'SIR'); assert.equal(n['Codigo Anterior'], '0040');
});
test('transferir: recusa perfil sem permissão, código ocupado, datas trocadas e mesma empresa', () => {
  assert.match(transferir(livro(), pedido, 'ver@sir.co.mz').erro, /Superadministrador ou o Administrador RH/);
  assert.match(transferir(livro(), {...pedido, codigoDestino: '300'}).erro, /Já existe/);
  assert.match(transferir(livro(), {...pedido, dataEntrada: '2026-11-20'}).erro, /posterior/);
  assert.match(transferir(livro(), {...pedido, empresaDestino: 'sir'}).erro, /diferente/);
  const w = livro(); transferir(w, pedido);
  assert.match(transferir(w, {...pedido, codigoDestino: '302'}).erro, /já está Inactivo/);
});
