import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {stripTypeScriptTypes} from 'node:module';
import vm from 'node:vm';
// Office Script RHIndemnizacoes, escalões «aplicar»: vários meses, Finalizados opcionais e simulação (dados fictícios).
const source = stripTypeScriptTypes(readFileSync(new URL('../office-scripts/RHIndemnizacoes.ts', import.meta.url), 'utf8'));
const ctx = vm.createContext({}); vm.runInContext(source, ctx);
function tabela(headers, rows) {
  let escritas = 0;
  const range = (r = 0, c = 0, nr = rows.length, nc = headers.length) => ({
    getValues: () => rows.slice(r, r + nr).map(l => l.slice(c, c + nc)),
    getFormulas: () => rows.slice(r, r + nr).map(l => l.slice(c, c + nc)),
    getRow: i => range(r + i, c, 1, nc), getCell: (i, j) => range(r + i, c + j, 1, 1),
    setValue: v => { rows[r][c] = v; }, setValues: vs => { escritas++; vs.forEach((l, i) => l.forEach((v, j) => rows[r + i][c + j] = v)); }});
  return {getHeaderRowRange: () => ({getValues: () => [headers]}), getRangeBetweenHeaderAndTotal: () => range(), getRowCount: () => rows.length,
    getColumnByName: n => ({getRangeBetweenHeaderAndTotal: () => range(0, headers.indexOf(n), rows.length, 1)}),
    addColumn: (i, v, nome) => { headers.push(nome); rows.forEach(l => l.push('')); }, addRows: (i, vs) => rows.push(...vs.map(l => [...l])), rows, headers, escritas: () => escritas};
}
const LC = ['Empresa', 'Codigo', 'Ano', 'Mês', 'Estado do Lançamento', 'Salario Liquido', 'Escalão'];
function livro() {
  const esc = tabela(['Empresa', 'Criterio', 'Escalao', 'Valor_Inicial', 'Ordem', 'Data Ultima Alteracao', 'Utilizador Alteracao'], [
    ['Todas', 'Salario Liquido', '1º Escalão', 0, 1, '', ''], ['Todas', 'Salario Liquido', '2º Escalão', 20000, 2, '', ''], ['Todas', 'Salario Liquido', '3º Escalão', 60000, 3, '', '']]);
  const lanc = tabela([...LC], [
    ['SIR', '0001', 2026, 'Janeiro', 'Finalizado', 15000, ''],
    ['SIR', '0002', 2026, 'Janeiro', 'Finalizado', 75000, ''],
    ['SIR', '0001', 2026, 'Fevereiro', 'Pendente', 25000, ''],
    ['SIR', '0002', 2026, 'Março', 'Alterado', 0, 'velho'],
    ['SIR', '0001', 2025, 'Janeiro', 'Finalizado', 15000, ''],
  ]);
  const util = tabela(['Email', 'Perfil', 'Estado', 'Codigo_Hash'], [['admin@sir.co.mz', 'Superadministrador', 'Activo', ''], ['rh@sir.co.mz', 'Administrador RH', 'Activo', '']]);
  const t = {tbl_escaloes_lancamento: esc, 'tbl_lançamento': lanc, tbl_utilizadores_RH: util};
  return {lanc, getTable: n => t[n], getWorksheet: () => null};
}
const aplicar = (w, p, u = 'admin@sir.co.mz') => JSON.parse(JSON.stringify(ctx.main(w, 'listar', JSON.stringify({modulo: 'escaloes', op: 'aplicar', ...p}), u)));
const escaloes = w => w.lanc.rows.map(l => l[6]);

test('simular vários meses não escreve e conta por mês', () => {
  const w = livro();
  const r = aplicar(w, {ano: 2026, meses: ['Janeiro', 'Fevereiro', 'Março'], incluirFinalizados: true, simular: true});
  assert.equal(r.ok, true, r.erro); assert.equal(r.simulado, true); assert.equal(r.alteradas, 4);
  assert.deepEqual(escaloes(w), ['', '', '', 'velho', ''], 'nada escrito');
  const m = JSON.parse(r.porMes);
  assert.deepEqual(m.map(x => [x.mes, x.linhas, x.alterar, x.semEscalao]), [['Janeiro', 2, 2, 0], ['Fevereiro', 1, 1, 0], ['Março', 1, 1, 0]]);
});

test('aplicar vários meses com Finalizados; outro ano não muda', () => {
  const w = livro();
  const r = aplicar(w, {ano: 2026, meses: ['Janeiro', 'Fevereiro', 'Março'], incluirFinalizados: true});
  assert.equal(r.ok, true, r.erro); assert.equal(r.alteradas, 4);
  assert.deepEqual(escaloes(w), ['1º Escalão', '3º Escalão', '2º Escalão', '1º Escalão', '']);
});

test('sem incluir Finalizados: mantém-nos e conta-os; mês único (chamada antiga) continua a funcionar', () => {
  const w = livro();
  const r = aplicar(w, {ano: 2026, meses: ['Janeiro', 'Fevereiro']});
  assert.equal(r.alteradas, 1);
  assert.deepEqual(JSON.parse(r.porMes).map(x => [x.mes, x.finalizadasMantidas]), [['Janeiro', 2], ['Fevereiro', 0]]);
  assert.deepEqual(escaloes(w).slice(0, 3), ['', '', '2º Escalão']);
  assert.equal(aplicar(livro(), {ano: 2026, mesNome: 'Fevereiro'}).alteradas, 1);
  assert.match(aplicar(livro(), {ano: 2026, meses: ['Dezembro']}).erro, /Não há lançamentos/);
  assert.match(aplicar(livro(), {ano: 2026, meses: ['Janeiro']}, 'rh@sir.co.mz').erro, /Superadministrador/);
});
