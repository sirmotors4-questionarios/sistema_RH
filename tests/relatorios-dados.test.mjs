
import {relatorioMovimentacao as _rm} from '../relatorios-dados.js';
import _t3 from 'node:test';
import _a3 from 'node:assert/strict';
_t3('transferência entre empresas não conta como admissão nem saída no grupo', () => {
  const f = [
    {Empresa: 'SIR', Codigo: '0040', Nome: 'P', Estado: 'Inactivo', 'Data Admissao': 40000, 'Data de Saída': 46344, Motivo: 'Transferência para METROBUS | 0300'},
    {Empresa: 'METROBUS', Codigo: '0300', Nome: 'P', Estado: 'Activo', 'Data Admissao': 40000, 'Data Entrada Empresa': 46345, 'Empresa Anterior': 'SIR', 'Codigo Anterior': '0040'},
    {Empresa: 'SIR', Codigo: '0050', Nome: 'Q', Estado: 'Inactivo', 'Data Admissao': 40000, 'Data de Saída': 46300, Motivo: 'Demissão'},
    {Empresa: 'SIR', Codigo: '0060', Nome: 'R', Estado: 'Activo', 'Data Admissao': 46300}];
  const r = _rm({funcionarios: f, ano: 2026, hoje: new Date('2026-11-30')});
  const k = Object.fromEntries(r.kpis.map(x => [x.rotulo, x.valor]));
  _a3.equal(k['Admissões'], '1'); _a3.equal(k['Saídas'], '1'); _a3.equal(k['Transferências no grupo'], '1');
  _a3.ok(r.secoes.some(s => /Transferências/.test(s.titulo) && s.tabela?.linhas.length === 1));
});
