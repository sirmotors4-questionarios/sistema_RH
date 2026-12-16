/** Consulta exclusivamente de leitura. O fluxo deve autenticar o acesso a todas as empresas antes de executar.
 * v14: (1) devolve o escalão de cada salário (coluna «Escalão», opcional) para a conciliação por escalão na
 * Tesouraria; (2) quando há lançamentos inválidos, a mensagem de erro já diz as linhas e as colunas (o fluxo só
 * devolve «erro» e «diagnostico», e as saídas estão protegidas: a lista «irregularidades» não chegava a ninguém). */
interface SalarioRH {
    id_lancamento: string; empresa: string; codigo: string; nome: string;
    departamento: string; ano: number; mes: number; salario_liquido: number; estado: string; escalao: string;
}
interface PeriodoRH { empresa: string; ano: number; mes: number; total: number; finalizados: number; outros: number; }
interface IrregularidadeRH { linha: number; coluna: string; motivo: string; }
interface DiagnosticoRH { ids_gerados: number; salarios_zero: number; invalidos: number; validos: number; linhas: number; autorizadas: number; excluidas_empresa: number; periodo_invalido: number; finalizados: number; outros: number; sem_empresa: number; }
interface RespostaRH {
    periodos: PeriodoRH[]; diagnostico: DiagnosticoRH; irregularidades: IrregularidadeRH[];
    ok: boolean; action: string; codigo_erro: string; ano: number; mes: number; empresa: string; total_registos: number;
    total_liquido: number; salarios: SalarioRH[]; erro: string;
}
function main(workbook: ExcelScript.Workbook, action: string, ano: number, mes: number, empresa: string): RespostaRH {
    const resposta: RespostaRH = { ok: false, action, codigo_erro: "", ano, mes, empresa, total_registos: 0, total_liquido: 0, salarios: [], periodos: [], irregularidades: [], diagnostico: { ids_gerados: 0, salarios_zero: 0, invalidos: 0, validos: 0, linhas: 0, autorizadas: 0, excluidas_empresa: 0, periodo_invalido: 0, finalizados: 0, outros: 0, sem_empresa: 0 }, erro: "" };
    const meses = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
    const txt = (v: string | number | boolean): string => String(v ?? "").trim();
    const chave = (v: string | number | boolean): string => txt(v).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/\s+/g, " ");
    const falhar = (codigo: string, mensagem: string): RespostaRH => { resposta.codigo_erro = codigo; resposta.erro = mensagem; return resposta; };
    const catalogo = action === "catalogo_salarios";
    const teste = action === "testar_ligacao";
    if (!catalogo && !teste && action !== "conciliacao_salarios") return falhar("RH_ACCAO_INVALIDA", "Acção desconhecida.");
    if (catalogo || teste) { resposta.empresa = ""; }
    else {
        if (!Number.isInteger(ano) || ano < 2000 || ano > 2099 || !Number.isInteger(mes) || mes < 1 || mes > 12 || !txt(empresa)) return falhar("RH_PERIODO_INVALIDO", "Indique empresa, ano e mês válidos.");
    }
    const tabela = workbook.getTable("tbl_lançamento");
    if (!tabela) return falhar("RH_TABELA_AUSENTE", "Tabela tbl_lançamento não encontrada.");
    const h = tabela.getHeaderRowRange().getValues()[0].map(chave);
    const nomes = ["ID_Lancamento", "Empresa", "Codigo", "Nome", "Departamento", "Ano", "Mês", "Salario Liquido", "Estado do Lançamento"];
    const idx = nomes.map(n => h.indexOf(chave(n)));
    if (idx.some(i => i < 0)) return falhar("RH_COLUNAS_AUSENTES", "Colunas em falta: " + nomes.filter((n, i) => idx[i] < 0).join(", "));
    if (teste) { resposta.ok = true; return resposta; }
    const [id, emp, cod, nome, dep, a, m, liq, est] = idx;
    const esc = h.indexOf(chave("Escalão")); // opcional: sem a coluna, o escalão vem vazio
    if (tabela.getRowCount() === 0) { resposta.ok = true; return resposta; }
    // Uma leitura em bloco; nunca consultar células dentro do ciclo.
    const linhas = tabela.getRangeBetweenHeaderAndTotal().getValues();
    const mesNumero = (v: string | number | boolean): number => {
        const t = chave(v);
        if (/^\d{1,2}$/.test(t)) return Number(t);
        const nomesMes = meses.map(chave);
        const i = nomesMes.indexOf(t);
        if (i >= 0) return i + 1;
        const abrev = t.replace(/\.$/, "");
        return abrev.length === 3 ? nomesMes.findIndex(x => x.slice(0, 3) === abrev) + 1 : 0;
    };
    resposta.diagnostico.linhas = linhas.filter(l => l.some(v => txt(v) !== "")).length;
    if (catalogo) {
        const periodos = new Map<string, PeriodoRH>();
        for (const l of linhas) {
            const e = txt(l[emp]), y = Number(txt(l[a])), n = mesNumero(l[m]);
            if (!e) { resposta.diagnostico.sem_empresa++; continue; }
            resposta.diagnostico.autorizadas++;
            if (!Number.isInteger(y) || y < 2000 || y > 2099 || n < 1 || n > 12) { resposta.diagnostico.periodo_invalido++; continue; }
            const k = JSON.stringify([chave(e), y, n]);
            let p = periodos.get(k);
            if (!p) { p = { empresa: e, ano: y, mes: n, total: 0, finalizados: 0, outros: 0 }; periodos.set(k, p); }
            p.total++;
            if (chave(l[est]) === "finalizado") { p.finalizados++; resposta.diagnostico.finalizados++; }
            else { p.outros++; resposta.diagnostico.outros++; }
        }
        resposta.periodos = Array.from(periodos.values()).sort((x, y) => x.empresa.localeCompare(y.empresa) || y.ano - x.ano || y.mes - x.mes);
        resposta.ok = true; return resposta;
    }
    // Preservar IDs originais; chave histórica determinística apenas quando o ID está vazio.
    const normalCodigo = (v: string | number | boolean): string => {
        const c = txt(v); return /^\d+$/.test(c) ? c.padStart(4, "0") : c;
    };
    const chaveHistorica = (e: string, y: number, n: number, c: string): string =>
        "RH|" + encodeURIComponent(chave(e).toUpperCase()) + "|" + y + "|" + String(n).padStart(2, "0") + "|" + encodeURIComponent(c);
    const idsOriginais = new Map<string, number>();
    const chavesPeriodo = new Map<string, number>();
    for (const l of linhas) {
        if (chave(l[est]) !== "finalizado") continue;
        const i = txt(l[id]); if (i) idsOriginais.set(i, (idsOriginais.get(i) || 0) + 1);
        const c = normalCodigo(l[cod]), e = txt(l[emp]), y = Number(txt(l[a])), n = mesNumero(l[m]);
        if (c && e && Number.isInteger(y) && n >= 1 && n <= 12) {
            const k = chaveHistorica(e, y, n, c); chavesPeriodo.set(k, (chavesPeriodo.get(k) || 0) + 1);
        }
    }
    const vistos = new Set<string>();
    const salarios: SalarioRH[] = [];
    let totalCentimos = 0;
    const primeiraLinha = tabela.getRangeBetweenHeaderAndTotal().getRowIndex() + 1;
    for (let j = 0; j < linhas.length; j++) {
        const l = linhas[j];
        if (!l.some(v => txt(v) !== "")) continue;
        if (!txt(l[emp])) { resposta.diagnostico.sem_empresa++; continue; }
        if (chave(l[emp]) !== chave(empresa)) { resposta.diagnostico.excluidas_empresa++; continue; }
        resposta.diagnostico.autorizadas++;
        const y = Number(txt(l[a])), n = mesNumero(l[m]);
        if (!Number.isInteger(y) || y < 2000 || y > 2099 || n < 1 || n > 12) { resposta.diagnostico.periodo_invalido++; continue; }
        if (y !== ano || n !== mes) continue;
        if (chave(l[est]) !== "finalizado") { resposta.diagnostico.outros++; continue; }
        resposta.diagnostico.finalizados++;
        const original = txt(l[id]), codigo = normalCodigo(l[cod]);
        const historica = codigo ? chaveHistorica(txt(l[emp]), ano, mes, codigo) : "";
        const identificador = original || historica;
        const v = l[liq], bruto = txt(v);
        const valor = typeof v === "number" ? v : (typeof v === "string" && /^[+-]?\d+(?:[.,]\d{1,2})?$/.test(bruto) ? Number(bruto.replace(",", ".")) : NaN);
        let invalido = false;
        const problema = (coluna: string, motivo: string): void => {
            invalido = true; resposta.irregularidades.push({ linha: primeiraLinha + j, coluna, motivo });
        };
        if (!codigo) problema("Codigo", "Código do colaborador ausente.");
        if (!identificador) problema("ID_Lancamento", "ID ausente e chave histórica impossível.");
        if (original && (idsOriginais.get(original) || 0) > 1) problema("ID_Lancamento", "ID original duplicado em lançamentos finalizados.");
        if (!original && historica && idsOriginais.has(historica)) problema("ID_Lancamento", "Chave histórica coincide com um ID original.");
        if (historica && (chavesPeriodo.get(historica) || 0) > 1) problema("Codigo", "Combinação empresa/código/ano/mês duplicada.");
        if (identificador && vistos.has(identificador)) problema("ID_Lancamento", "Identificador repetido no período.");
        if (!Number.isFinite(valor) || valor < 0 || !Number.isSafeInteger(Math.round(valor * 100))) problema("Salario Liquido", "Valor salarial inválido, negativo ou fora dos limites.");
        if (invalido) { resposta.diagnostico.invalidos++; continue; }
        vistos.add(identificador);
        const centimos = Math.round(valor * 100);
        if (centimos === 0) { resposta.diagnostico.salarios_zero++; continue; }
        if (!original) resposta.diagnostico.ids_gerados++;
        resposta.diagnostico.validos++;
        totalCentimos += centimos;
        if (!Number.isSafeInteger(totalCentimos)) return falhar("RH_TOTAL_INVALIDO", "Total salarial fora dos limites numéricos.");
        salarios.push({ id_lancamento: identificador, empresa: txt(empresa), codigo, nome: txt(l[nome]), departamento: txt(l[dep]), ano, mes, salario_liquido: centimos / 100, estado: "Finalizado", escalao: esc >= 0 ? txt(l[esc]) : "" });
    }
    if (resposta.diagnostico.invalidos > 0) {
        // Resumo curto (a Tesouraria mostra até 200 caracteres): linha do Excel, coluna e motivo abreviado
        const curto: { [m: string]: string } = {
            "Código do colaborador ausente.": "sem código", "ID ausente e chave histórica impossível.": "sem ID",
            "ID original duplicado em lançamentos finalizados.": "ID duplicado", "Chave histórica coincide com um ID original.": "ID em conflito",
            "Combinação empresa/código/ano/mês duplicada.": "código repetido no mês", "Identificador repetido no período.": "ID repetido",
            "Valor salarial inválido, negativo ou fora dos limites.": "valor inválido" };
        const lista = resposta.irregularidades.map(x => "L" + x.linha + " " + x.coluna + ": " + (curto[x.motivo] || x.motivo));
        const n = resposta.diagnostico.invalidos;
        return falhar("RH_LANCAMENTO_INVALIDO", n + " lançamento(s) inválido(s): " + lista.slice(0, 4).join("; ") + (lista.length > 4 ? "; +" + (lista.length - 4) : "") + ".");
    }
    resposta.ok = true; resposta.salarios = salarios; resposta.total_registos = salarios.length; resposta.total_liquido = totalCentimos / 100;
    return resposta;
}
