const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const CONFIG = require('./config_dominio_ia');
const { executarInjecao } = require('./injetar');

// UTILITÁRIOS E FORMATAÇÃO
function formatarDuracao(ms) {
    const seg = Math.floor(ms / 1000);
    return `${Math.floor(seg / 60)}m ${seg % 60}s (${ms}ms)`;
}

function formatarValoresMonetarios(obj) {
    for (const col of CONFIG.DOMINIO.CAMPOS_MONETARIOS) {
        if (obj[col] !== null && obj[col] !== undefined && String(obj[col]).trim() !== '') {
            let valStr = String(obj[col]).replace('R$', '').trim().replace(',', '.');
            let num = parseFloat(valStr);
            if (!isNaN(num)) {
                obj[col] = num.toFixed(2).replace('.', ',');
            }
        }
    }
    return obj;
}

function sanitizarJson(texto) {
    const linhas = texto.split(/\r?\n/);
    const linhasLimpa = linhas
        .map(linha => {
            let dentroDeString = false;
            let novo = '';
            for (let i = 0; i < linha.length; i++) {
                const char = linha[i];
                if (char === '"') {
                    dentroDeString = !dentroDeString;
                    novo += char;
                } else if (
                    !dentroDeString &&
                    (char === '#' || (char === '/' && linha[i + 1] === '/'))
                ) {
                    break;
                } else {
                    novo += char;
                }
            }
            return novo;
        })
        .join('\n');

    const regexOperacao = /(-?\d+(?:\.\d+)?)\s*([*/+\-])\s*(-?\d+(?:\.\d+)?)/g;
    return linhasLimpa.replace(regexOperacao, 'null');
}

function extrairArrayJson(texto) {
    if (!texto) return null;
    let t = texto.trim();
    if (t.startsWith('```json')) t = t.slice(7);
    else if (t.startsWith('```')) t = t.slice(3);
    if (t.endsWith('```')) t = t.slice(0, -3);
    t = sanitizarJson(t.trim());

    try {
        const obj = JSON.parse(t);
        if (Array.isArray(obj)) return obj;
        if (obj && typeof obj === 'object') {
            for (const key of Object.keys(obj)) {
                if (Array.isArray(obj[key])) return obj[key];
            }
            return [obj];
        }
    } catch {
        const inicio = t.indexOf('[');
        const fim = t.lastIndexOf(']');
        if (inicio !== -1 && fim > inicio) {
            try {
                const obj = JSON.parse(t.slice(inicio, fim + 1));
                if (Array.isArray(obj)) return obj;
                if (obj && typeof obj === 'object') {
                    for (const key of Object.keys(obj)) {
                        if (Array.isArray(obj[key])) return obj[key];
                    }
                    return [obj];
                }
            } catch {}
        }
    }
    return null;
}

// LEITURA E MAPEAMENTO
function getColunasTemplate(filePath, sheetName) {
    if (!fs.existsSync(filePath)) throw new Error(`Arquivo macro não encontrado: ${filePath}`);
    const wb = XLSX.readFile(filePath, { cellFormula: false, cellHTML: false });
    const ws = wb.Sheets[sheetName];
    if (!ws) throw new Error(`Aba "${sheetName}" não encontrada`);
    const data = XLSX.utils.sheet_to_json(ws, { header: 1 });
    if (!data.length) throw new Error(`Aba vazia`);

    const colunas = data[0]
        .map(c => (c !== null && c !== undefined ? String(c).trim() : ''))
        .filter(c => c !== '' && !c.startsWith('__EMPTY') && !c.includes('_MapDuplicado'));

    console.log(`[TEMPLATE] ${colunas.length} colunas carregadas: ${colunas.join(', ')}\n`);
    return colunas;
}

function lerDadosMacro(filePath, sheetName) {
    if (!fs.existsSync(filePath)) throw new Error(`Arquivo macro não encontrado: ${filePath}`);
    const wb = XLSX.readFile(filePath, { cellFormula: false, cellHTML: false });
    const ws = wb.Sheets[sheetName];
    if (!ws) throw new Error(`Aba "${sheetName}" não encontrada`);
    return XLSX.utils.sheet_to_json(ws, { raw: false, dateFormat: 'dd/mm/yyyy' });
}

function mapearArquivosExcel(dirBase, mapa = new Map()) {
    if (!fs.existsSync(dirBase)) return mapa;
    for (const item of fs.readdirSync(dirBase)) {
        const full = path.join(dirBase, item);
        const stat = fs.statSync(full);
        if (stat.isDirectory()) {
            if (!CONFIG.DOMINIO.PASTAS_IGNORADAS_DIRETORIO.includes(item.toUpperCase())) {
                mapearArquivosExcel(full, mapa);
            }
        } else {
            const up = item.toUpperCase();
            if ((up.endsWith('.XLSX') || up.endsWith('.XLS')) && !item.startsWith('~$')) {
                mapa.set(item.toLowerCase(), full);
            }
        }
    }
    return mapa;
}

function extrairLinhasBrutas(filePath, sheetName) {
    const wb = XLSX.readFile(filePath, {
        type: 'string',
        cellDates: true,
        raw: false,
        dateFormat: 'dd/mm/yyyy'
    });
    const ws = wb.Sheets[sheetName];
    if (!ws) return [];

    const data = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, dateFormat: 'dd/mm/yyyy' });
    const linhas = [];
    let primeira = true;

    for (let i = 0; i < data.length; i++) {
        const row = data[i];
        if (!row || row.length === 0) continue;
        const valores = row
            .map(v => (v !== null && v !== undefined ? String(v).trim() : ''))
            .filter(v => v !== '');
        if (valores.length === 0) continue;

        if (primeira && i === 0) {
            const upper = valores.join(' ').toUpperCase();
            if (CONFIG.DOMINIO.TERMOS_CABECALHO.some(t => upper.includes(t))) {
                primeira = false;
                continue;
            }
        }

        const conteudo = valores
            .join(' | ')
            .replace(/"/g, "'")
            .replace(/(\r\n|\n|\r)/gm, ' ');
        linhas.push({ numeroLinha: i + 1, conteudo, aba: sheetName });
    }
    return linhas;
}

function carregarTodasAbas(caminhoArquivo) {
    const wb = XLSX.readFile(caminhoArquivo, { bookSheets: true, type: 'string' });
    const linhasPorAba = {};
    for (const sheet of wb.SheetNames) {
        if (CONFIG.DOMINIO.ABAS_IGNORADAS.some(x => sheet.toUpperCase().includes(x))) continue;
        linhasPorAba[sheet] = extrairLinhasBrutas(caminhoArquivo, sheet);
    }
    return linhasPorAba;
}

// MATCHING E BUSCA
function similaridadeTokens(a, b) {
    const tokensA = new Set(
        a
            .toLowerCase()
            .split(/[\s|]+/)
            .filter(t => t.length > 0)
    );
    const tokensB = new Set(
        b
            .toLowerCase()
            .split(/[\s|]+/)
            .filter(t => t.length > 0)
    );
    if (tokensA.size === 0 || tokensB.size === 0) return 0;
    const intersecao = [...tokensA].filter(t => tokensB.has(t)).length;
    return intersecao / (tokensA.size + tokensB.size - intersecao);
}

function localizarLinhaBruta(macroRow, linhasPorAba) {
    const campos = Object.entries(macroRow)
        .filter(
            ([campo, val]) =>
                !CONFIG.DOMINIO.COLUNAS_EXTERNAS.includes(campo) &&
                val !== null &&
                val !== undefined &&
                String(val).trim() !== ''
        )
        .map(([campo, val]) => ({ nome: campo, valor: String(val).trim() }));

    if (campos.length === 0) return null;

    const candidatosPorCampo = {};
    for (const { nome, valor } of campos) {
        const valorNorm = valor.toUpperCase();
        for (const aba of Object.keys(linhasPorAba)) {
            for (const raw of linhasPorAba[aba]) {
                if (raw.conteudo.toUpperCase().includes(valorNorm)) {
                    if (!candidatosPorCampo[nome]) candidatosPorCampo[nome] = [];
                    candidatosPorCampo[nome].push(raw);
                }
            }
        }
    }

    for (const nome of Object.keys(candidatosPorCampo)) {
        if (candidatosPorCampo[nome].length === 1) return candidatosPorCampo[nome][0];
    }

    const todosCandidatos = Object.values(candidatosPorCampo).flat();
    if (todosCandidatos.length > 0) {
        let melhorCandidato = null;
        let melhorPontuacao = -1;
        for (const raw of todosCandidatos) {
            let pontuacao = campos.reduce(
                (acc, c) =>
                    acc + (raw.conteudo.toUpperCase().includes(c.valor.toUpperCase()) ? 1 : 0),
                0
            );
            if (pontuacao > melhorPontuacao) {
                melhorPontuacao = pontuacao;
                melhorCandidato = raw;
            }
        }
        if (melhorCandidato) return melhorCandidato;
    }

    const alvo = campos.map(c => c.valor).join(' | ');
    let melhorSimilaridade = null;
    for (const aba of Object.keys(linhasPorAba)) {
        for (const raw of linhasPorAba[aba]) {
            const score = similaridadeTokens(alvo, raw.conteudo);
            if (!melhorSimilaridade || score > melhorSimilaridade.score) {
                melhorSimilaridade = { raw, score };
            }
        }
    }
    if (melhorSimilaridade && melhorSimilaridade.score >= CONFIG.LIMIARES.SIMILARIDADE) {
        return melhorSimilaridade.raw;
    }

    return null;
}

function limparCamposIncorretos(obj, template, macroRow) {
    const cleaned = { ...obj };
    const chaveItem = CONFIG.DOMINIO.CHAVES_METADADOS.ITEM_IDENTIFICADO;

    for (const col of template) {
        const val = cleaned[col];
        if (typeof val === 'string' && (val.toLowerCase() === 'null' || val.includes('null/'))) {
            cleaned[col] = null;
        }
        if (col === chaveItem) {
            const valorMacro = macroRow?.[col];
            if (
                valorMacro === null ||
                valorMacro === undefined ||
                String(valorMacro).trim() === '' ||
                String(valorMacro).trim() === '0'
            ) {
                cleaned[col] = null;
            }
        }
    }
    return cleaned;
}

// EXECUÇÃO IA (OLLAMA)
async function processarLinha(linhaDados, origem, template, indice, total, macroRow) {
    const loteStr = `[Linha_${linhaDados.numeroLinha}] ${linhaDados.conteudo}`;
    const prompt = CONFIG.DOMINIO.GERAR_PROMPT(origem, template, loteStr);

    const payload = {
        model: CONFIG.IA.MODEL_NAME,
        prompt,
        stream: false,
        options: { temperature: CONFIG.IA.TEMPERATURE, top_p: CONFIG.IA.TOP_P }
    };

    for (let tentativa = 1; tentativa <= 3; tentativa++) {
        try {
            const resp = await fetch(CONFIG.IA.OLLAMA_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload),
                signal: AbortSignal.timeout(CONFIG.IA.TIMEOUT_MS)
            });

            if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
            const data = await resp.json();
            const array = extrairArrayJson(data.response || '');

            if (!array || array.length === 0)
                throw new Error('Falha ao extrair array JSON do modelo');

            let obj = limparCamposIncorretos(array[0] || {}, template, macroRow);

            const saida = {};
            for (const col of template) saida[col] = obj[col] !== undefined ? obj[col] : null;
            saida[CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_ORIGEM] = linhaDados.numeroLinha;
            return saida;
        } catch (e) {
            console.error(`   └─ [AVISO IA] Tentativa ${tentativa}/3 falhou: ${e.message}`);
            if (tentativa === 3) {
                const saida = {
                    [CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_ORIGEM]: linhaDados.numeroLinha
                };
                for (const col of template) saida[col] = null;
                return saida;
            }
            await new Promise(r => setTimeout(r, 2000 * tentativa));
        }
    }
}

function detectarLinhasProblematicas(linhas, template) {
    const camposRelevantes = template.filter(col => !CONFIG.DOMINIO.COLUNAS_EXTERNAS.includes(col));
    const totalCampos = camposRelevantes.length;

    function completude(linha) {
        const preenchidos = camposRelevantes.filter(col => {
            const valor = linha[col];
            return valor !== null && valor !== undefined && String(valor).trim() !== '';
        }).length;
        return preenchidos / totalCampos;
    }

    const completudes = linhas.map(completude).sort((a, b) => a - b);
    const mediana = completudes[Math.floor(completudes.length / 2)] || 0;
    const limiarEfetivo = Math.max(CONFIG.LIMIARES.COMPLETUDE, mediana - 0.3);

    return linhas.filter(linha => {
        const itemContrato = linha[CONFIG.DOMINIO.CHAVES_METADADOS.ITEM_IDENTIFICADO];
        const itemZero =
            itemContrato === null ||
            itemContrato === undefined ||
            String(itemContrato).trim() === '' ||
            String(itemContrato).trim() === '0';
        return itemZero || completude(linha) < limiarEfetivo;
    });
}

// PERSISTÊNCIA
function salvarJSONParcial(resultados, template, caminhoParcial) {
    if (!resultados.length) return;
    const dados = resultados.map(r => {
        const obj = {};
        for (const col of template) obj[col] = r[col] !== undefined ? r[col] : null;
        obj[CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_ORIGEM] =
            r[CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_ORIGEM];
        obj[CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_MACRO_INDEX] =
            r[CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_MACRO_INDEX];
        return obj;
    });
    try {
        fs.writeFileSync(caminhoParcial, JSON.stringify(dados, null, 2), 'utf8');
        console.log(
            `[PARCIAL] Progresso salvo (${resultados.length} itens) em: ${path.basename(caminhoParcial)}`
        );
    } catch (err) {
        console.error(`[ERRO LOG] Falha ao salvar parcial: ${err.message}`);
    }
}

function salvarJSON(caminho, dados) {
    try {
        fs.writeFileSync(caminho, JSON.stringify(dados, null, 2), 'utf8');
        return caminho;
    } catch (err) {
        if (err.code === 'EBUSY' || err.code === 'EPERM') {
            const ts = new Date().toISOString().replace(/[:.]/g, '-');
            const novo = caminho.replace('.json', `_${ts}.json`);
            fs.writeFileSync(novo, JSON.stringify(dados, null, 2), 'utf8');
            return novo;
        }
        throw err;
    }
}

function gerarCSV(resultados, template, caminhoCSV) {
    const colunasParaCSV = [
        CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_MACRO_INDEX,
        ...template.filter(col => !CONFIG.DOMINIO.COLUNAS_EXTERNAS.includes(col))
    ];
    const csvRows = [colunasParaCSV.join(',')];
    for (const res of resultados) {
        const values = colunasParaCSV.map(col => {
            const val = res[col];
            if (val === null || val === undefined || val === '') return '';
            return `"${String(val).replace(/"/g, '""')}"`;
        });
        csvRows.push(values.join(','));
    }
    fs.writeFileSync(caminhoCSV, '\uFEFF' + csvRows.join('\n'), 'utf8');
    console.log(`[CSV] Arquivo gerado em: ${caminhoCSV}`);
}

// MAIN
async function main() {
    const inicio = Date.now();
    console.log(`--- Início do Fallback IA (${CONFIG.IA.MODEL_NAME}) ---`);

    const pastaLogs = path.dirname(CONFIG.PATHS.ARQUIVO_SAIDA);
    if (!fs.existsSync(pastaLogs)) fs.mkdirSync(pastaLogs, { recursive: true });

    const template = getColunasTemplate(CONFIG.PATHS.CAMINHO_MACRO, CONFIG.PATHS.NOME_ABA_MOLDE);
    const dadosMacro = lerDadosMacro(CONFIG.PATHS.CAMINHO_MACRO, CONFIG.PATHS.NOME_ABA_MOLDE);
    const mapaArquivos = mapearArquivosExcel(CONFIG.PATHS.PASTA_MEDICOES);

    const problematicas = detectarLinhasProblematicas(dadosMacro, template);
    console.log(
        `[DADOS] ${dadosMacro.length} linhas lidas | ${problematicas.length} problemáticas.`
    );

    if (problematicas.length === 0) return;

    const cacheLinhasBrutas = new Map();
    const resultados = [];
    let falhasConsecutivas = 0;

    const salvarAntesDeSair = () => {
        if (resultados.length > 0) {
            console.log('\n[SISTEMA] Interrupção ou falha detectada. Salvando estado atual...');
            salvarJSONParcial(resultados, template, CONFIG.PATHS.ARQUIVO_PARCIAL);
        }
    };

    process.on('SIGINT', () => {
        salvarAntesDeSair();
        process.exit(0);
    });

    process.on('uncaughtException', err => {
        console.error(`[CRASH] Erro não tratado: ${err.message}`);
        salvarAntesDeSair();
        process.exit(1);
    });

    try {
        for (let idx = 0; idx < problematicas.length; idx++) {
            const linhaMacro = problematicas[idx];
            const macroIndex = dadosMacro.indexOf(linhaMacro);
            const origem = linhaMacro[CONFIG.DOMINIO.CHAVES_METADADOS.ORIGEM_NF];

            if (!origem) {
                console.log(
                    `[ALERTA] Linha Macro ${macroIndex + 2}: Sem '${CONFIG.DOMINIO.CHAVES_METADADOS.ORIGEM_NF}'. Pulando.`
                );
                continue;
            }

            const separatorIndex = origem.lastIndexOf(CONFIG.DOMINIO.SEPARADOR_ORIGEM_NF);
            if (separatorIndex === -1) {
                console.log(
                    `[ALERTA] Linha Macro ${macroIndex + 2}: Formato '${CONFIG.DOMINIO.CHAVES_METADADOS.ORIGEM_NF}' inválido ("${origem}"). Pulando.`
                );
                continue;
            }

            const nomeArquivo = origem.substring(0, separatorIndex);
            const caminhoArquivo = mapaArquivos.get(nomeArquivo.toLowerCase());

            if (!caminhoArquivo) {
                console.log(`[ALERTA] Arquivo não encontrado no diretório: "${nomeArquivo}"`);
                continue;
            }

            if (!cacheLinhasBrutas.has(caminhoArquivo)) {
                try {
                    cacheLinhasBrutas.set(caminhoArquivo, carregarTodasAbas(caminhoArquivo));
                } catch {
                    cacheLinhasBrutas.set(caminhoArquivo, {});
                }
            }

            const rawLinha = localizarLinhaBruta(linhaMacro, cacheLinhasBrutas.get(caminhoArquivo));
            if (!rawLinha) {
                console.log(
                    `[ALERTA] Linha correspondente não encontrada no relatório bruto: "${nomeArquivo}"`
                );
                continue;
            }

            console.log(
                `\n[PROCESSANDO] Linha ${idx + 1}/${problematicas.length} (Linha Excel: ${macroIndex + 2})`
            );
            console.log(
                ` ├─ Origem: ${nomeArquivo} (Aba: "${rawLinha.aba}", Linha Bruta: ${rawLinha.numeroLinha})`
            );

            const res = await processarLinha(
                rawLinha,
                origem,
                template,
                idx + 1,
                problematicas.length,
                linhaMacro
            );

            formatarValoresMonetarios(res);

            const chaveOrigem = CONFIG.DOMINIO.CHAVES_METADADOS.ORIGEM_NF;
            const chaveComp = CONFIG.DOMINIO.CHAVES_METADADOS.COMPETENCIA;
            const chaveItem = CONFIG.DOMINIO.CHAVES_METADADOS.ITEM_IDENTIFICADO;

            if (template.includes(chaveOrigem)) res[chaveOrigem] = origem;
            if (template.includes(chaveComp)) res[chaveComp] = linhaMacro[chaveComp] ?? null;
            if (template.includes(chaveItem)) res[chaveItem] = null;

            res[CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_MACRO_INDEX] = macroIndex;
            res[CONFIG.DOMINIO.CHAVES_METADADOS.LINHA_ORIGEM] = rawLinha.numeroLinha;
            resultados.push(res);

            const camposRelevantes = template.filter(
                col => !CONFIG.DOMINIO.COLUNAS_EXTERNAS.includes(col)
            );
            const preenchidos = camposRelevantes.filter(
                col => res[col] !== null && res[col] !== undefined && String(res[col]).trim() !== ''
            ).length;

            console.log(
                ` └─ [OK] Finalizado. Preenchimento: ${preenchidos}/${camposRelevantes.length} campos.`
            );

            if (preenchidos / camposRelevantes.length < CONFIG.LIMIARES.PREENCHIMENTO_MIN) {
                camposRelevantes.forEach(col => (res[col] = null));
            }

            const isFalha = camposRelevantes.every(col => !res[col]);
            falhasConsecutivas = isFalha ? falhasConsecutivas + 1 : 0;

            salvarJSONParcial(resultados, template, CONFIG.PATHS.ARQUIVO_PARCIAL);

            if (falhasConsecutivas >= CONFIG.LIMIARES.MAX_FALHAS_CONSECUTIVAS) {
                console.log(
                    `[LIMITE] ${falhasConsecutivas} falhas consecutivas atingidas. Interrompendo fallback.`
                );
                break;
            }
        }
    } finally {
        if (resultados.length > 0) {
            salvarJSON(CONFIG.PATHS.ARQUIVO_SAIDA, resultados);
            gerarCSV(resultados, template, CONFIG.PATHS.ARQUIVO_CSV);
            executarInjecao();
        }
        console.log(`\n[DURAÇÃO] ${formatarDuracao(Date.now() - inicio)}`);
    }
}

main().catch(console.error);
