require('dotenv').config();
const path = require('path');

const RAIZ_PROJETO = path.join(__dirname, '..');

const PASTA_LOGS = process.env.PASTA_LOGS || path.join(RAIZ_PROJETO, 'logs');
const PASTA_TEMPLATES = process.env.PASTA_TEMPLATES || path.join(RAIZ_PROJETO, 'templates');
const PASTA_MEDICOES = process.env.PASTA_MEDICOES || path.join(RAIZ_PROJETO, 'Medicoes');

const NOME_PLANILHA_PADRAO = process.env.NOME_PLANILHA || 'planilha_gestao.xlsm';

module.exports = {
    PATHS: {
        RAIZ: RAIZ_PROJETO,
        PASTA_MEDICOES,
        PASTA_LOGS,
        PASTA_TEMPLATES,
        CAMINHO_MACRO:
            process.env.CAMINHO_MACRO || path.join(PASTA_TEMPLATES, NOME_PLANILHA_PADRAO),
        NOME_ABA_MOLDE: process.env.NOME_ABA_MOLDE || 'Busca Automática Medições',
        ARQUIVO_SAIDA: path.join(PASTA_LOGS, 'Dados_IA_Fallback.json'),
        ARQUIVO_PARCIAL: path.join(PASTA_LOGS, 'Dados_IA_Fallback_parcial.json'),
        ARQUIVO_CSV: path.join(PASTA_LOGS, 'Dados_IA_Fallback.csv'),
        ARQUIVO_VBS: path.join(RAIZ_PROJETO, 'scripts', 'atualizar_planilha.vbs')
    },

    IA: {
        OLLAMA_URL: process.env.OLLAMA_URL || 'http://localhost:11434/api/generate',
        MODEL_NAME: process.env.MODEL_NAME || 'qwen2.5:7b',
        TIMEOUT_MS: parseInt(process.env.IA_TIMEOUT_MS, 10) || 60000,
        TEMPERATURE: 0.0,
        TOP_P: 0.1,
        DEBUG: process.env.DEBUG_IA === '1'
    },

    LIMIARES: {
        MAX_FALHAS_CONSECUTIVAS: 20,
        COMPLETUDE: 0.5,
        SIMILARIDADE: 0.2,
        PREENCHIMENTO_MIN: 0.1
    },

    DOMINIO: {
        CHAVES_METADADOS: {
            ORIGEM_NF: 'Origem_NF',
            COMPETENCIA: 'Competencia',
            ITEM_IDENTIFICADO: 'Item_Contrato_Identificado',
            LINHA_MACRO_INDEX: 'Linha_Macro_Index',
            LINHA_ORIGEM: 'Linha_Origem'
        },
        CAMPOS_MONETARIOS: [
            'VALOR M²',
            'VALOR EMPRESA',
            'VALOR APURADO',
            'MEDIÇÃO EMPRESA',
            'MEDIÇÃO APURADA'
        ],
        PASTAS_IGNORADAS_DIRETORIO: ['NODE_MODULES', '.GIT', '.VSCODE', 'LOGS'],
        SEPARADOR_ORIGEM_NF: ' - ',
        COLUNAS_EXTERNAS: ['Origem_NF', 'Competencia', 'Item_Contrato_Identificado'],
        TERMOS_CABECALHO: ['ITEM', 'OP', 'TIPO', 'QUANTIDADE'],
        ABAS_IGNORADAS: ['BUSCA', 'GEST', 'TERMOS', 'MOLDE'],
        GERAR_PROMPT: (origem, template, loteStr) => `
Você é um extrator de dados para auditoria. Analise a linha abaixo e extraia os campos conforme as colunas do template.

ORIGEM: ${origem}

COLUNAS DO TEMPLATE:
${template.join(', ')}

LINHA DE ENTRADA:
${loteStr}

INSTRUÇÕES:
1. Retorne APENAS um array JSON com exatamente 1 objeto.
2. O objeto deve conter a chave "Linha_Origem" com o número do marcador [Linha_X].
3. Para TODAS as colunas do template, extraia o valor correspondente. Se não existir, use null.
4. A coluna "Competencia" deve ser SEMPRE null (será preenchida externamente).
5. A coluna "Origem_NF" deve ser SEMPRE null (será preenchida externamente).
6. A coluna "Item_Contrato_Identificado" deve ser SEMPRE null (será preenchida externamente).
7. Mantenha os nomes das colunas exatamente como estão no template, sem alterar acentos ou espaços.
8. Converta valores monetários para números decimais (ex: "R$ 63,00" → 63.00).
9. Converta datas para o formato "dd/mm/aaaa" se ainda não estiverem.
10. NÃO INCLUA comentários, cálculos, fórmulas ou explicações.
11. Para campos numéricos, retorne SOMENTE o número já calculated, nunca expressões como "0.8 * 1.131".
12. Se não conseguir extrair um valor, use null.

EXEMPLO CORRETO EM UM TEMPLATE ARBITRÁRIO MERAMENTE EXEMPLIFICATIVO:
[
  {
    "Linha_Origem": 5,
    "ITEM": "1",
    "OP": "PED 1180A",
    "SOLICITANTE": "PREFEITURA",
    "DATA ENTRADA": "11/03/2026",
    "QUANTIDADE": 2,
    "TIPO": "FAIXA COM INSTALAÇÃO",
    "LARGURA": 1.24,
    "ALTURA": 1.99,
    "VALOR EMPRESA": 310.92,
    "Competencia": null,
    "Origem_NF": null,
    "Item_Contrato_Identificado": null
  }
]
`
    }
};
