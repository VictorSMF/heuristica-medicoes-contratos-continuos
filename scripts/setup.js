const fs = require('fs');
const path = require('path');
const readline = require('readline');

const RAIZ = path.join(__dirname, '..');
const ENV_PATH = path.join(RAIZ, '.env');

const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout
});

function question(query) {
    return new Promise(resolve => rl.question(query, resolve));
}

async function main() {
    console.log('\n=== CONFIGURADOR DE AMBIENTE DO PROJETO ===\n');

    // 1. Garante existência das pastas base
    const pastas = ['Medicoes', 'logs', 'templates', 'data'];
    pastas.forEach(p => {
        const dir = path.join(RAIZ, p);
        if (!fs.existsSync(dir)) {
            fs.mkdirSync(dir, { recursive: true });
            console.log(`[+] Pasta criada: /${p}`);
        }
    });

    console.log('\n(Pressione ENTER para aceitar o valor padrão informado entre colchetes)\n');

    // 2. Coleta de parâmetros interativos
    const urlOllama =
        (await question('URL do Ollama [http://localhost:11434/api/generate]: ')).trim() ||
        'http://localhost:11434/api/generate';
    const modeloIA = (await question('Modelo da IA [qwen2.5:7b]: ')).trim() || 'qwen2.5:7b';
    const nomePlanilha =
        (await question('Nome da planilha na pasta templates [planilha_gestao.xlsm]: ')).trim() ||
        'planilha_gestao.xlsm';
    const nomeAba =
        (await question('Nome da aba molde [Busca Automática Medições]: ')).trim() ||
        'Busca Automática Medições';

    const envContent = `# CONFIGURAÇÃO GERADA PELO SETUP
OLLAMA_URL=${urlOllama}
MODEL_NAME=${modeloIA}
IA_TIMEOUT_MS=60000

# PLANILHA MESTRE
NOME_PLANILHA=${nomePlanilha}
NOME_ABA_MOLDE=${nomeAba}

# DIRETÓRIOS PADRÃO (Deixe em branco para usar as pastas do projeto)
PASTA_MEDICOES=
PASTA_LOGS=
PASTA_TEMPLATES=
`;

    fs.writeFileSync(ENV_PATH, envContent, 'utf8');
    console.log('\n[OK] Arquivo .env gerado com sucesso!');
    console.log('[OK] Ambiente pronto para execução do projeto.\n');
    rl.close();
}

main().catch(console.error);
