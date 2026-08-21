const fs = require('fs');
const { execSync } = require('child_process');
const CONFIG = require('./config_dominio_ia');

function executarInjecao() {
    if (!fs.existsSync(CONFIG.PATHS.ARQUIVO_CSV)) {
        console.error(`[ERRO] Arquivo CSV não encontrado em: ${CONFIG.PATHS.ARQUIVO_CSV}`);
        process.exit(1);
    }

    if (!fs.existsSync(CONFIG.PATHS.CAMINHO_MACRO)) {
        console.error(`[ERRO] Planilha mestre não encontrada em: ${CONFIG.PATHS.CAMINHO_MACRO}`);
        process.exit(1);
    }

    const cmd = `cscript.exe //nologo "${CONFIG.PATHS.ARQUIVO_VBS}" "${CONFIG.PATHS.ARQUIVO_CSV}" "${CONFIG.PATHS.CAMINHO_MACRO}" "${CONFIG.PATHS.NOME_ABA_MOLDE}"`;

    try {
        console.log('[EXEC] Executando injeção VBS...');
        execSync(cmd, { stdio: 'inherit' });
        console.log('[EXEC] Injeção concluída com sucesso.');
    } catch (err) {
        console.error(`[ERRO] Falha VBS: ${err.message}`);
        process.exit(1);
    }
}

if (require.main === module) {
    executarInjecao();
}

module.exports = { executarInjecao };
