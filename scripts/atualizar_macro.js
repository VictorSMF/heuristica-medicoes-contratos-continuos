const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

// CARREGA MANIFESTO DE CONFIGURAÇÕES E DOMÍNIO
const CONFIG = require('./config_dominio_ia');

function construirTemplateVBS(caminhoCSV, caminhoMacro, abaMolde) {
    return `Option Explicit
Dim objExcel, objWorkbook, objSheet, objCSV, objSheetCSV
Dim fso, caminhoCSV, caminhoMacro, linhaMacroIndex, ultimaLinhaCSV, ultimaColCSV
Dim headerMap, i, j, colMacro, nomeColuna, valorCelula, atualizadas
Dim linhaPlanilha, rngUsado, ultimaColMacro

Set fso = CreateObject("Scripting.FileSystemObject")
caminhoCSV = "${caminhoCSV}"
caminhoMacro = "${caminhoMacro}"

If Not fso.FileExists(caminhoCSV) Then
    WScript.Echo "CSV nao encontrado em: " & caminhoCSV
    WScript.Quit 1
End If

If Not fso.FileExists(caminhoMacro) Then
    WScript.Echo "Macro nao encontrada em: " & caminhoMacro
    WScript.Quit 1
End If

Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = False
objExcel.DisplayAlerts = False

Set objWorkbook = objExcel.Workbooks.Open(caminhoMacro)
Set objSheet = objWorkbook.Sheets("${abaMolde}")

Set objCSV = objExcel.Workbooks.Open(caminhoCSV, 0, 1)
Set objSheetCSV = objCSV.Sheets(1)

' Determinar ultima coluna da macro usando UsedRange
Set rngUsado = objSheet.UsedRange
ultimaColMacro = rngUsado.Column + rngUsado.Columns.Count - 1

' Mapear nomes das colunas
Set headerMap = CreateObject("Scripting.Dictionary")
For j = 1 To ultimaColMacro
    If Not IsEmpty(objSheet.Cells(1, j).Value) Then
        headerMap(objSheet.Cells(1, j).Value) = j
    End If
Next

' Determinar limites do CSV
ultimaLinhaCSV = objSheetCSV.Cells(objSheetCSV.Rows.Count, 1).End(-4162).Row ' xlUp
ultimaColCSV = objSheetCSV.Cells(1, objSheetCSV.Columns.Count).End(-4159).Column ' xlToLeft

atualizadas = 0
For i = 2 To ultimaLinhaCSV
    linhaMacroIndex = objSheetCSV.Cells(i, 1).Value
    If IsNumeric(linhaMacroIndex) Then
        linhaMacroIndex = CLng(linhaMacroIndex)
        linhaPlanilha = linhaMacroIndex + 2
        For j = 2 To ultimaColCSV
            nomeColuna = objSheetCSV.Cells(1, j).Value
            If headerMap.Exists(nomeColuna) Then
                colMacro = headerMap(nomeColuna)
                If IsEmpty(objSheet.Cells(linhaPlanilha, colMacro).Value) Or Trim(objSheet.Cells(linhaPlanilha, colMacro).Value) = "" Then
                    valorCelula = objSheetCSV.Cells(i, j).Value
                    If Not IsEmpty(valorCelula) And Trim(valorCelula) <> "" Then
                        objSheet.Cells(linhaPlanilha, colMacro).Value = valorCelula
                        atualizadas = atualizadas + 1
                    End If
                End If
            End If
        Next
    End If
Next

objWorkbook.Save
objWorkbook.Close
objCSV.Close
objExcel.Quit

WScript.Echo "Atualizacao concluida. Celulas preenchidas: " & atualizadas
`;
}

function gerarVBS() {
    const { ARQUIVO_CSV, CAMINHO_MACRO, NOME_ABA_MOLDE, ARQUIVO_VBS } = CONFIG.PATHS;

    if (!fs.existsSync(ARQUIVO_CSV)) {
        console.error(`[ERRO] CSV não encontrado em: ${ARQUIVO_CSV}`);
        console.error('[ERRO] Execute o ia_fallback.js primeiro para gerar o arquivo.');
        process.exit(1);
    }

    if (!fs.existsSync(CAMINHO_MACRO)) {
        console.error(`[ERRO] Planilha Macro não encontrada em: ${CAMINHO_MACRO}`);
        process.exit(1);
    }

    // Garante que o diretório de scripts existe
    const pastaScripts = path.dirname(ARQUIVO_VBS);
    if (!fs.existsSync(pastaScripts)) {
        fs.mkdirSync(pastaScripts, { recursive: true });
    }

    const vbsContent = construirTemplateVBS(ARQUIVO_CSV, CAMINHO_MACRO, NOME_ABA_MOLDE);

    // Grava em UTF-16 LE com BOM (necessário para suportar caracteres acentuados no cscript)
    const buffer = Buffer.from('\uFEFF' + vbsContent, 'utf16le');
    fs.writeFileSync(ARQUIVO_VBS, buffer);
    console.log(`[VBS] Script gerado com sucesso em: ${ARQUIVO_VBS}`);
}

function executarVBS() {
    const { ARQUIVO_VBS } = CONFIG.PATHS;
    try {
        console.log('[EXEC] Executando atualização via VBScript no Excel...');
        execSync(`cscript.exe //nologo "${ARQUIVO_VBS}"`, { stdio: 'inherit' });
        console.log('[EXEC] Atualização concluída com sucesso.');
    } catch (err) {
        console.error(`[ERRO] Falha ao executar VBS: ${err.message}`);
    }
}

function main() {
    console.log('----------------------------------------------------------------------');
    console.log('--- Atualização da Planilha Macro via CSV ---');
    console.log('----------------------------------------------------------------------\n');

    gerarVBS();
    executarVBS();
}

main();