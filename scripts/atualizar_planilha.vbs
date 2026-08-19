Option Explicit
Dim objExcel, objWorkbook, objSheet, objCSV, objSheetCSV, fso
Dim caminhoCSV, caminhoMacro, nomeAba, linhaMacroIndex, headerMap, lastColMacro, lastColCSV, i, j, colCSV, colMacro, valorCelula, atualizadas, linhaPlanilha, nomeColuna

Set fso = CreateObject("Scripting.FileSystemObject")

If WScript.Arguments.Count < 2 Then
    WScript.Echo "[ERRO] Argumentos insuficientes. Uso: cscript script.vbs <caminhoCSV> <caminhoMacro> [nomeAba]"
    WScript.Quit 1
End If

caminhoCSV = WScript.Arguments(0)
caminhoMacro = WScript.Arguments(1)

If WScript.Arguments.Count >= 3 Then
    nomeAba = WScript.Arguments(2)
Else
    nomeAba = "Busca Automática Medições"
End If

If Not fso.FileExists(caminhoCSV) Or Not fso.FileExists(caminhoMacro) Then
    WScript.Echo "[ERRO] Arquivo CSV ou Excel de destino não encontrado."
    WScript.Quit 1
End If

Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = False
objExcel.DisplayAlerts = False

Set objWorkbook = objExcel.Workbooks.Open(caminhoMacro)
Set objSheet = objWorkbook.Sheets(nomeAba)
Set objCSV = objExcel.Workbooks.Open(caminhoCSV)
Set objSheetCSV = objCSV.Sheets(1)

Set headerMap = CreateObject("Scripting.Dictionary")
lastColMacro = objSheet.Cells(1, objSheet.Columns.Count).End(-4159).Column
For j = 1 To lastColMacro
    If Not IsEmpty(objSheet.Cells(1, j).Value) Then
        headerMap(objSheet.Cells(1, j).Value) = j
    End If
Next

lastColCSV = objSheetCSV.Cells(1, objSheetCSV.Columns.Count).End(-4159).Column
atualizadas = 0

For i = 2 To objSheetCSV.Cells(objSheetCSV.Rows.Count, 1).End(-4162).Row
    linhaMacroIndex = objSheetCSV.Cells(i, 1).Value
    If Not IsEmpty(linhaMacroIndex) And IsNumeric(linhaMacroIndex) Then
        linhaMacroIndex = CLng(linhaMacroIndex)
        If linhaMacroIndex >= 0 Then
            linhaPlanilha = linhaMacroIndex + 2
            For colCSV = 2 To lastColCSV
                nomeColuna = objSheetCSV.Cells(1, colCSV).Value
                If headerMap.Exists(nomeColuna) Then
                    colMacro = headerMap(nomeColuna)
                    If IsEmpty(objSheet.Cells(linhaPlanilha, colMacro).Value) Or Trim(objSheet.Cells(linhaPlanilha, colMacro).Value) = "" Then
                        valorCelula = objSheetCSV.Cells(i, colCSV).Value
                        If Not IsEmpty(valorCelula) And valorCelula <> "" Then
                            objSheet.Cells(linhaPlanilha, colMacro).Value = valorCelula
                            atualizadas = atualizadas + 1
                        End If
                    End If
                End If
            Next
        End If
    End If
Next

objWorkbook.Save
objWorkbook.Close True
objCSV.Close False
objExcel.Quit

WScript.Echo "[OK VBS] Planilha atualizada (" & atualizadas & " células alteradas)."