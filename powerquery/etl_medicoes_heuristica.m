let
    // MOTOR LEVENSHTEIN EUCLIDIANO PONDERADO SOBRE COORDENADAS QWERTY UIOP
    fxQwertyLevenshtein = (s as text, t as text) as number =>
        let
            sChars = Text.ToList(Text.Upper(s)),
            tChars = Text.ToList(Text.Upper(t)),
            sLen = List.Count(sChars),
            tLen = List.Count(tChars),

            // Importa as regras de negócio
            Coords      = Config[Heuristicas][TecladoCoords],
            CustoInsDel = Config[Heuristicas][Levenshtein][CustoInsDel],
            CoefLinear  = Config[Heuristicas][Levenshtein][CoefLinear],
            FatorEscala = Config[Heuristicas][Levenshtein][FatorEscala],

            // Função Custo de Substituição Euclidiana
            SubCost = (c1 as text, c2 as text) as number =>
                if c1 = c2 then 0
                else if Record.HasFields(Coords, c1) and Record.HasFields(Coords, c2) then
                    let
                        p1 = Record.Field(Coords, c1),
                        p2 = Record.Field(Coords, c2),
                        dx = p1{0} - p2{0},
                        dy = p1{1} - p2{1},
                        // Pitágoras: d = √(Δx² + Δy²)
                        dist = Number.Sqrt((dx * dx) + (dy * dy)), 
                        
                        // Custo = Coef + (Distância * Fator).
                        // Limite: Num cenário absurdo, não custa mais que apagar e reescrever (CustoInsDel * 2)
                        cost = List.Min({CustoInsDel * 2, CoefLinear + (dist * FatorEscala)})
                    in
                        cost
                else 1.5, // Fallback para caracteres fora do mapa (números, símbolos estranhos)

            // Inicialização da matriz (linha 0)
            Row0 = List.Numbers(0, tLen + 1),

            // Acumulador linha a linha para cálculo da distância
            FinalRow = List.Accumulate(
                List.Numbers(1, sLen),
                Row0,
                (prevRow, i) =>
                    let
                        c1 = sChars{i-1},
                        newRow = List.Accumulate(
                            List.Numbers(1, tLen),
                            {i}, 
                            (state, j) =>
                                let
                                    c2 = tChars{j-1},
                                    costSub = prevRow{j-1} + SubCost(c1, c2),
                                    costDel = prevRow{j} + CustoInsDel,
                                    costIns = List.Last(state) + CustoInsDel,
                                    minCost = List.Min({costSub, costDel, costIns})
                                in
                                    state & {minCost}
                        )
                    in
                        newRow
            )
        in
            if sLen = 0 then tLen else if tLen = 0 then sLen else List.Last(FinalRow),

    // --- FUNÇÕES AUXILIARES DE MOTOR E BUSCA FUZZY ---
    
    // Busca Inteligente: Divide o texto em tokens e testa Damerau-Levenshtein contra os alvos
    fxFuzzyContainsAny = (texto as text, listaAlvos as list) as logical =>
        let
            Limpo = Text.Upper(Text.Remove(texto, {"ç", "ã", "á", "é", "í", "ó", "ú", "õ", "â", "ê"})),
            Tokens = List.Select(Text.SplitAny(Limpo, " _-./()[]:;"), each Text.Length(_) >= 3),
            
            MatchFound = List.AnyTrue(List.TransformMany(Tokens, each listaAlvos, (tok, alvo) => 
                let 
                    alvoLimpo = Text.Upper(alvo),
                    Dist = fxQwertyLevenshtein(tok, alvoLimpo),
                    MaxAllowed = Text.Length(alvoLimpo) * Config[Heuristicas][ToleranciaFuzzy]
                in 
                    Dist <= MaxAllowed or Text.Contains(tok, alvoLimpo)
            ))
        in
            MatchFound,

    // Extrator Inteligente de Meses do Cabeçalho
    fxFindMonth = (texto as text) =>
        let
            Limpo = Text.Upper(Text.Remove(texto, {"ç", "ã", "á", "é", "í", "ó", "ú", "õ", "â", "ê"})),
            Tokens = List.Select(Text.SplitAny(Limpo, " _-./()[]:;"), each Text.Length(_) >= 3),
            
            // 1. Tenta achar nomes curtos exatos (ex: JAN, FEV)
            ShortMatch = List.First(List.Select(Tokens, (t) => Record.HasFields(Config[Calendario][MesesCurto], Text.Start(t, 3)))),
            
            // 2. Se falhar, testa Fuzzy Match contra os nomes extensos
            FuzzyMatch = if ShortMatch <> null then null
                         else
                             let
                                 Comparisons = List.TransformMany(Tokens, each Record.FieldNames(Config[Calendario][MesesBase]), (tok, base) => [
                                     Token = tok, 
                                     Base = base, 
                                     Dist = fxQwertyLevenshtein(tok, base),
                                     MaxAllowed = Text.Length(base) * Config[Heuristicas][ToleranciaFuzzy]
                                 ]),
                                 ValidMatches = List.Select(Comparisons, each [Dist] <= [MaxAllowed]),
                                 Sorted = List.Sort(ValidMatches, {{"Dist", Order.Ascending}})
                             in
                                 if List.IsEmpty(Sorted) then null else Record.Field(Config[Calendario][MesesBase], Sorted{0}[Base]),

            Result = if ShortMatch <> null then Record.Field(Config[Calendario][MesesCurto], Text.Start(ShortMatch, 3)) else FuzzyMatch
        in
            Result,

    FnNormalizarOperador = (rawOpStr as any) as text =>
        let
            rawOp = if rawOpStr <> null and Text.From(rawOpStr) <> "" then Text.Upper(Text.Trim(Text.From(rawOpStr))) else ""
        in
            if rawOp = "" or fxFuzzyContainsAny(rawOp, Config[Operadores][None_Contains]) then "NONE"
            else if fxFuzzyContainsAny(rawOp, Config[Operadores][Not_Contains]) then "NOT"
            else if List.AnyTrue(List.Transform(Config[Operadores][And_Contains], (k) => Text.Contains(rawOp, k))) then "AND"
            else if List.AnyTrue(List.Transform(Config[Operadores][Or_Contains], (k) => Text.Contains(rawOp, k))) then "OR"
            else "NONE",

    // --- EXECUÇÃO DO FLUXO PRINCIPAL DO ETL ---
    
    // 1. CARREGA E IDENTIFICA AS COLUNAS DE "REGEX" (TABELA CONTRATO)
    TabelaContrato = Table.Buffer(Excel.CurrentWorkbook(){[Name=Config[Fontes][TabelaContrato]]}[Content]),
    ColNomes = Table.ColumnNames(TabelaContrato),
    TotalCols = List.Count(ColNomes),

    BuscaOp   = List.Select(ColNomes, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][Op_Keywords])),
    NomeOp_H1 = if List.IsEmpty(BuscaOp) then null else BuscaOp{0},

    BuscaCol2   = List.Select(ColNomes, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][Col2_Keywords])),
    NomeCol2_H1 = if List.IsEmpty(BuscaCol2) then null else BuscaCol2{0},

    BuscaCol1   = List.Select(ColNomes, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][Col1_Keywords]) and c <> NomeCol2_H1),
    NomeCol1_H1 = if List.IsEmpty(BuscaCol1) then null else BuscaCol1{0},

    IdxOp_H1     = if NomeOp_H1 <> null then List.PositionOf(ColNomes, NomeOp_H1) else -1,
    NomeOp_Final = if NomeOp_H1 <> null then NomeOp_H1 else if List.Contains(ColNomes, Config[Fallbacks][Const_ColOp_NomePadrao]) then Config[Fallbacks][Const_ColOp_NomePadrao] else if TotalCols > 3 then ColNomes{3} else null,
    IdxOp_Final  = if IdxOp_H1 >= 0 then IdxOp_H1 else if NomeOp_Final <> null then List.PositionOf(ColNomes, NomeOp_Final) else -1,

    NomeCol1_Final = if NomeCol1_H1 <> null then NomeCol1_H1 else if IdxOp_Final > 0 then ColNomes{IdxOp_Final - 1} else null,
    NomeCol2_Final = if NomeCol2_H1 <> null then NomeCol2_H1 else if IdxOp_Final >= 0 and IdxOp_Final < TotalCols - 1 then ColNomes{IdxOp_Final + 1} else null,

    ListaRegras = List.Buffer(Table.TransformRows(TabelaContrato, (linha) =>
        let
            valC = if NomeCol1_Final <> null then Record.FieldOrDefault(linha, NomeCol1_Final, null) else null,
            valD = if NomeOp_Final <> null then Record.FieldOrDefault(linha, NomeOp_Final, null) else null,
            valE = if NomeCol2_Final <> null then Record.FieldOrDefault(linha, NomeCol2_Final, null) else null,
            k1 = if valC <> null then List.Select(List.Transform(Text.Split(Text.From(valC), ";"), Text.Trim), (x) => x <> "") else {},
            k2 = if valE <> null then List.Select(List.Transform(Text.Split(Text.From(valE), ";"), Text.Trim), (x) => x <> "") else {}
        in
            [Item = linha[Item], Op = FnNormalizarOperador(valD), Kw1 = k1, Kw2 = k2]
    )),

    // CARREGA E IDENTIFICA TABELA DE MAPEAMENTO
    TabelaMapeamento = Table.Buffer(try Excel.CurrentWorkbook(){[Name=Config[Fontes][TabelaMapeamento]]}[Content] otherwise #table({}, {})),
    ColNomesMap = Table.ColumnNames(TabelaMapeamento),
    TotalColsMap = List.Count(ColNomesMap),

    BuscaNomePadraoMap = List.Select(ColNomesMap, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][MapPadrao_Keywords])),
    NomePadraoMap_Final = if not List.IsEmpty(BuscaNomePadraoMap) then BuscaNomePadraoMap{0} else if TotalColsMap > 0 then ColNomesMap{0} else null,
    
    BuscaOpMap = List.Select(ColNomesMap, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][Op_Keywords])),
    NomeOpMap_Final = if not List.IsEmpty(BuscaOpMap) then BuscaOpMap{0} else if TotalColsMap > 2 then ColNomesMap{2} else null,

    BuscaCol2Map = List.Select(ColNomesMap, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][Col2_Keywords])),
    NomeCol2Map_Final = if not List.IsEmpty(BuscaCol2Map) then BuscaCol2Map{0} else if TotalColsMap > 3 then ColNomesMap{3} else null,

    BuscaCol1Map = List.Select(ColNomesMap, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][Col1_Keywords]) and c <> NomeCol2Map_Final),
    NomeCol1Map_Final = if not List.IsEmpty(BuscaCol1Map) then BuscaCol1Map{0} else if TotalColsMap > 1 then ColNomesMap{1} else null,

    RegrasMapeamento = List.Buffer(if TotalColsMap = 0 then {} else Table.TransformRows(TabelaMapeamento, (linha) =>
        let
            valPadrao = if NomePadraoMap_Final <> null then Record.FieldOrDefault(linha, NomePadraoMap_Final, "INDEFINIDO") else "INDEFINIDO",
            valC = if NomeCol1Map_Final <> null then Record.FieldOrDefault(linha, NomeCol1Map_Final, null) else null,
            valD = if NomeOpMap_Final <> null then Record.FieldOrDefault(linha, NomeOpMap_Final, null) else null,
            valE = if NomeCol2Map_Final <> null then Record.FieldOrDefault(linha, NomeCol2Map_Final, null) else null,
            k1 = if valC <> null then List.Select(List.Transform(Text.Split(Text.From(valC), ";"), Text.Trim), (x) => x <> "") else {},
            k2 = if valE <> null then List.Select(List.Transform(Text.Split(Text.From(valE), ";"), Text.Trim), (x) => x <> "") else {}
        in
            [NomePadrao = valPadrao, Op = FnNormalizarOperador(valD), Kw1 = k1, Kw2 = k2]
    )),

    // 2. LÊ ARQUIVOS
    CaminhoPasta = Excel.CurrentWorkbook(){[Name=Config[Fontes][CaminhoPasta]]}[Content]{0}[Column1],
    Fonte = Folder.Files(CaminhoPasta),

    FiltroExcel = Table.SelectRows(Fonte, each 
        (List.AnyTrue(List.Transform(Config[Arquivos][ExtensoesValidas], (ext) => Text.EndsWith(Text.Lower([Extension]), ext)))) 
        and not Text.StartsWith([Name], Config[Arquivos][PrefixoIgnorado])
    ),

    // 4. FUNÇÃO DE PROCESSAMENTO DE GUIA
    ProcessarPlanilha = (tbl as table, NomeOrigem as text) =>
    let
        PrimeirasLinhas = Table.FirstN(tbl, Config[Cabecalho][LinhasAmostra]),
        TextoCabecalho = Text.Upper(Text.Combine(List.Transform(List.Combine(Table.ToColumns(PrimeirasLinhas)), each try Text.From(_) otherwise ""), " ")),
         
        // USO DO LEVENSHTEIN PARA O MES
        Mes = fxFindMonth(TextoCabecalho),

        Linhas = Table.ToRows(tbl),
        LinhasTexto = List.Transform(Linhas, each Text.Upper(Text.Combine(List.Transform(_, each try Text.From(_) otherwise ""), " "))),

        InicioTabela = List.PositionOf(
            List.Transform(LinhasTexto, each 
                let
                    Linha = _,
                    // USO DO LEVENSHTEIN PARA ACHAR O CABEÇALHO NA ABAS
                    TemQtde  = fxFuzzyContainsAny(Linha, Config[Cabecalho][ChavesQtde]),
                    TemDesc  = fxFuzzyContainsAny(Linha, Config[Cabecalho][ChavesDesc]),
                    TemVal   = fxFuzzyContainsAny(Linha, Config[Cabecalho][ChavesVal]),
                    TemSolic = fxFuzzyContainsAny(Linha, Config[Cabecalho][ChavesSolic]),
                    Pontos   = List.Count(List.Select({TemQtde, TemDesc, TemVal, TemSolic}, each _ = true))
                in
                    Pontos >= Config[Cabecalho][MinPontosCabecalho]
            ),
            true
        ),

        Dados = if InicioTabela < 0 then #table({},{}) else Table.Skip(tbl, InicioTabela),
        Promover = try Table.PromoteHeaders(Dados, [PromoteAllScalars=true]) otherwise Dados,

        // ANTI-COLISÃO
        NomesOriginais = Table.ColumnNames(Promover),
        SafeRename = List.Accumulate(NomesOriginais, {}, (state, current) => 
            let
                cleaned = Text.Trim(Text.Replace(Text.Replace(Text.From(current), "#(cr)", " "), "#(lf)", " ")),
                finalName = if List.Contains(List.Transform(state, each _{1}), cleaned) then cleaned & Config[Sistema][SufixoDupGeral] & Text.From(List.Count(state)) else cleaned
            in
                state & {{current, finalName}}
        ),
        NomesLimpos = Table.RenameColumns(Promover, SafeRename, MissingField.Ignore),
        SemCompetencia = if Table.HasColumns(NomesLimpos, Config[Sistema][Col_Competencia]) then Table.RemoveColumns(NomesLimpos, {Config[Sistema][Col_Competencia]}) else NomesLimpos,
        SemOrigem = if Table.HasColumns(SemCompetencia, Config[Sistema][Col_OrigemNF]) then Table.RemoveColumns(SemCompetencia, {Config[Sistema][Col_OrigemNF]}) else SemCompetencia,

        // MAPEAMENTO COM HEURÍSTICA FUZZY
        ColunasAtuais = Table.ColumnNames(SemOrigem),
        RenameList = List.Accumulate(ColunasAtuais, {}, (state, colAtual) =>
            let
                upperCol = Text.Upper(Text.Trim(colAtual)),

                Busca = List.Select(RegrasMapeamento, (regra) => 
                    let
                        match1 = not List.IsEmpty(regra[Kw1]) and List.AnyTrue(List.Transform(regra[Kw1], (p) => fxFuzzyContainsAny(upperCol, {p}))),
                        match2 = not List.IsEmpty(regra[Kw2]) and List.AnyTrue(List.Transform(regra[Kw2], (p) => fxFuzzyContainsAny(upperCol, {p}))),
                        resultado = if regra[Op] = "AND" then match1 and match2 else if regra[Op] = "OR" then match1 or match2 else if regra[Op] = "NOT" then match1 and not match2 else match1
                    in
                        resultado
                ),

                novoNomeDesejado = if List.IsEmpty(Busca) then colAtual else Busca{0}[NomePadrao],
                NomesJaMapeados = List.Transform(state, each _{1}),
                ColisaoDetectada = (novoNomeDesejado <> colAtual) and (List.Contains(ColunasAtuais, novoNomeDesejado) or List.Contains(NomesJaMapeados, novoNomeDesejado)),
                NomeFinal = if ColisaoDetectada then novoNomeDesejado & Config[Sistema][SufixoMapDuplicado] else novoNomeDesejado
            in
                if NomeFinal <> colAtual then state & {{colAtual, NomeFinal}} else state
        ),
        TabelaRenomeada = Table.RenameColumns(SemOrigem, RenameList, MissingField.Ignore),

        // QUEBRA NO RESUMO E LIMPEZA
        TableWithID = Table.AddIndexColumn(TabelaRenomeada, "RowID_Sys", 1, 1, Int64.Type),
        TableCheckResumo = Table.AddColumn(TableWithID, "IsBreak", each List.Count(List.Select(Record.FieldValues(Record.RemoveFields(_, {"RowID_Sys"})), each _ <> null and Text.Trim(Text.From(_)) <> "")) <= Config[Sistema][MaxPreenchidosResumo]),
        LinhasResumo = Table.SelectRows(TableCheckResumo, each [IsBreak] = true),
        PrimeiroResumo = if Table.RowCount(LinhasResumo) > 0 then List.Min(LinhasResumo[RowID_Sys]) else -1,
        TabelaCortada = if PrimeiroResumo > 0 then Table.SelectRows(TableCheckResumo, each [RowID_Sys] < PrimeiroResumo) else TableCheckResumo,
        TabelaSlim = Table.RemoveColumns(TabelaCortada, {"RowID_Sys", "IsBreak"}, MissingField.Ignore),

        // FORMATAÇÃO E CAÇA AO LIXO
        fxCleanNumeric = (val) => let str = Text.Replace(Text.Replace(Text.Upper(Text.From(val)), Config[Sistema][SimbologiaMoeda], ""), " ", "") in try Number.FromText(Text.Replace(Text.Replace(str, ".", ""), ",", "."), Config[Sistema][CulturaUS]) otherwise val,
        ColsPresentes = List.Intersect({Table.ColumnNames(TabelaSlim), Config[Sistema][ColsToNumber]}),
        TabelaValoresLimpos = List.Accumulate(ColsPresentes, TabelaSlim, (tbl, col) => Table.TransformColumns(tbl, {{col, fxCleanNumeric, type any}})),

        ColunasAncorasPresentes = List.Select(Config[Sistema][ColunasAncoras], (a) => fxFuzzyContainsAny(a, Table.ColumnNames(TabelaValoresLimpos))),
        ColunaAncora = if not List.IsEmpty(ColunasAncorasPresentes) then ColunasAncorasPresentes{0} else try Table.ColumnNames(TabelaValoresLimpos){0} otherwise null,
        FiltroLixo = if ColunaAncora <> null then Table.SelectRows(TabelaValoresLimpos, each Record.FieldOrDefault(_, ColunaAncora) <> null and Text.Trim(Text.From(Record.FieldOrDefault(_, ColunaAncora))) <> "") else TabelaValoresLimpos,

        // RECUPERAR ANO
        ColsAtualizadas = Table.ColumnNames(FiltroLixo),
        BuscaColData = List.Select(ColsAtualizadas, (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][Data_Keywords])),
        NomeColData = if not List.IsEmpty(BuscaColData) then BuscaColData{0} else null,

        AnoViaColunaData = if NomeColData <> null then
            let
                Vals = List.RemoveNulls(Table.Column(FiltroLixo, NomeColData)),
                Anos = List.Select(List.Transform(Vals, each try Date.Year(Date.From(_)) otherwise try Date.Year(DateTime.From(_)) otherwise null), each _ <> null and _ > Config[Calendario][AnoMin] and _ < Config[Calendario][AnoMax])
            in if not List.IsEmpty(Anos) then Anos{0} else null else null,

        AnoFinal = if AnoViaColunaData <> null then AnoViaColunaData else Date.Year(DateTime.LocalNow()),
        CompetenciaFormatada = if Mes <> null then Text.From(AnoFinal) & "-" & Mes else "N/A",

        FinalTbl = Table.AddColumn(Table.AddColumn(FiltroLixo, Config[Sistema][Col_Competencia], each CompetenciaFormatada, type text), Config[Sistema][Col_OrigemNF], each NomeOrigem, type text)
    in
        FinalTbl,

    // 5. EXPANSÃO DE ABAS E PROCESSAMENTO
    AdicionarArquivos = Table.AddColumn(FiltroExcel, "DadosArquivo", each try Excel.Workbook([Content], null, true) otherwise null),
    ExpandirAbas = Table.ExpandTableColumn(Table.SelectRows(AdicionarArquivos, each [DadosArquivo] <> null), "DadosArquivo", {"Name", "Data", "Kind"}, {"NomeDaAba", "DadosDaAba", "Kind"}),
    PlanilhasNFs = Table.SelectRows(ExpandirAbas, each [Kind] = "Sheet" and not fxFuzzyContainsAny([NomeDaAba], Config[Arquivos][AbasIgnoradas])),

    TabelasCombinadas = Table.Buffer(Table.Combine(Table.AddColumn(PlanilhasNFs, "TabelaProcessada", each ProcessarPlanilha([DadosDaAba], [Name] & " - " & [NomeDaAba]))[TabelaProcessada])),

    // 7. AVALIAÇÃO DE CONTRATO (Lógica de linha mantida como Text.Contains por performance)
    AdicionarItemContrato = Table.AddColumn(TabelasCombinadas, "Item_Contrato_Identificado", each 
        let
            linhaMassa = Text.Upper(Text.Combine(List.Transform(Record.FieldValues(_), Text.From), " ")),
            Busca = List.Select(ListaRegras, (regra) => 
                let
                    match1 = not List.IsEmpty(regra[Kw1]) and List.AnyTrue(List.Transform(regra[Kw1], (p) => Text.Contains(linhaMassa, Text.Upper(p)))),
                    match2 = not List.IsEmpty(regra[Kw2]) and List.AnyTrue(List.Transform(regra[Kw2], (p) => Text.Contains(linhaMassa, Text.Upper(p)))),
                    resultado = if regra[Op] = "AND" then match1 and match2 else if regra[Op] = "OR" then match1 or match2 else if regra[Op] = "NOT" then match1 and not match2 else match1
                in resultado
            )
        in
            if List.IsEmpty(Busca) then 0 else Busca{0}[Item], Int64.Type
    ),

    // 8. DATA INTELIGENTE
    ColunasDeData = List.Select(Table.ColumnNames(AdicionarItemContrato), (c) => fxFuzzyContainsAny(c, Config[BuscaColunas][DataSmart_Keywords])),
    FnTransformarDataInteligente = (valor) =>
        if valor = null or valor = "" or Text.From(valor) = "N/A" then null else if valor is date then valor else if valor is datetime then DateTime.Date(valor) else
            let
                txt = Text.Trim(Text.From(valor)),
                num = try Number.From(txt, Config[Sistema][CulturaUS]) otherwise try Number.From(txt, Config[Sistema][CulturaBR]) otherwise null,
                dataSerial = if num <> null and num > Config[Sistema][SerialExcelMin] and num < Config[Sistema][SerialExcelMax] then Config[Sistema][SerialDataBaseExcel] + #duration(Number.From(Number.RoundDown(num)), 0, 0, 0) else null,
                parts = List.Select(Text.SplitAny(txt, "/.- "), each _ <> ""),
                dataCapped = if dataSerial = null and List.Count(parts) >= 3 then try #date(if Number.From(parts{2}) < 100 then Number.From(parts{2})+2000 else Number.From(parts{2}), Number.From(parts{1}), Number.From(parts{0})) otherwise null else null
            in
                if dataSerial <> null then dataSerial else if dataCapped <> null then dataCapped else try Date.FromText(txt, [Culture=Config[Sistema][CulturaBR]]) otherwise null,

    TabelaFinalComTipos = Table.TransformColumnTypes(
        List.Accumulate(ColunasDeData, AdicionarItemContrato, (tbl, col) => Table.TransformColumns(tbl, {{col, FnTransformarDataInteligente}})),
        List.Transform(ColunasDeData, (c) => {c, type nullable date})
    )
in
    TabelaFinalComTipos