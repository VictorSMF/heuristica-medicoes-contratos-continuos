let
    // 1. BLOCO DE CONFIGURAÇÃO (REGRAS DE NEGÓCIO E DOMÍNIO)
    ConfigRecord = [
        
        // MOTOR HEURÍSTICO
        Heuristicas = [ToleranciaFuzzy = 0.20, // Threshold reduzido para evitar falsos positivos
            
            // Parâmetros da Equação Euclidiana
            Levenshtein = [
                CustoInsDel = 1,    // Custo fixo do algoritmo clássico
                CoefLinear  = 0.2,  // Custo base por "errar" a tecla
                FatorEscala = 0.3   // Peso da distância física na substituição
            ],

            // Mapa Euclidiano QWERTY (X, Y)
            // Linha 0: Y=0, X=0,1,2... | Linha 1: Y=1, X=0.5, 1.5... | Linha 2: Y=2, X=1.0, 2.0...
            TecladoCoords = [
                Q={0,0},   W={1,0},   E={2,0},   R={3,0},   T={4,0},   Y={5,0},   U={6,0},   I={7,0},   O={8,0},   P={9,0},
                A={0.5,1}, S={1.5,1}, D={2.5,1}, F={3.5,1}, G={4.5,1}, H={5.5,1}, J={6.5,1}, K={7.5,1}, L={8.5,1}, Ç={9.5,1},
                Z={1.0,2}, X={2.0,2}, C={3.0,2}, V={4.0,2}, B={5.0,2}, N={6.0,2}, M={7.0,2}
            ] 
        ],

        // 1.1 FONTES DE DADOS
        Fontes = [
            TabelaContrato   = "TabelaContrato",
            TabelaMapeamento = "TabelaMapeamento",
            CaminhoPasta     = "CaminhoPasta"
        ],

        // 1.2 CONSTANTES GLOBAIS DE FALLBACK
        Fallbacks = [
            Const_Col1_NomePadrao  = "Termos associados para busca",
            Const_ColOp_NomePadrao = "Operação lógica",
            Const_Col2_NomePadrao  = "Termos complementares"
        ],

        // 1.3 PALAVRAS-CHAVE ALVO (Somente a palavra correta, o Levenshtein acha os erros)
        BuscaColunas = [
            Op_Keywords        = {"OPERACAO", "LOGICA"},
            Col2_Keywords      = {"COMPLEMENTAR", "SEGUNDA", "AUXILIAR"},
            Col1_Keywords      = {"TERMO", "BUSCA", "PRIMEIRA"},
            MapPadrao_Keywords = {"PADRAO", "COLUNA"},
            Data_Keywords      = {"DATA", "DT"},
            DataSmart_Keywords = {"DATA", "ENTREGA", "PROGRAMACAO"}
        ],

        // 1.4 NORMALIZAÇÃO DE OPERADORES LÓGICOS
        Operadores = [
            None_Contains = {"SEM", "NENHUM"},
            Not_Contains  = {"NAO", "NOT", "EXCETO"},
            And_Contains  = {"AND", " E "},
            Or_Contains   = {"OR", " OU "} 
        ],

        // 1.5 MESES E COMPETÊNCIA (Listas limpas)
        Calendario = [
            // Base primária para Fuzzy Match
            MesesBase = [
                JANEIRO = "01", FEVEREIRO = "02", MARCO = "03", ABRIL = "04", MAIO = "05", JUNHO = "06",
                JULHO = "07", AGOSTO = "08", SETEMBRO = "09", OUTUBRO = "10", NOVEMBRO = "11", DEZEMBRO = "12"
            ],
            // Match exato para abreviações (para evitar que JAN vire JUN por causa de 1 letra)
            MesesCurto = [
                JAN = "01", FEV = "02", MAR = "03", ABR = "04", MAI = "05", JUN = "06", 
                JUL = "07", AGO = "08", SET = "09", OUT = "10", NOV = "11", DEZ = "12"
            ],
            AnoMin = 2000,
            AnoMax = 2100,
            QtdLinhasAmostraAno = 50
        ],

        // 1.6 REGRAS DE ARQUIVOS E ABAS
        Arquivos = [
            ExtensoesValidas = {".xlsx", ".xls"},
            PrefixoIgnorado  = "~$",
            AbasIgnoradas    = {"BUSCA", "GESTAO", "TERMOS"}
        ],

        // 1.7 HEURÍSTICA DE DETECÇÃO DE TABELA / CABEÇALHO NAS ABAS
        Cabecalho = [
            LinhasAmostra      = 10,
            MinPontosCabecalho = 2,
            ChavesQtde         = {"QUANTIDADE", "QTDE"},
            ChavesDesc         = {"DESCRICAO", "SERVICO"},
            ChavesVal          = {"VALOR", "TOTAL"},
            ChavesSolic        = {"SOLICITANTE", "PEDIDO"}
        ],

        // 1.8 COLUNAS DO SISTEMA E TRATAMENTOS NUMÉRICOS/DATATYPE
        Sistema = [
            Col_Competencia      = "Competencia",
            Col_OrigemNF         = "Origem_NF",
            MaxPreenchidosResumo = 3,
            SufixoDupGeral       = "_Dup_",
            SufixoMapDuplicado   = "_MapDuplicado",
            ColsToNumber         = {"QTDE", "VALOR", "LARGURA", "ALTURA", "MEDICAO", "APURADA"},
            ColunasAncoras       = {"QTDE", "TIPO", "SOLICITANTE", "ITEM", "VALOR"},
            SimbologiaMoeda      = "R$",
            CulturaUS            = "en-US",
            CulturaBR            = "pt-BR",
            SerialExcelMin       = 30000,
            SerialExcelMax       = 70000,
            SerialDataBaseExcel  = #date(1899, 12, 30)
        ]
    ]
in
    ConfigRecord