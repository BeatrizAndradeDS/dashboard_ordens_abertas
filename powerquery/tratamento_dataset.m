
let
    // 1. CARGA DOS DADOS
    FonteDataset = Excel.Workbook(File.Contents("C:\Users\biasa\Downloads\dataset.xlsx"), null, true),
    DatasetSheet = FonteDataset{0}[Data],
    DatasetPromovido = Table.PromoteHeaders(DatasetSheet, [PromoteAllScalars=true]),
    
    FonteAbrev = Excel.Workbook(File.Contents("C:\Users\biasa\Downloads\abrev.xlsx"), null, true),
    AbrevSheet = FonteAbrev{0}[Data],
    TabelaAbrev = Table.PromoteHeaders(AbrevSheet, [PromoteAllScalars=true]),
    
   
    // 2. CONFIGURAÇÕES INICIAIS - atribui os nomes das 3 colunas da tabela de abreviações (coluna 0, 1 e 2)
    ColOriginal   = Table.ColumnNames(TabelaAbrev){0},
    ColSubstituto = Table.ColumnNames(TabelaAbrev){1},
    ColExecucao   = Table.ColumnNames(TabelaAbrev){2},

    // Remove linhas inválidas (onde a coluna "Original" está nula - linhas em branco no Excel)
    AbrevFiltrada =
        Table.SelectRows(
            TabelaAbrev,
            each Record.Field(_, ColOriginal) <> null
        ),

    // Converte (a tabela de abreviações) para lista de registros (dicionário), para usar no List.Accumulate depois.
    ListaAbrev =
        Table.ToRecords(
            Table.SelectColumns(
                AbrevFiltrada,
                { ColOriginal, ColSubstituto, ColExecucao }
            )
        ),


    // 3. LIMPEZA E TIPAGEM
    #"Colunas Removidas" = Table.RemoveColumns(DatasetPromovido, {"PN"}),
    #"Tipo Alterado" = Table.TransformColumnTypes(#"Colunas Removidas", {{"OC", type text}, {"OS", type text}, {"Próxima Operação", type text}, {"Data Abertura", type date}, {"Data Entrega", type date}, {"Cliente", type text}, {"Saldo", Int64.Type}, {"Código Produto", type text}}),

    // --- ETAPA: ENUMERAR OCs VAZIAS (ANTES DA EXPANSÃO) ---
    // Adiciona um ID único temporário em cada linha (1, 2, 3...)
    TempIndexGlobal = Table.AddIndexColumn(#"Tipo Alterado", "TempID", 1, 1, Int64.Type),
    // Filtra só as linhas onde OC está vazia
    ApenasVazios = Table.SelectRows(TempIndexGlobal, each [OC] = null or [OC] = ""),
    // Numera só os vazios: 1, 2, 3... (para gerar nomes únicos como SEM_PED_1, SEM_PED_2)
    VaziosEnumerados = Table.AddIndexColumn(ApenasVazios, "ContadorOC", 1, 1, Int64.Type),
    // Faz um Left Join da tabela completa com os vazios enumerados, pelo TempID
    // Linhas que não eram vazias ficam com ContadorOC = null
    MergeVazios = Table.NestedJoin(TempIndexGlobal, {"TempID"}, VaziosEnumerados, {"TempID"}, "TabVazia", JoinKind.LeftOuter),
    ExpandVazios = Table.ExpandTableColumn(MergeVazios, "TabVazia", {"ContadorOC"}),
    
    // Cria OC_Nova: se OC era vazia, substitui por SEM_PED_N; senão, mantém o valor original
    TratarOC = Table.AddColumn(ExpandVazios, "OC_Nova", each 
        if [OC] = null or [OC] = "" then "SEM_PED_" & Text.From([ContadorOC]) 
        else [OC], type text),

    // --- ETAPA: REORDENAR OC APÓS OS --- Remove as colunas auxiliares e renomeia OC_Nova de volta para OC
    LimpezaOC = Table.RemoveColumns(TratarOC,{"OC", "TempID", "ContadorOC"}),
    RenameOC = Table.RenameColumns(LimpezaOC,{{"OC_Nova", "OC"}}),
    
    // Define a ordem desejada: OS primeiro, OC depois
    ColunasNaOrdem = {"OS", "OC"} & List.Select(Table.ColumnNames(RenameOC), each _ <> "OS" and _ <> "OC"),
    TabelaReordenada = Table.ReorderColumns(RenameOC, ColunasNaOrdem),


    // 4. FUNÇÃO DE TRADUÇÃO E LIMPEZA DE TEXTO
    // Define uma função reutilizável que recebe um texto e devolve texto (ou null)
    ProcessarOperacoes = (texto as nullable text) as nullable text =>
        // Retorna null se o texto for vazio
        if texto = null or Text.Trim(texto) = "" then null
        else
            let
                // Percorre cada abreviação na lista e vai substituindo no texto (encadeado). Ex: "SOLD" → "Solda"
                TextoTraduzido = List.Accumulate(ListaAbrev,texto,(estado, atual) =>Text.Replace(estado,Text.From(Record.Field(atual, ColOriginal)),Text.From(Record.Field(atual, ColSubstituto)))),
                // Quebra o texto por vírgula e remove espaços de cada item
                ListaQuebrada = List.Transform(Text.Split(TextoTraduzido, ","), Text.Trim),
                // Remove itens vazios da lista
                ListaSemVazios = List.Select(ListaQuebrada, each _ <> "" and _ <> null),
                // Remove repetições consecutivas (ex: "Solda, Solda, Pintura" → "Solda, Pintura") 
                // Não é um List.Distinct — só remove se o item for igual ao anterior
                RemoverRepetidos = if List.IsEmpty(ListaSemVazios) then {} else List.Accumulate(List.Skip(ListaSemVazios, 1), {List.First(ListaSemVazios)}, (acc, curr) => if List.Last(acc) = curr then acc else acc & {curr})
            in
                // Junta tudo de volta em um único texto separado por vírgula
                Text.Combine(RemoverRepetidos, ", "),


    // 5. APLICAÇÃO DA LIMPEZA E EXPANSÃO
    // Aplica a função de tradução na coluna Próxima Operação, gerando Próxima Operação Limpa
    ProximaOperacaoLimpa = Table.AddColumn(TabelaReordenada, "Próxima Operação Limpa", each ProcessarOperacoes([#"Próxima Operação"]), type text),
    // Conta quantas operações existem (separadas por vírgula)
    ComTotalOperacoes = Table.AddColumn(ProximaOperacaoLimpa, "Total Operações", each if [#"Próxima Operação Limpa"] = null or [#"Próxima Operação Limpa"] = "" then 0 else List.Count(Text.Split([#"Próxima Operação Limpa"], ",")), Int64.Type),
    // Cria uma lista com cada operação como item separado (tipo {text})
    ComListaOriginal = Table.AddColumn(ComTotalOperacoes, "Operação Original", each if [#"Próxima Operação Limpa"] = null or [#"Próxima Operação Limpa"] = "" then {} else List.Transform(Text.Split([#"Próxima Operação Limpa"], ","), Text.Trim), type {text}),
    // Expande a lista: cada operação vira uma linha nova (uma linha por operação por OS/OC)
    OperacoesExpandidas = Table.RenameColumns(
    Table.ExpandListColumn(ComListaOriginal, "Operação Original"), 
    {{"Operação Original", "Centro"}}),


    // 6. GERAÇÃO DE ÍNDICE POR OPERAÇÃO (1/X, 2/X...)
    ComIndiceOperacao = Table.Group(OperacoesExpandidas, {"OC"}, {{"DadosComIndice", 
        each Table.AddIndexColumn(
            Table.Sort(_, {{"OS", Order.Descending}}), 
            "Índice Operação", 1, 1, Int64.Type
      ), type table}}),

    TabelaComIndice = Table.ExpandTableColumn(ComIndiceOperacao, "DadosComIndice", 
        List.RemoveItems(Table.ColumnNames(OperacoesExpandidas), {"OC"}) & {"Índice Operação"}),

    // Recalcula o total real de operações por OC (após agrupamento correto)
    TotalPorOC = Table.Group(TabelaComIndice, {"OC"}, {{"TotalReal", each Table.RowCount(_), Int64.Type}}),
    ComTotalReal = Table.NestedJoin(TabelaComIndice, {"OC"}, TotalPorOC, {"OC"}, "TempTotal", JoinKind.LeftOuter),
    ExpandeTotalReal = Table.ExpandTableColumn(ComTotalReal, "TempTotal", {"TotalReal"}),

    // 7. ENRIQUECIMENTO - traz a coluna Execução da tabela abrev para cada operação
    ComExecucao = Table.AddColumn(ExpandeTotalReal, "Execução", each 
        let 
            op = [Centro],
            busca = List.Select(ListaAbrev, each Record.Field(_, ColSubstituto) = op)
        in if List.IsEmpty(busca) then null else Record.Field(busca{0}, ColExecucao), type text),

    // Gera o formato "2/5" (operação 2 de 5)
    ComPosicaoFormatada = Table.AddColumn(ComExecucao, "Posição Operação", each if [TotalReal] = 0 or [TotalReal] = null then null 
    else Text.From([Índice Operação]) & "/" & Text.From([TotalReal]), type text),


    // 8. CÁLCULOS FINAIS E LIMPEZA
    // Remove todas as colunas auxiliares que não precisam ir para o relatório final
    RemoveColunasFinais = Table.RemoveColumns(ComPosicaoFormatada, {"Total Operações", "Índice Operação", "Código Produto", "Próxima Operação Limpa", "Próxima Operação", "TotalReal"}),
    // Calcula quantos dias se passaram desde a data de entrega até hoje. Positivo = atrasado
    ComDiasAtraso = Table.AddColumn(RemoveColunasFinais, "Dias de Atraso", each if [Data Entrega] = null then null else Duration.Days(Date.From(DateTime.LocalNow()) - [Data Entrega]), Int64.Type),
    // Classifica o atraso em faixas para facilitar filtros/visuais no Power BI
    ComClassificacao = Table.AddColumn(ComDiasAtraso, "Classificação Atraso", each if [Dias de Atraso] = null then null else if [Dias de Atraso] > 90 then "Mais de 90 dias" else if [Dias de Atraso] >= 60 then "Entre 60 e 90 dias" else if [Dias de Atraso] >= 30 then "Entre 30 e 60 dias" else if [Dias de Atraso] > 0 then "Até 30 dias" else "Dentro do Prazo", type text),
    // Classificação mais simples: Atrasado / No Prazo / Sem Data
    ComStatusPrazo = Table.AddColumn(ComClassificacao, "Status Prazo", each if [Dias de Atraso] = null then "Sem Data" else if [Dias de Atraso] > 0 then "Atrasado" else "No Prazo", type text),
    // Calcula há quantos dias a OS está aberta (desde Data Abertura até hoje)
    ComDiasProducao = Table.AddColumn(ComStatusPrazo, "Dias em Produção", each if [Data Abertura] = null then null else Duration.Days(Date.From(DateTime.LocalNow()) - [Data Abertura]), Int64.Type)
in
    ComDiasProducao

