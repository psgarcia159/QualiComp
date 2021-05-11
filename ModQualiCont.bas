Attribute VB_Name = "ModQualiCont"
Option Explicit

Global XGD_MESATUAL As Date           'Indica o mês contábil atual a qualquer momento no sistema.
Global XGD_MESMAPA As Date            'Indica o mês que será apresentado no mapa de fechamento.

Sub subDefinirMesAtual(Optional XLD_MES As Date)
  Dim XLT_SQL As String
  Dim XLO_RSFECHAMENTO As ADODB.Recordset
  
  'Caso seja passado um determinado mês, ele será definido como mês atual,
  'caso contrário procura o mês atual dentro da tabela de fechamento.
  'Se a tabela estiver vazia, cria o mês e define-o como atual.
  
  'Passou o mês
  If XLD_MES <> 0 Then
    XGD_MESATUAL = XLD_MES
    'Marca o mes atual
    XLT_SQL = _
      "UPDATE Fechamento SET" & _
      " fech_bl_atual = 'S' " & _
      "WHERE fech_dt_mes = " & FunNuloData(XLD_MES, NomeSgbd) & " AND " & _
      " empr_cd_empresa = " & PCodEmpresa
    Conexao.Execute XLT_SQL
    'Desmarca todos os outros meses
    XLT_SQL = _
      "UPDATE Fechamento SET" & _
      " fech_bl_atual = 'N' " & _
      "WHERE fech_dt_mes <> " & FunNuloData(XLD_MES, NomeSgbd) & " AND " & _
      " empr_cd_empresa = " & PCodEmpresa
    Conexao.Execute XLT_SQL
  'Não passou o mês
  Else
    XLT_SQL = _
      "SELECT * FROM Fechamento " & _
      "WHERE empr_cd_empresa = " & PCodEmpresa & " AND " & _
      " fech_bl_atual = 'S'"
    SubQOpenRecordset XLO_RSFECHAMENTO, XLT_SQL, Estatico
    'Existe um mês atual definido na tabela de fechamento
    If Not XLO_RSFECHAMENTO.EOF Then
      XGD_MESATUAL = XLO_RSFECHAMENTO("fech_dt_mes").Value
    'Não existe um mês atual definido na tabela de fechamento ou ela está vazia
    Else
      XGD_MESATUAL = Format(Now, "\01/mm/yyyy")
       
       'Início alteração, Larissa 21/08/08
       XLO_RSFECHAMENTO.Close
       
       XLT_SQL = _
        "SELECT TOP 1 * FROM Fechamento " & _
        "WHERE empr_cd_empresa = " & PCodEmpresa & " AND fech_dt_Mes = " & FunNuloData(XGD_MESATUAL, NomeSgbd) & _
        " AND fech_bl_atual = 'N'"
        SubQOpenRecordset XLO_RSFECHAMENTO, XLT_SQL, Estatico
      
      If Not XLO_RSFECHAMENTO.EOF Then
        Conexao.Execute _
        "UPDATE Fechamento SET fech_bl_atual = 'S'" & _
        " WHERE fech_dt_Mes = " & "'" & Format(Replace(FunNuloData(XGD_MESATUAL, NomeSgbd), "'", ""), "dd/mm/yyyy") & "'" & _
        " AND empr_cd_empresa = " & PCodEmpresa
      Else
        Conexao.Execute _
          "INSERT INTO Fechamento VALUES(" & _
          FunNuloData(XGD_MESATUAL, NomeSgbd) & ", " & _
          PCodEmpresa & ", " & _
          "'A', " & _
          "'S')"
      End If
      'Fim alteração, Larissa 21/08/08
      
    End If
    XLO_RSFECHAMENTO.Close
  End If
  
  'Escreve na barra de status o mês atual
  MdiPrincipal.BarraStatus.Panels(4).Text = FunMesExtenso(Month(XGD_MESATUAL)) & " de " & Year(XGD_MESATUAL)
End Sub

Sub SubFecharMes(XLD_MES As Date)
  'Fecha o mês indicado
  'Para verificar se existem meses abertos, utilize a função funMesesAbertos
  Conexao.Execute "UPDATE Fechamento SET " & _
    "fech_tx_status = 'F' " & _
    "WHERE fech_dt_mes = " & FunNuloData(XLD_MES, NomeSgbd) & _
    " AND empr_cd_empresa = " & PCodEmpresa
End Sub

Function funDecodificarChave(ByVal XLT_Chave As String, XLT_Separador As String, XLI_Campo As Integer) As String
  '*****************************************************************************
  'Lê uma chave no formato: xx;yy;zz... e retorna o campo indicado.
  'Por exemplo: funDecodificarChave("abc;def;123",";",0) retorna "abc"
  'Ela leu o primeiro campo (índice 0) até encontrar o caractere ";".
  '*****************************************************************************
  Dim XLT_TEXTO As String       'Guarada os caracteres do campo indicado
  Dim XLI_I As Integer
  Dim XLB_CONTINUA As Boolean
  Dim XLI_TAM As Integer
  
  XLI_TAM = Len(XLT_Chave)
  XLI_I = 1
  While (XLI_Campo > 0) And (XLI_I <= XLI_TAM)
    If Mid(XLT_Chave, XLI_I, 1) = XLT_Separador Then XLI_Campo = XLI_Campo - 1
    XLI_I = XLI_I + 1
  Wend
  
  XLB_CONTINUA = True
  XLT_TEXTO = ""
  While XLB_CONTINUA And (XLI_I <= XLI_TAM)
    If Mid(XLT_Chave, XLI_I, 1) <> XLT_Separador Then
      XLT_TEXTO = XLT_TEXTO & Mid(XLT_Chave, XLI_I, 1)
      XLI_I = XLI_I + 1
      XLB_CONTINUA = True
    Else
      XLB_CONTINUA = False
    End If
  Wend
  
  funDecodificarChave = XLT_TEXTO
End Function

Function funMesesAbertos(XLD_MesAtual As Date) As Variant
  '*****************************************************************************
  'Identifica os meses que ainda estão abertos e retorna
  'o primeiro mês em aberto. se todos estiverem fechado
  'retorna Null
  '*****************************************************************************
  Dim XLO_FECHMES As ADODB.Recordset
  
  Set XLO_FECHMES = Conexao.Execute( _
    "SELECT * FROM Fechamento " & _
    "WHERE fech_tx_status = 'A' " & _
    " AND fech_dt_mes < " & FunNuloData(XLD_MesAtual, NomeSgbd) & _
    " AND empr_cd_empresa = " & PCodEmpresa)
  If XLO_FECHMES.EOF Then
    funMesesAbertos = Null
  Else
    funMesesAbertos = XLO_FECHMES("fech_dt_mes").Value
  End If
  XLO_FECHMES.Close
End Function

Function funMesesExportados(XLD_MesAtual As Date) As Variant
  '*****************************************************************************
  'Identifica os meses que ainda estão abertos e retorna
  'o primeiro mês em aberto. se todos estiverem fechado
  'retorna Null
  '*****************************************************************************
  Dim XLO_FECHMES As ADODB.Recordset
  
  Set XLO_FECHMES = Conexao.Execute( _
    "SELECT * FROM ConsCONFechamento " & _
    "WHERE fech_tx_exportado = 'N' " & _
    " AND fech_dt_mes < " & FunNuloData(XLD_MesAtual, NomeSgbd) & _
    " AND empr_cd_empresa = " & PCodEmpresa)
  If XLO_FECHMES.EOF Then
    funMesesExportados = Null
  Else
    funMesesExportados = XLO_FECHMES("fech_dt_mes").Value
  End If
  XLO_FECHMES.Close
End Function


Function FunDefinirNumeroLote(Data As Date) As Integer
  '*****************************************************************************
  'Define o numero do maior Lote existente para a data do lancamento
  'Chamado qnd abre o Formulario de Lancamento e qnd Muda a Data
  '*****************************************************************************
  Dim XLO_RSLANC As New ADODB.Recordset
  Dim XLT_SQL As String
        
  XLT_SQL = _
    "SELECT Max(lanc_nr_lote) as Lanc_nr_Lote " & _
    "FROM Lancamentos " & _
    "WHERE lanc_dt_data = " & FunNuloData(Data, NomeSgbd) & " AND " & _
    " lanc_tx_origem IS NULL" & " AND " & _
    " empr_cd_empresa = " & PCodEmpresa & " AND lanc_nr_lote <> 10"
  SubQOpenRecordset XLO_RSLANC, XLT_SQL, Estatico
  
  'se o retorno do select for vazio eh pq não houve nenhum lote disponível para
  'essa data. Será criado um novo lote incrementado em 1 do lote anterior.
  'se houver retorno entao afuncao retorna o numero do maior lote para a data
  If IsNull(XLO_RSLANC("lanc_nr_Lote")) Then
    XLT_SQL = _
      "SELECT IsNull(Max(lanc_nr_lote),0) as Lanc_nr_Lote " & _
      "FROM Lancamentos " & _
      "WHERE lanc_dt_data = " & FunNuloData(Data, NomeSgbd) & " AND " & _
      " empr_cd_empresa = " & PCodEmpresa & " AND lanc_nr_lote <> 10"
    SubQOpenRecordset XLO_RSLANC, XLT_SQL, Estatico
    FunDefinirNumeroLote = XLO_RSLANC("lanc_nr_lote").Value + 1
  Else
    FunDefinirNumeroLote = XLO_RSLANC("Lanc_nr_Lote").Value
  End If
  XLO_RSLANC.Close
End Function

Function FunValidaLote(XLD_DATA As Date, XLI_LOTE As Integer) As Boolean
  '*****************************************************************************
  'Verifica se o número do lote fornecido, para a data indicada, NÃO está sendo
  'utilizado por outros sistemas.
  '*****************************************************************************
  Dim XLO_RSLANC As ADODB.Recordset
  Dim XLT_SQL As String
  
  XLT_SQL = _
    "SELECT lanc_nr_lote " & _
    "FROM Lancamentos " & _
    "WHERE lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & " AND " & _
    " lanc_nr_lote = " & XLI_LOTE & " AND " & _
    " lanc_tx_origem IS NOT NULL" & " AND " & _
    " empr_cd_empresa = " & PCodEmpresa
  SubQOpenRecordset XLO_RSLANC, XLT_SQL, Estatico
  
  If XLO_RSLANC.EOF Then
    FunValidaLote = True
  Else
    FunValidaLote = False
  End If
  XLO_RSLANC.Close
End Function

Sub subSumDebCred(ByVal XLD_DATA As Date, _
                  ByVal XLI_LOTE As Integer, _
                  XLF_CREDITO As Double, _
                  XLF_DEBITO As Double, _
                  XLF_Saldo As Double)
  'Calcula o total de créditos de de débitos para o dia e lote indicados.
  'Deve ser passada
  Dim XLO_RSLANC As ADODB.Recordset
  
  Set XLO_RSLANC = Conexao.Execute( _
    "SELECT " & _
    " Isnull(Sum(CASE WHEN plco_cd_debito IS NOT NULL THEN lanc_vl_valor END),0) SumDebito," & _
    " IsNull(Sum(CASE WHEN plco_cd_credito IS NOT NULL THEN lanc_vl_valor END),0) SumCredito " & _
    "FROM Lancamentos " & _
    "WHERE lanc_dt_data = " & FunNuloData(XLD_DATA, NomeSgbd) & _
    " AND lanc_nr_lote = " & XLI_LOTE & _
    " AND empr_cd_Empresa = " & PCodEmpresa)

  XLF_DEBITO = XLO_RSLANC("SumDebito").Value
  XLF_CREDITO = XLO_RSLANC("SumCredito").Value
  XLF_Saldo = XLF_DEBITO - XLF_CREDITO
  
  XLO_RSLANC.Close
End Sub

Sub subSumDebCredDoc(ByVal XLI_NrDoc As String, _
                      XLF_CREDITODOC As Double, _
                      XLF_DEBITODOC As Double, _
                      XLF_SaldoDOC As Double)
  'Calcula o total de créditos de de débitos por Documentos SPED.
  'Deve ser passada
  Dim XLO_RSLANC As ADODB.Recordset
  
  Set XLO_RSLANC = Conexao.Execute("SELECT " & _
    " Isnull(Sum(CASE WHEN plco_cd_Debito IS NOT NULL THEN lanc_vl_valor END),0) SumDebito," & _
    " IsNull(Sum(CASE WHEN plco_cd_Credito IS NOT NULL THEN lanc_vl_valor END),0) SumCredito " & _
    "FROM ConsCONLanc " & _
    "WHERE Documento = '" & XLI_NrDoc & "'" & _
    " AND empr_cd_empresa = " & PCodEmpresa)

  XLF_CREDITODOC = XLO_RSLANC("SumCredito").Value
  XLF_DEBITODOC = XLO_RSLANC("SumDebito").Value
  XLF_SaldoDOC = XLF_DEBITODOC - XLF_CREDITODOC
  
  XLO_RSLANC.Close
End Sub


Function FunMesAberto(XLD_MES As Date) As Boolean
  Dim XLO_RSMES As ADODB.Recordset
  
  Set XLO_RSMES = Conexao.Execute( _
    "SELECT fech_tx_status " & _
    "FROM Fechamento " & _
    "WHERE fech_dt_mes = " & FunNuloData(XLD_MES, NomeSgbd) & _
    "  AND empr_cd_empresa = " & PCodEmpresa)
  If Not XLO_RSMES.EOF Then
    If XLO_RSMES("fech_tx_status").Value = "F" Then
      FunMesAberto = False
    Else
      FunMesAberto = True
    End If
  Else
    FunMesAberto = False
  End If
  
  XLO_RSMES.Close
End Function

Function FunUltimoNumeroLote(Data As Date) As Integer
  '*****************************************************************************
  'Define o numero do maior Lote existente para a data do lancamento
  'Chamado qnd abre o Formulario de Lancamento e qnd Muda a Data
  '*****************************************************************************
  Dim XLO_RSLANC As New ADODB.Recordset
  Dim XLT_SQL As String
        
  XLT_SQL = "SELECT Max(lanc_nr_lote) as Lanc_nr_Lote " & _
              "FROM Lancamentos " & _
              "WHERE lanc_dt_data = " & FunNuloData(Data, NomeSgbd) & _
              "  AND empr_cd_empresa = " & PCodEmpresa
  SubQOpenRecordset XLO_RSLANC, XLT_SQL, Estatico
  
  'se o retorno do select for vazio eh pq não houve nenhum lancamento para
  'essa data, entao o lote vai para 0. se houver retorno entao afuncao
  'retorna o numero do maior lote para a data
  If IsNull(XLO_RSLANC("lanc_nr_Lote")) Then
    FunUltimoNumeroLote = 0
  Else
    FunUltimoNumeroLote = XLO_RSLANC("Lanc_nr_Lote").Value
  End If
  
  XLO_RSLANC.Close
End Function
