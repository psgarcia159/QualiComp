VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelPrcVendaForn 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Preço de Venda dos Fornecedores"
   ClientHeight    =   3225
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5820
   Icon            =   "FrmRelPrcVendaForn.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3225
   ScaleWidth      =   5820
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdLimparCat 
      Height          =   285
      Left            =   5280
      Picture         =   "FrmRelPrcVendaForn.frx":2AFA
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   2280
      Width           =   315
   End
   Begin VB.Frame Frame2 
      Caption         =   " Período da Cotação: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   5595
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1020
         TabIndex        =   11
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   60162049
         CurrentDate     =   37520
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3540
         TabIndex        =   12
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   60162049
         CurrentDate     =   37520
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2820
         TabIndex        =   14
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   300
         TabIndex        =   13
         Top             =   480
         Width           =   615
      End
   End
   Begin MSAdodcLib.Adodc datMaterial 
      Height          =   330
      Left            =   1680
      Top             =   1920
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc datFornecedor 
      Height          =   330
      Left            =   1680
      Top             =   1560
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CommandButton cmdLimparMat 
      Height          =   285
      Left            =   5280
      Picture         =   "FrmRelPrcVendaForn.frx":2BFC
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1920
      Width           =   315
   End
   Begin VB.CommandButton cmdLimparForn 
      Height          =   285
      Left            =   5280
      Picture         =   "FrmRelPrcVendaForn.frx":2CFE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1560
      Width           =   315
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4500
      TabIndex        =   2
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   2760
      Width           =   1215
   End
   Begin VB.TextBox edtPedido 
      Height          =   315
      Left            =   1320
      TabIndex        =   0
      Top             =   1140
      Width           =   1215
   End
   Begin MSDataListLib.DataCombo cboFornecedor 
      Bindings        =   "FrmRelPrcVendaForn.frx":2E00
      Height          =   315
      Left            =   1320
      TabIndex        =   5
      Top             =   1560
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "focl_tx_Fantasia"
      BoundColumn     =   "focl_cd_FornCli"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSDataListLib.DataCombo cboMaterial 
      Bindings        =   "FrmRelPrcVendaForn.frx":2E1C
      Height          =   315
      Left            =   1320
      TabIndex        =   8
      Top             =   1920
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "mate_tx_nomegenerico"
      BoundColumn     =   "mate_cd_reduzido"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc datCategoria 
      Height          =   330
      Left            =   1680
      Top             =   2280
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo cboCategoria 
      Bindings        =   "FrmRelPrcVendaForn.frx":2E36
      Height          =   315
      Left            =   1320
      TabIndex        =   16
      Top             =   2280
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "DESCCAT"
      BoundColumn     =   "cate_cd_estruturado"
      Text            =   ""
   End
   Begin VB.Label lblCategoria 
      Alignment       =   1  'Right Justify
      Caption         =   "Categoria:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   300
      TabIndex        =   17
      Top             =   2400
      Width           =   975
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Material:"
      Height          =   195
      Left            =   60
      TabIndex        =   9
      Top             =   1980
      Width           =   1215
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   195
      Left            =   60
      TabIndex        =   6
      Top             =   1620
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Nr. do Pedido:"
      Height          =   195
      Left            =   60
      TabIndex        =   3
      Top             =   1260
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelPrcVendaForn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroPedido As String, FiltroFornecedor As String, FiltroMaterial As String, _
    FiltroPeriodo As String, FiltroCategoria As String
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  FiltroPeriodo = "Período: Geral"
  FiltroFornecedor = "Fornecedor: Geral"
  FiltroMaterial = "Material: Geral"
  FiltroPedido = "Pedido: Geral"
  FiltroCategoria = "Categoria: Geral"

  
  'Período da Solicitação
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "fope_dt_cotacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "fope_dt_cotacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "fope_dt_cotacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
      "' AND fope_dt_cotacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período: De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
      Format(dtpFim.Value, "dd/mm/yyyy")
  End If
  
  'Pedido
  If edtPedido.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "pedi_cd_pedido = " & edtPedido.Text
    XGT_CONJUNCAO = " AND "
    FiltroPedido = "Número do pedido: " & edtPedido.Text
  End If
  
  'Fornecedor
  If cboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "focl_cd_forncli = " & cboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroFornecedor = "Fornecedor: " & cboFornecedor.Text
  End If
  
  'Material
  If cboMaterial.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "mate_cd_reduzido = " & cboMaterial.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroMaterial = "Material: " & cboMaterial.Text
  End If
  
  'Categoria
  If cboCategoria.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cate_cd_estruturado LIKE '" & _
      Left(cboCategoria.BoundText, datCategoria.Recordset("cate_nr_tamnivel").Value) & "%'"
    XGT_CONJUNCAO = " AND "
    FiltroCategoria = "Categoria: " & datCategoria.Recordset("cate_cd_estruturado").Value & _
      " - " & datCategoria.Recordset("cate_tx_descricao").Value
  End If
  
  'Empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelPrecoVenda WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros para serem impressos", vbCritical, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelPrecoVendaForn.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    .GetItemByName("FiltroPedido").Text = Chr(34) & FiltroPedido & Chr(34)
    .GetItemByName("FiltroFornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
    .GetItemByName("FiltroMaterial").Text = Chr(34) & FiltroMaterial & Chr(34)
    .GetItemByName("FiltroCategoria").Text = Chr(34) & FiltroCategoria & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub cmdLimparCat_Click()
  cboCategoria.BoundText = ""
End Sub

Private Sub cmdLimparForn_Click()
  cboFornecedor.BoundText = ""
End Sub

Private Sub cmdLimparMat_Click()
  cboMaterial.BoundText = ""
End Sub

Private Sub edtPedido_LostFocus()
  Dim XGO_rsPedido As ADODB.Recordset
  Dim XLT_SQL As String
  
  If edtPedido.Text = "" Then Exit Sub
  If IsNumeric(edtPedido.Text) Then
    XLT_SQL = "SELECT pedi_cd_pedido, pedi_dt_elaboracao, func_tx_nome " & _
      "FROM Pedidos " & _
      "  INNER JOIN Funcionarios " & _
      "  ON (Funcionarios.func_cd_operador = Pedidos.func_cd_comprador) " & _
      "WHERE pedi_cd_pedido = " & edtPedido.Text
    SubQOpenRecordset XGO_rsPedido, XLT_SQL, Estatico
    If XGO_rsPedido.EOF Then
      MsgBox "Não existe pedido com este número.", _
        vbCritical, "Pedido inválido"
      edtPedido.SetFocus
      Exit Sub
    End If
  Else
    MsgBox "O número digitado não é válido", vbCritical, "Erro"
    edtPedido.SetFocus
    Exit Sub
  End If
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  Call subCentralizaFormulario(Formulario)
  
  subConectarControleDadosNV datFornecedor, _
    "SELECT focl_cd_FornCli, focl_tx_Fantasia " & _
    "FROM FornClientes " & _
    "WHERE focl_tx_Tipo <> 'F' ORDER BY focl_tx_Fantasia", Estatico
  subConectarControleDadosNV datMaterial, _
    "SELECT mate_cd_reduzido, mate_tx_nomegenerico " & _
    "FROM Materiais ORDER BY mate_tx_nomegenerico", Estatico
  subConectarControleDadosNV datCategoria, _
    "SELECT cate_tx_descricao, cate_cd_estruturado, cate_nr_tamnivel, cate_cd_estruturado + ' - ' + cate_tx_descricao as DESCCAT FROM Categorias ORDER BY DESCCAT", Estatico
  
  dtpInicio.Value = DateAdd("m", -1, Now)
  dtpFim.Value = Now
End Sub

