VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelPendForn 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pendências por Fornecedor"
   ClientHeight    =   1095
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5850
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelPendForn.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1095
   ScaleWidth      =   5850
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4500
      TabIndex        =   2
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3120
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelPendForn.frx":2AFA
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   120
      Width           =   375
   End
   Begin MSDataListLib.DataCombo cboFornecedor 
      Bindings        =   "FrmRelPendForn.frx":2BFC
      Height          =   315
      Left            =   1140
      TabIndex        =   0
      Top             =   120
      Width           =   4215
      _ExtentX        =   7435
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
   Begin MSAdodcLib.Adodc datFornecedor 
      Height          =   330
      Left            =   120
      Top             =   540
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
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   195
      Left            =   60
      TabIndex        =   4
      Top             =   180
      Width           =   1035
   End
End
Attribute VB_Name = "FrmRelPendForn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroFornecedor As String
  
  FiltroFornecedor = "Fornecedor: Geral"
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Fornecedor
  If cboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "focl_cd_forncli = " & cboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroFornecedor = "Fornecedor: " & cboFornecedor.Text
  End If
  
  'Empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelPendencias WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelPendenciasForn.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroFornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub Command1_Click()
  cboFornecedor.Text = ""
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    Call subCentralizaFormulario(Formulario)
  
  subConectarControleDadosNV datFornecedor, _
    "SELECT focl_cd_FornCli, focl_tx_Fantasia " & _
    "FROM FornClientes " & _
    "WHERE focl_tx_Tipo <> 'F' ORDER BY focl_tx_Fantasia", _
    Estatico
End Sub
