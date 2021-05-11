VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelHistAquisMat 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Histórico de Aquisição de Materiais"
   ClientHeight    =   2895
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5835
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelHistAquisMat.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   5835
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc datFornecedor 
      Height          =   330
      Left            =   1920
      Top             =   1200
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
      Picture         =   "FrmRelHistAquisMat.frx":2AFA
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   1200
      Width           =   315
   End
   Begin MSAdodcLib.Adodc datMaterial 
      Height          =   330
      Left            =   1920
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
      CommandType     =   8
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
   Begin MSAdodcLib.Adodc datCC 
      Height          =   330
      Left            =   1920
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
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   4500
      TabIndex        =   5
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3120
      TabIndex        =   4
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelHistAquisMat.frx":2BFC
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1920
      Width           =   315
   End
   Begin VB.CommandButton btnLimparSol 
      Height          =   285
      Left            =   5340
      Picture         =   "FrmRelHistAquisMat.frx":2CFE
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1560
      Width           =   315
   End
   Begin VB.Frame Frame1 
      Caption         =   "Período de Aquisição do Material:"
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
      Left            =   120
      TabIndex        =   8
      Top             =   60
      Width           =   5595
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1020
         TabIndex        =   0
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
         TabIndex        =   1
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   60162049
         CurrentDate     =   37520
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   300
         TabIndex        =   10
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2820
         TabIndex        =   9
         Top             =   480
         Width           =   615
      End
   End
   Begin MSDataListLib.DataCombo cboCC 
      Bindings        =   "FrmRelHistAquisMat.frx":2E00
      Height          =   315
      Left            =   1680
      TabIndex        =   2
      Top             =   1560
      Width           =   3675
      _ExtentX        =   6482
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "cere_tx_Descricao"
      BoundColumn     =   "cere_cd_Pcr"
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
      Bindings        =   "FrmRelHistAquisMat.frx":2E14
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Top             =   1920
      Width           =   3675
      _ExtentX        =   6482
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
   Begin MSDataListLib.DataCombo cboFornecedor 
      Bindings        =   "FrmRelHistAquisMat.frx":2E2E
      Height          =   315
      Left            =   1680
      TabIndex        =   14
      Top             =   1200
      Width           =   3675
      _ExtentX        =   6482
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
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
      Height          =   195
      Left            =   60
      TabIndex        =   15
      Top             =   1260
      Width           =   1515
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Material:"
      Height          =   195
      Left            =   60
      TabIndex        =   12
      Top             =   1980
      Width           =   1515
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro de Custo:"
      Height          =   195
      Left            =   60
      TabIndex        =   11
      Top             =   1680
      Width           =   1515
   End
End
Attribute VB_Name = "FrmRelHistAquisMat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnLimparSol_Click()
  cboCC.Text = ""
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroData As String, FiltroCC As String, FiltroMaterial As String, _
    FiltroFornecedor As String
  
  FiltroData = "Período de Recebimento: Geral"
  FiltroCC = "Centro de Custo: Geral"
  FiltroMaterial = "Material: Geral"
  FiltroFornecedor = "Fornecedor: Geral"

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período da Aquisição
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "reaf_dt_recebimento >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período de Recebimento: A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "reaf_dt_recebimento <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período de Recebimento: Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "reaf_dt_recebimento >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
      "' AND reaf_dt_recebimento <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período de Recebimento: De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
      Format(dtpFim.Value, "dd/mm/yyyy")
  End If
  
  'Centro de Custo
  If cboCC.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "cere_cd_pcr = " & cboCC.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroCC = "Centro de Custo: " & cboCC.Text
  End If
  
  'Material
  If cboMaterial.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "mate_cd_reduzido = " & cboMaterial.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroMaterial = "Material: " & cboMaterial.Text
  End If
  
  'Fornecedor
  If cboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "focl_cd_forncli = " & cboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroEmitente = "Fornecedor: " & cboFornecedor.Text
  End If
  
  'Materiais recebidos
'  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "reaf_dt_recebimento IS NOT NULL"
'  XGT_CONJUNCAO = " AND "
  
  'Empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelRecebMateriais WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelHistoricoAquisMaterial.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroData").Text = Chr(34) & FiltroData & Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) & FiltroCC & Chr(34)
    .GetItemByName("FiltroMaterial").Text = Chr(34) & FiltroMaterial & Chr(34)
    .GetItemByName("FiltroFornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub Command1_Click()
  cboFornecedor.Text = ""
End Sub

Private Sub Command2_Click()
  cboMaterial.Text = ""
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    Call subCentralizaFormulario(Formulario)
  dtpInicio.Value = Date - 30
  dtpFim.Value = Date
  
  subConectarControleDadosNV datCC, _
    "SELECT cere_cd_Pcr, cere_tx_Descricao " & _
    "FROM CentroResultados " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_tx_Descricao", _
    Estatico
  subConectarControleDadosNV datFornecedor, _
    "SELECT focl_cd_FornCli, focl_tx_Fantasia " & _
    "FROM FornClientes " & _
    "WHERE focl_tx_Tipo <> 'F' ORDER BY focl_tx_Fantasia", _
    Estatico
  subConectarControleDadosNV datMaterial, _
    "SELECT mate_cd_reduzido, mate_tx_nomegenerico " & _
    "FROM Materiais ORDER BY mate_tx_nomegenerico", _
    Estatico
End Sub
