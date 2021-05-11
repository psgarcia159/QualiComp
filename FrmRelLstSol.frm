VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelLstSol 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lista de Solicitações de Compra"
   ClientHeight    =   2910
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6045
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelLstSol.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2910
   ScaleWidth      =   6045
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatSolicitante 
      Height          =   330
      Left            =   60
      Top             =   2460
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
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4740
      TabIndex        =   6
      Top             =   2460
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   3360
      TabIndex        =   5
      Top             =   2460
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel3 
      Align           =   1  'Align Top
      Height          =   495
      Left            =   0
      TabIndex        =   16
      Top             =   1845
      Width           =   6045
      _Version        =   65536
      _ExtentX        =   10663
      _ExtentY        =   873
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CheckBox chkNAutorizadas 
         Caption         =   "Não Autorizadas"
         Height          =   255
         Left            =   3120
         TabIndex        =   4
         Top             =   120
         Value           =   1  'Checked
         Width           =   1575
      End
      Begin VB.CheckBox chkAutorizadas 
         Caption         =   "Autorizadas"
         Height          =   255
         Left            =   1740
         TabIndex        =   3
         Top             =   120
         Value           =   1  'Checked
         Width           =   1215
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Status:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   720
         TabIndex        =   17
         Top             =   180
         Width           =   915
      End
   End
   Begin Threed.SSPanel SSPanel2 
      Align           =   1  'Align Top
      Height          =   930
      Left            =   0
      TabIndex        =   13
      Top             =   915
      Width           =   6045
      _Version        =   65536
      _ExtentX        =   10663
      _ExtentY        =   1640
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CommandButton btnLimparCC 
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
         Left            =   5520
         Picture         =   "FrmRelLstSol.frx":2AFA
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton btnLimparSol 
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
         Left            =   5520
         Picture         =   "FrmRelLstSol.frx":2BFC
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   120
         Width           =   375
      End
      Begin MSDataListLib.DataCombo cboCC 
         Bindings        =   "FrmRelLstSol.frx":2CFE
         Height          =   315
         Left            =   1740
         TabIndex        =   2
         Top             =   480
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "cere_tx_Descricao"
         BoundColumn     =   "cere_cd_Pcr"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo cboSolicitante 
         Bindings        =   "FrmRelLstSol.frx":2D12
         Height          =   315
         Left            =   1740
         TabIndex        =   18
         Top             =   120
         Width           =   3795
         _ExtentX        =   6694
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "func_tx_nome"
         BoundColumn     =   "func_cd_operador"
         Text            =   ""
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Centro de Custo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   15
         Top             =   540
         Width           =   1455
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Solicitante:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   14
         Top             =   240
         Width           =   1455
      End
   End
   Begin Threed.SSPanel SSPanel1 
      Align           =   1  'Align Top
      Height          =   915
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   6045
      _Version        =   65536
      _ExtentX        =   10663
      _ExtentY        =   1614
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1260
         TabIndex        =   0
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   60293121
         CurrentDate     =   37520
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3780
         TabIndex        =   1
         Top             =   420
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   60293121
         CurrentDate     =   37520
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   3060
         TabIndex        =   12
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   540
         TabIndex        =   11
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Período da Solicitação:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   180
         TabIndex        =   10
         Top             =   120
         Width           =   2235
      End
   End
   Begin MSAdodcLib.Adodc DatCC 
      Height          =   330
      Left            =   1560
      Top             =   2460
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
End
Attribute VB_Name = "FrmRelLstSol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnLimparCC_Click()
  cboCC.Text = ""
End Sub

Private Sub btnLimparSol_Click()
  cboSolicitante.Text = ""
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroData, FiltroSolicitante, FiltroCC, FiltroStatus As String
  
  FiltroData = "Período: Geral"
  FiltroSolicitante = "Solicitante: Geral"
  FiltroCC = "Centro de Custo: Geral"
  FiltroStatus = "Status: Geral"

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período da Solicitação
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "soli_dt_solicitacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "soli_dt_solicitacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "soli_dt_solicitacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
      "' AND soli_dt_solicitacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroData = "Período: De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
      Format(dtpFim.Value, "dd/mm/yyyy")
  End If
  
  'Solicitante
  If cboSolicitante.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "func_cd_solicitante = " & cboSolicitante.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroSolicitante = "Solicitante: " & cboSolicitante.Text
  End If
  
  'Centro de Custo
  If cboCC.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "cere_cd_pcr = " & cboCC.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroCC = "Centro de Custo: " & cboCC.Text
  End If
  
  'Status
  If chkAutorizadas.Value = 0 And chkNAutorizadas = 0 Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "CODSTATUS = " & 1
    XGT_CONJUNCAO = " AND "
    FiltroStatus = "Status: Solicitações Emitidas"
  ElseIf chkAutorizadas.Value = 0 And chkNAutorizadas.Value = 1 Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "CODSTATUS = " & 2
    XGT_CONJUNCAO = " AND "
    FiltroStatus = "Status: Solicitações Não Autorizadas"
  ElseIf chkAutorizadas.Value = 1 And chkNAutorizadas.Value = 0 Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "CODSTATUS <> " & 2
    XGT_CONJUNCAO = " AND "
    FiltroStatus = "Status: Solicitações Autorizadas"
  End If
  
  'Empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMSolicitacoes WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\ListaSolicitacoes.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroData").Text = Chr(34) & FiltroData & Chr(34)
    .GetItemByName("FiltroSolicitante").Text = Chr(34) & FiltroSolicitante & Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) & FiltroCC & Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    Call subCentralizaFormulario(Formulario)
  
  subConectarControleDadosNV DatSolicitante, _
    "SELECT func_cd_operador, func_tx_nome FROM Funcionarios ORDER BY func_tx_nome", Estatico
  subConectarControleDadosNV DatCC, _
    "SELECT cere_cd_Pcr, cere_tx_Descricao FROM CentroResultados WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_tx_Descricao", Estatico

  dtpInicio.Value = DateAdd("m", -1, Now)
  dtpFim.Value = Now
End Sub
