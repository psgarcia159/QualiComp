VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelCCGerencial 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Centro de Custos Gerencial"
   ClientHeight    =   1965
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7890
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1965
   ScaleWidth      =   7890
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraPeriodoIF 
      Caption         =   "Periodo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   60
      TabIndex        =   6
      Top             =   60
      Width           =   7755
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1800
         TabIndex        =   4
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   50200577
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   4920
         TabIndex        =   5
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   50200577
         CurrentDate     =   37460
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   4500
         TabIndex        =   8
         Top             =   360
         Width           =   315
      End
      Begin VB.Label LblMA 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   1200
         TabIndex        =   7
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5220
      TabIndex        =   2
      Top             =   1500
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6600
      TabIndex        =   3
      Top             =   1500
      Width           =   1215
   End
   Begin MSMask.MaskEdBox mskPcr 
      Height          =   330
      Left            =   1140
      TabIndex        =   0
      Top             =   960
      Width           =   795
      _ExtentX        =   1402
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   20
      PromptChar      =   " "
   End
   Begin MSDataListLib.DataCombo cboPcr 
      Bindings        =   "FrmRelCCGerencial.frx":0000
      Height          =   330
      Left            =   1980
      TabIndex        =   1
      Top             =   960
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   582
      _Version        =   393216
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "cere_cd_estruturado"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand cmdPcr 
      Height          =   315
      Left            =   7440
      TabIndex        =   9
      Top             =   960
      Width           =   375
      _Version        =   65536
      _ExtentX        =   661
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelCCGerencial.frx":0015
      Picture         =   "FrmRelCCGerencial.frx":0467
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   60
      Top             =   1560
      Visible         =   0   'False
      Width           =   2085
      _ExtentX        =   3678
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
      Caption         =   "DatPCR"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label lbl_ccDeb 
      Alignment       =   1  'Right Justify
      Caption         =   "Centro Custo:"
      Height          =   210
      Left            =   60
      TabIndex        =   10
      Top             =   1035
      Width           =   1035
   End
End
Attribute VB_Name = "FrmRelCCGerencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cboPcr_Change()
  If cboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = cboPcr.SelectedItem
    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
        MsgBox "O Centro de Custo deve ser analítico para ser atribuido ao débito do lançamento", vbCritical, "Centro de Custo Sintético"
        cboPcr.BoundText = mskPcr.Text
        cboPcr.SetFocus
        Exit Sub
    End If
    mskPcr.Text = cboPcr.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XLT_FILTROPERIODO, XLT_FILTROCC As String
  Dim XLI_PCR As Integer, XLT_SALDOANT As String
  Dim XLO_COMANDO As New ADODB.Command

  'VERIFICAÇÕES
  If cboPcr.Text = "" Then
    MsgBox "Você deve escolher um Centro de Custo", vbCritical, "Centro de Custo Inválido"
    cboPcr.SetFocus
    Exit Sub
  End If
  
  XLI_PCR = 0

  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "sp_CONRelCCGerencial"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With
  
  'FILTRO DO PERÍODO
  XLO_COMANDO.Parameters(1).Value = dtpInicio.Value
  XLO_COMANDO.Parameters(2).Value = dtpFim.Value
  XLT_FILTROPERIODO = "De " & dtpInicio.Value & " até " & dtpFim.Value
    
  'FILTRO CENTRO DE CUSTO
  XLO_COMANDO.Parameters(3).Value = DatPcr.Recordset("cere_cd_pcr").Value
  XLT_FILTROCC = "Centro de Custo: " & DatPcr.Recordset("cere_cd_estruturado").Value & _
    " - " & DatPcr.Recordset("cere_tx_descricao").Value
  
  'ULTIMO NÍVEL DO PLANO DE CONTAS
  XLO_COMANDO.Parameters(4).Value = pPlanoCNivel
  
  'FILTRO EMPRESA
  XLO_COMANDO.Parameters(5).Value = PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelCCGerencial.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FiltroCC").Text = Chr(34) & XLT_FILTROCC & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
End Sub

Private Sub cmdPcr_Click()
  cboPcr.Text = ""
  mskPcr.PromptInclude = False
  mskPcr.Text = ""
  mskPcr.PromptInclude = True
End Sub

Private Sub Form_Load()
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  dtpInicio.Value = XGD_MESATUAL
  dtpFim.Value = DateAdd("m", 1, XGD_MESATUAL) - 1
  mskPcr.Mask = pPCRmascara
End Sub

Private Sub mskPcr_GotFocus()
  Call subSelecionaMSK(mskPcr)
End Sub

Private Sub mskPcr_LostFocus()
  mskPcr.PromptInclude = False
  If mskPcr.Text = "" Then
    cboPcr.Text = ""
  Else
    mskPcr.PromptInclude = True
    cboPcr.BoundText = mskPcr.Text
    If cboPcr.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        If mskPcr.Visible = True Then mskPcr.SetFocus
    End If
  End If
  mskPcr.PromptInclude = True
End Sub

Private Function FunSqlRelatorio(XLT_SALDOANT As String, XLT_SELECAO As String, XLI_PCR As Integer, XLI_ULTNIVEL As Integer) As String
  Dim XLT_SQL As String
  
  XLT_SQL = _
    "SELECT " & _
    " PlanoContas.plco_cd_Estruturado," & _
    " PlanoContas.plco_cd_CodReduzido," & _
    " PlanoContas.plco_tx_DescContabil," & _
    " PlanoContas.plco_tx_Tipo," & _
    " PlanoContas.plco_nr_TamNivel," & _
    " PlanoContas.plco_cd_UltNivel," & _
    " PlanoContas.plco_cd_Conta," & _
    " PlanoContas.empr_cd_Empresa," & _
    " PlanoContas.natu_cd_natureza," & _
    " CentroResultados.cere_cd_pcr," & _
    " CentroResultados.cere_tx_descricao,"
  
'  XLT_SQL = XLT_SQL & _
'    " (SELECT IsNull(Sum(ConsCONDebCred.Debito), 0)" & _
'    "   FROM ConsCONDebCred" & _
'    "   WHERE ConsCONDebCred.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'    "     AND ConsCONDebCred.empr_cd_empresa = " & PCodEmpresa & XLT_SALDOANT & _
'    "     AND (ConsCONDebCred.cere_cd_PcrDebitar = " & XLI_PCR & _
'    "       OR ConsCONDebCred.cere_cd_PcrCreditar = " & XLI_PCR & ")" & _
'    " ) AS DebitoAnt,"

'  XLT_SQL = XLT_SQL & _
'    " (SELECT IsNull(Sum(ConsCONDebCred.Credito), 0)" & _
'    "   FROM ConsCONDebCred" & _
'    "   WHERE ConsCONDebCred.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'    "     AND ConsCONDebCred.empr_cd_empresa = " & PCodEmpresa & XLT_SALDOANT & _
'    "     AND (ConsCONDebCred.cere_cd_PcrDebitar = " & XLI_PCR & _
'    "       OR ConsCONDebCred.cere_cd_PcrCreditar = " & XLI_PCR & ")" & _
'    " ) AS CreditoAnt,"

'  XLT_SQL = XLT_SQL & _
'    " (SELECT IsNull(Sum(ConsCONDebCred.Debito), 0)" & _
'    "   FROM ConsCONDebCred" & _
'    "   WHERE ConsCONDebCred.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'    "     AND ConsCONDebCred.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
'    "     AND (ConsCONDebCred.cere_cd_PcrDebitar = " & XLI_PCR & _
'    "       OR ConsCONDebCred.cere_cd_PcrCreditar = " & XLI_PCR & ")" & _
'    " ) AS Debito,"
  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONDebCred.Debito), 0)" & _
    "   FROM ConsCONDebCred" & _
    "   WHERE ConsCONDebCred.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
    "     AND ConsCONDebCred.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
    "     AND ConsCONDebCred.cere_cd_PcrDebitar = " & XLI_PCR & _
    " ) AS Debito,"
  
'  XLT_SQL = XLT_SQL & _
'    " (SELECT IsNull(Sum(ConsCONDebCred.Credito), 0)" & _
'    "   FROM ConsCONDebCred" & _
'    "   WHERE ConsCONDebCred.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
'    "     AND ConsCONDebCred.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
'    "     AND (ConsCONDebCred.cere_cd_PcrDebitar = " & XLI_PCR & _
'    "       OR ConsCONDebCred.cere_cd_PcrCreditar = " & XLI_PCR & ")" & _
'    " ) AS Credito "
  XLT_SQL = XLT_SQL & _
    " (SELECT IsNull(Sum(ConsCONDebCred.Credito), 0)" & _
    "   FROM ConsCONDebCred" & _
    "   WHERE ConsCONDebCred.plco_cd_EstrutSM LIKE (PlanoContas.plco_cd_EstrutSM + '%')" & _
    "     AND ConsCONDebCred.empr_cd_empresa = " & PCodEmpresa & XLT_SELECAO & _
    "     AND ConsCONDebCred.cere_cd_PcrCreditar = " & XLI_PCR & _
    " ) AS Credito "

  XLT_SQL = XLT_SQL & _
    "FROM PlanoContas, CentroResultados " & _
    "WHERE PlanoContas.empr_cd_empresa = " & PCodEmpresa & _
    "  AND PlanoContas.plco_cd_ultnivel >= " & (XLI_ULTNIVEL - 1) & _
    "  AND (PlanoContas.natu_cd_natureza = 3 OR PlanoContas.natu_cd_natureza = 4)" & _
    "  AND CentroResultadoS.cere_cd_pcr = " & XLI_PCR & " " & _
    "ORDER BY plco_cd_estruturado"

  FunSqlRelatorio = XLT_SQL
End Function
