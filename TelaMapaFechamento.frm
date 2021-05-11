VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form TelaMapaFechamento 
   Caption         =   "Mapa de Fechamento"
   ClientHeight    =   3825
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6735
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "TelaMapaFechamento.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   3825
   ScaleWidth      =   6735
   Begin Threed.SSPanel SSPanel1 
      Align           =   2  'Align Bottom
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   3210
      Width           =   6735
      _Version        =   65536
      _ExtentX        =   11880
      _ExtentY        =   1085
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
      Begin VB.CommandButton cmdLancamentos 
         Caption         =   "&Lançamentos"
         Height          =   375
         Left            =   180
         TabIndex        =   4
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdFecharMes 
         Caption         =   "Fechar &Mês"
         Enabled         =   0   'False
         Height          =   375
         Left            =   1500
         TabIndex        =   3
         Top             =   120
         Width           =   1215
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Sair"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5400
         TabIndex        =   2
         Top             =   120
         Width           =   1215
      End
   End
   Begin CRVIEWERLibCtl.CRViewer crvMapa 
      Height          =   3195
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   6735
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   0   'False
      EnableProgressControl=   0   'False
      EnableSearchControl=   0   'False
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   0   'False
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   0   'False
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "TelaMapaFechamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFO_RSMAPA As ADODB.Recordset

Private Sub cmdFechar_Click()
  Unload Me
End Sub

Private Sub cmdFecharMes_Click()
  Dim XLD_MES As Variant
  Dim XLT_MESEXTENSO As String
  
  If Not FunVerifica_Permissao("FecharMes", "1") Then Exit Sub
  
  XLD_MES = funMesesAbertos(XGD_MESMAPA)

  If IsNull(XLD_MES) Then
    XLT_MESEXTENSO = FunMesExtenso(Month(XGD_MESMAPA))
    If MsgBox("Tem certeza que deseja fechar o mês de " & XLT_MESEXTENSO & _
      " de " & Year(XGD_MESMAPA) & "?", vbQuestion + vbYesNo, "Fechar Mês") = vbYes Then
      SubFecharMes XGD_MESMAPA
      subDefinirMesAtual
      Unload Me
    End If
  Else
    MsgBox "O mês " & Format(XLD_MES, "mm/yyyy") & " ainda está em aberto." & Chr(13) & _
      "Não é possível fechar o mês atual com meses anteriores em aberto.", vbCritical, "Meses Abertos"
  End If
End Sub

Private Sub cmdLancamentos_Click()
  If Not FunVerifica_Permissao("TelaLancamentos", "1") Then Exit Sub
  TelaLancamentos.Show
End Sub



Private Sub Form_Load()
  Me.MousePointer = vbHourglass
  
  'Posiciona o formulário
  Me.Left = 0
  Me.Top = 0
  Me.Width = MdiPrincipal.ScaleWidth
  Me.Height = MdiPrincipal.ScaleHeight
  
  If funCarregaMapa Then subHabDesabBotoes

  Me.MousePointer = vbDefault
End Sub

Private Sub Form_Resize()
  If (Me.Width >= 6855) And (Me.Height >= 4230) Then
    crvMapa.Width = Me.ScaleWidth
    crvMapa.Height = Me.ScaleHeight - SSPanel1.Height
    cmdFechar.Left = Me.Width - cmdFechar.Width - 240
  Else
    If Me.Width < 6855 Then
      Me.Width = 6855
    Else
      Me.Height = 4230
    End If
  End If
End Sub

Private Sub subHabDesabBotoes()
  Dim Continua As Boolean 'Indica se deve continuar dentro do loop
  Dim Confere As Boolean  'Indica se os créditos batem com os débitos
  Dim XLO_RSMES As ADODB.Recordset  'Recordset usado para verificar se o mês já está fechado ou não
  
  Set XLO_RSMES = Conexao.Execute( _
    "SELECT * FROM Fechamento WHERE fech_dt_mes = " & FunNuloData(XGD_MESMAPA, NomeSgbd) & _
    " AND empr_cd_empresa = " & PCodEmpresa)
  If XLO_RSMES("fech_tx_status").Value = "F" Then
    cmdFecharMes.Enabled = False
  Else
    'Verifica se os débitos batem com os créditos
    Confere = True
    Continua = True
    XFO_RSMAPA.MoveFirst
    While (Not XFO_RSMAPA.EOF) And Continua
      If XFO_RSMAPA("vldebito").Value <> XFO_RSMAPA("vlcredito").Value Then
        Continua = False
        Confere = False
      Else
        Continua = True
      End If
      XFO_RSMAPA.MoveNext
    Wend
    cmdFecharMes.Enabled = Confere
  End If
End Sub

Private Function funCarregaMapa() As Boolean
  Dim XLP_IMPRESSORA As Printer
  
  'Abre o recordset com os lançamentos do mês atual
  Set XFO_RSMAPA = Conexao.Execute( _
    "SELECT * FROM ConsCONRelMapa " & _
    "WHERE lanc_dt_data >= " & FunNuloData(XGD_MESMAPA, NomeSgbd) & _
    " AND lanc_dt_data < " & FunNuloData(DateAdd("m", 1, XGD_MESMAPA), NomeSgbd) & _
    " AND empr_cd_empresa = " & PCodEmpresa)
  
  'Verifica se o recordset possui registros
  If XFO_RSMAPA.EOF Then
    MsgBox "Não existem lançamentos cadastrados para o mês de " & XGD_MESMAPA & _
      Chr(13) & "Não é possível gerar o mapa de fechamento.", vbCritical, "Erro"
    cmdFecharMes.Enabled = False
    funCarregaMapa = False
    Exit Function
  End If
  
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelMapaFechamento.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XFO_RSMAPA
  
  'Ativa o Relatório
  XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = PCodEmpresa
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  
  'Configura a página de acordo com as configurações da impressora atual
  Set XLP_IMPRESSORA = Printer
  If XLP_IMPRESSORA.PaperSize = vbPRPSA4 Then
      XGR_RELATORIO.PaperSize = crPaperA4
      If XGR_RELATORIO.PaperOrientation = crLandscape Then
          XGR_RELATORIO.LeftMargin = XGR_RELATORIO.LeftMargin + 567
      Else
          XGR_RELATORIO.RightMargin = XGR_RELATORIO.RightMargin - 283
          XGR_RELATORIO.LeftMargin = XGR_RELATORIO.LeftMargin - 141
      End If
  Else
      XGR_RELATORIO.PaperSize = crPaperLetter
  End If
  
  'Coloca o relatório no componente para visualização
  crvMapa.ReportSource = XGR_RELATORIO
  crvMapa.ViewReport
  
  funCarregaMapa = True
End Function

