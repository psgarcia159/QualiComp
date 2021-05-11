VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmRelBalancetePlanoReferencial 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Balancete Analítico (Plano Referencial)"
   ClientHeight    =   4170
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   8430
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelBalancetePlanoReferencial.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4170
   ScaleWidth      =   8430
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraPeriodoMes 
      Caption         =   "Período:"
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
      Left            =   120
      TabIndex        =   5
      Top             =   100
      Width           =   8175
      Begin MSComCtl2.DTPicker dtpPeriodoIni 
         Height          =   315
         Left            =   1200
         TabIndex        =   0
         Top             =   300
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   64552963
         CurrentDate     =   37575
      End
      Begin MSComCtl2.DTPicker dtpPeriodoFim 
         Height          =   315
         Left            =   3000
         TabIndex        =   1
         Top             =   300
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "dd/MM/yyyy"
         Format          =   64552963
         CurrentDate     =   37575
      End
      Begin VB.Label lblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2580
         TabIndex        =   7
         Top             =   360
         Width           =   315
      End
      Begin VB.Label lblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   680
         TabIndex        =   6
         Top             =   360
         Width           =   435
      End
   End
   Begin VB.Frame FraContas 
      Caption         =   "Contas:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2475
      Left            =   120
      TabIndex        =   4
      Top             =   960
      Width           =   8175
      Begin VB.Frame FraMostraConta 
         Caption         =   " Mostrar Contas: "
         ForeColor       =   &H80000007&
         Height          =   675
         Left            =   2160
         TabIndex        =   10
         Top             =   1605
         Width           =   5475
         Begin VB.OptionButton OptTodas 
            Caption         =   "Todas as Contas"
            Height          =   195
            Left            =   3240
            TabIndex        =   12
            Top             =   250
            Width           =   1575
         End
         Begin VB.OptionButton OptContasSaldo 
            Caption         =   "Apenas com saldo"
            Height          =   195
            Left            =   180
            TabIndex        =   11
            Top             =   250
            Value           =   -1  'True
            Width           =   1635
         End
      End
      Begin VB.TextBox TxtNivelMax 
         Height          =   330
         Left            =   1200
         TabIndex        =   8
         Top             =   1680
         Width           =   855
      End
      Begin Threed.SSCommand cmdCC 
         Height          =   330
         Left            =   7695
         TabIndex        =   13
         Top             =   360
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelBalancetePlanoReferencial.frx":2AFA
         Picture         =   "FrmRelBalancetePlanoReferencial.frx":2F4C
      End
      Begin MSMask.MaskEdBox mskCC 
         Height          =   330
         Left            =   1200
         TabIndex        =   14
         Top             =   345
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo cboCC 
         Bindings        =   "FrmRelBalancetePlanoReferencial.frx":305E
         Height          =   330
         Left            =   2145
         TabIndex        =   15
         Top             =   360
         Width           =   5505
         _ExtentX        =   9710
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
      Begin Threed.SSCommand CmdLimparIni 
         Height          =   330
         Left            =   7695
         TabIndex        =   17
         Top             =   795
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelBalancetePlanoReferencial.frx":3072
         Picture         =   "FrmRelBalancetePlanoReferencial.frx":34C4
      End
      Begin Threed.SSCommand CmdLimparFim 
         Height          =   330
         Left            =   7695
         TabIndex        =   18
         Top             =   1215
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelBalancetePlanoReferencial.frx":35D6
         Picture         =   "FrmRelBalancetePlanoReferencial.frx":3A28
      End
      Begin MSDataListLib.DataCombo CboContasIni 
         Bindings        =   "FrmRelBalancetePlanoReferencial.frx":3B3A
         Height          =   330
         Left            =   1200
         TabIndex        =   19
         Top             =   780
         Width           =   6450
         _ExtentX        =   11377
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plcr_cd_planocontasreferencial"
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
      Begin MSDataListLib.DataCombo CboContasFim 
         Bindings        =   "FrmRelBalancetePlanoReferencial.frx":3B54
         Height          =   330
         Left            =   1200
         TabIndex        =   22
         Top             =   1215
         Width           =   6450
         _ExtentX        =   11377
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plcr_cd_planocontasreferencial"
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
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Inicial:"
         Height          =   195
         Left            =   105
         TabIndex        =   21
         Top             =   825
         Width           =   1005
      End
      Begin VB.Label LblContaPL 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Final:"
         Height          =   195
         Left            =   195
         TabIndex        =   20
         Top             =   1280
         Width           =   915
      End
      Begin VB.Label lblCC 
         Alignment       =   1  'Right Justify
         Caption         =   "C. de Custo:"
         Height          =   195
         Left            =   105
         TabIndex        =   16
         Top             =   400
         Width           =   1005
      End
      Begin VB.Label LblNivelMax 
         Alignment       =   1  'Right Justify
         Caption         =   "Nivel Máx.:"
         Height          =   195
         Left            =   195
         TabIndex        =   9
         Top             =   1725
         Width           =   900
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5760
      TabIndex        =   2
      Top             =   3600
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   7125
      TabIndex        =   3
      Top             =   3600
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc datCC 
      Height          =   330
      Left            =   120
      Top             =   3600
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      Caption         =   "datCC"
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
   Begin MSAdodcLib.Adodc DatContaFim 
      Height          =   330
      Left            =   3240
      Top             =   3600
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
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
      Caption         =   "DatContaFim"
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
   Begin MSAdodcLib.Adodc DatContaIni 
      Height          =   330
      Left            =   1560
      Top             =   3600
      Visible         =   0   'False
      Width           =   1575
      _ExtentX        =   2778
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
      Caption         =   "DatContaIni"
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
End
Attribute VB_Name = "FrmRelBalancetePlanoReferencial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cboCC_Change()
  If cboCC.Text <> "" Then
    datCC.Recordset.Bookmark = cboCC.SelectedItem
    If datCC.Recordset.Fields("cere_tx_tipo").Value <> "A" Then
      MsgBox "O Centro de Custo deve ser analítico", vbCritical, "Centro de Custo"
      mskCC.SetFocus
      Exit Sub
    End If
    mskCC.Text = cboCC.BoundText
  End If
End Sub
Private Sub cmdCC_Click()
  cboCC.BoundText = 0
  cboCC.Text = ""
  mskCC.PromptInclude = False
  mskCC.Text = ""
  mskCC.PromptInclude = True
End Sub

Private Sub Form_Load()
  
    subConectarControleDados datCC, "SELECT * FROM ConsGENCRCombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    subConectarControleDados DatContaIni, "SELECT *, SUBSTRING(plcr_tx_codigoestruturado + REPLICATE(' ',20), 1, 20) + plcr_tx_descricao desccombo FROM PlanoContasReferencial WHERE plcr_tx_modelo = 'ECD' ORDER BY plcr_tx_codigoestruturado", Estatico
    subConectarControleDados DatContaFim, "SELECT *, SUBSTRING(plcr_tx_codigoestruturado + REPLICATE(' ',20), 1, 20) + plcr_tx_descricao desccombo FROM PlanoContasReferencial WHERE plcr_tx_modelo = 'ECD' ORDER BY plcr_tx_codigoestruturado", Estatico
    
    dtpPeriodoIni.Value = XGD_MESATUAL
    dtpPeriodoFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
    mskCC.Mask = pPCRmascara
End Sub

Private Sub CboContasFim_Change()
  If CboContasFim.Text <> "" Then
    DatContaFim.Recordset.Bookmark = CboContasFim.SelectedItem
  End If
End Sub
Private Sub CboContasIni_Change()
  If CboContasIni.Text <> "" Then
    DatContaIni.Recordset.Bookmark = CboContasIni.SelectedItem
  End If
End Sub
Private Sub cmdCancelar_Click()
  Unload Me
End Sub
Private Sub CmdImprimir_Click()
  Me.MousePointer = vbHourglass
  
  Dim XLT_FILTROPERIODO, XLT_FiltroContas As String, XLT_FILTROCC As String
  Dim XLT_SELSALDOANT As String, XLT_SELPLCO As String
  Dim XLD_DATAINI, XLD_DATAFIM As Date
  Dim XLO_COMANDO As New ADODB.Command
  
  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "sp_CONRelRazaoAnaliticoPlanoReferencial"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With

  'FILTRO DO PERÍODO
  XLD_DATAINI = Format(dtpPeriodoIni.Value, "dd/MM/yyyy")
  XLD_DATAFIM = Format(dtpPeriodoFim.Value, "dd/MM/yyyy")

  XLO_COMANDO.Parameters(1).Value = XLD_DATAINI
  XLO_COMANDO.Parameters(2).Value = XLD_DATAFIM
  
  XLT_FILTROPERIODO = "De " & XLD_DATAINI & " até " & XLD_DATAFIM
    
    
  'FILTRO DAS CONTAS
  If CboContasIni.BoundText <> "" Then
    XLO_COMANDO.Parameters(3).Value = DatContaIni.Recordset!plcr_tx_codigoestruturado
  Else
    XLO_COMANDO.Parameters(3).Value = "0"
  End If
  If CboContasFim.BoundText <> "" Then
    XLO_COMANDO.Parameters(4).Value = DatContaFim.Recordset!plcr_tx_codigoestruturado
  Else
    XLO_COMANDO.Parameters(4).Value = "a"
  End If
  If CboContasIni.Text <> "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Da " & DatContaIni.Recordset("plcr_tx_codigoestruturado").Value & _
      " até a " & DatContaFim.Recordset("plcr_tx_codigoestruturado").Value
  ElseIf CboContasIni.Text <> "" And CboContasFim.Text = "" Then
    XLT_FiltroContas = "A partir da " & DatContaIni.Recordset("plcr_tx_codigoestruturado").Value
  ElseIf CboContasIni.Text = "" And CboContasFim.Text <> "" Then
    XLT_FiltroContas = "Até a " & DatContaFim.Recordset("plcr_tx_codigoestruturado").Value
  Else
    XLT_FiltroContas = "Todas as contas"
  End If
  
    'FILTRO DO CENTRO DE CUSTO
  If cboCC.Text <> "" Then
    XLO_COMANDO.Parameters(5).Value = datCC.Recordset("cere_cd_pcr").Value
    XLO_COMANDO.Parameters(6).Value = datCC.Recordset("cere_cd_pcr").Value
    XLT_FILTROCC = "CENTRO DE CUSTO: " & datCC.Recordset("cere_cd_estruturado").Value & _
        " - " & datCC.Recordset("cere_tx_descricao").Value
  Else
    XLO_COMANDO.Parameters(5).Value = 0
    XLO_COMANDO.Parameters(6).Value = 999999
    XLT_FILTROCC = "CENTRO DE CUSTO: Geral"
  End If
  
  'FILTRO EMPRESA
  XLO_COMANDO.Parameters(7).Value = PCodEmpresa
  
  'FILTRO NÍVEL
  If TxtNivelMax.Text <> "" Then
    XLO_COMANDO.Parameters(8).Value = TxtNivelMax.Text
  Else
    XLO_COMANDO.Parameters(8).Value = 6
  End If
  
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
   Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBalanceteAnaliticoPlanoReferencial.rpt")

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroContas").Text = Chr(34) & XLT_FiltroContas & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FContasSSaldo").Text = OptTodas.Value
    .GetItemByName("UltNivel").Text = IIf(TxtNivelMax.Text <> "", TxtNivelMax.Text, 6)
    .GetItemByName("FiltroCR").Text = Chr(34) & XLT_FILTROCC & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
  
   Me.MousePointer = vbDefault
  
End Sub

Private Sub CmdLimparFim_Click()
  CboContasFim.BoundText = 0
  CboContasFim.Text = ""
End Sub
Private Sub CmdLimparIni_Click()
  CboContasIni.BoundText = 0
  CboContasIni.Text = ""
End Sub


Private Sub mskCC_LostFocus()
  mskCC.PromptInclude = False
  If mskCC.Text = "" Then
    cboCC.Text = ""
  Else
    mskCC.PromptInclude = True
    cboCC.BoundText = mskCC.Text
    If cboCC.Text = "" Then
        MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        mskCC.SetFocus
    End If
  End If
  mskCC.PromptInclude = True
End Sub



Private Sub TxtNivelMax_LostFocus()
  If (Not IsNumeric(TxtNivelMax.Text)) And (TxtNivelMax.Text <> "") Then
    MsgBox "Número Inválido", vbCritical, "Erro"
    TxtNivelMax.SetFocus
    Exit Sub
  End If
End Sub
