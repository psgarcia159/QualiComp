VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelControleRequisitosLegais 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Controle de Requisitos Legais"
   ClientHeight    =   2235
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8280
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelControleRequisitosLegais.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2235
   ScaleWidth      =   8280
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   7060
      TabIndex        =   3
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   5760
      TabIndex        =   2
      Top             =   1800
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel2 
      Align           =   1  'Align Top
      Height          =   1290
      Left            =   0
      TabIndex        =   10
      Top             =   435
      Width           =   8280
      _Version        =   65536
      _ExtentX        =   14605
      _ExtentY        =   2275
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
      Begin VB.CommandButton btnLimparRequisito 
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
         Left            =   7800
         Picture         =   "FrmRelControleRequisitosLegais.frx":2AFA
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   840
         Width           =   375
      End
      Begin VB.CommandButton btnLimparRamo 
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
         Left            =   7800
         Picture         =   "FrmRelControleRequisitosLegais.frx":2BFC
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   480
         Width           =   375
      End
      Begin VB.CommandButton btnLimparFornecedor 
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
         Left            =   7800
         Picture         =   "FrmRelControleRequisitosLegais.frx":2CFE
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   120
         Width           =   375
      End
      Begin MSDataListLib.DataCombo CboFornecedor 
         Bindings        =   "FrmRelControleRequisitosLegais.frx":2E00
         Height          =   330
         Left            =   2100
         TabIndex        =   11
         Top             =   120
         Width           =   5655
         _ExtentX        =   9975
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "focl_tx_RazaoSocial"
         BoundColumn     =   "focl_cd_forncli"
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
      Begin MSDataListLib.DataCombo CboRamoAtv 
         Bindings        =   "FrmRelControleRequisitosLegais.frx":2E1E
         Height          =   330
         Left            =   2100
         TabIndex        =   12
         Top             =   480
         Width           =   5655
         _ExtentX        =   9975
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "raat_tx_descricao"
         BoundColumn     =   "raat_cd_RamoAtividade"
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
      Begin MSDataListLib.DataCombo CboRequisitoLegal 
         Bindings        =   "FrmRelControleRequisitosLegais.frx":2E39
         Height          =   330
         Left            =   2100
         TabIndex        =   13
         Top             =   840
         Width           =   5655
         _ExtentX        =   9975
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "rele_tx_Descricao"
         BoundColumn     =   "rele_cd_RequisitoLegal"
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
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -1560
         TabIndex        =   16
         Top             =   120
         Width           =   3495
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Requisitos Legais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -1560
         TabIndex        =   15
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Ramos de Atividades:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   -1560
         TabIndex        =   14
         Top             =   480
         Width           =   3495
      End
   End
   Begin Threed.SSPanel SSPanel1 
      Align           =   1  'Align Top
      Height          =   435
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   8280
      _Version        =   65536
      _ExtentX        =   14605
      _ExtentY        =   767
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
         Left            =   2700
         TabIndex        =   0
         Top             =   60
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   118095873
         CurrentDate     =   37520
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   5220
         TabIndex        =   1
         Top             =   60
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   118095873
         CurrentDate     =   37520
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   4500
         TabIndex        =   9
         Top             =   120
         Width           =   615
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   1980
         TabIndex        =   8
         Top             =   120
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Período de Validade:"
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
         TabIndex        =   7
         Top             =   120
         Width           =   2235
      End
   End
   Begin MSAdodcLib.Adodc AdodcRamoAtv 
      Height          =   375
      Left            =   15
      Top             =   2160
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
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
      Caption         =   "AdodcRamoAtv"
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
   Begin MSAdodcLib.Adodc AdodcRequisitoLegal 
      Height          =   375
      Left            =   0
      Top             =   2490
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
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
      Caption         =   "AdodcRequisitoLegal"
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
   Begin MSAdodcLib.Adodc AdodcFornecedor 
      Height          =   330
      Left            =   1800
      Top             =   2160
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Caption         =   "AdodcFornecedor"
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
Attribute VB_Name = "FrmRelControleRequisitosLegais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnLimparFornecedor_Click()
    CboFornecedor.Text = ""
End Sub

Private Sub btnLimparRamo_Click()
  CboRamoAtv.Text = ""
End Sub

Private Sub btnLimparRequisito_Click()
  CboRequisitoLegal.Text = ""
End Sub

Private Sub CboFornecedor_Click(Area As Integer)

If CboFornecedor.Text <> "" Then
    subConectarControleDadosNV AdodcRamoAtv, _
    "SELECT * FROM FornCliente_RamosAtividades " & _
    "INNER JOIN RamosAtividades on RamosAtividades.raat_cd_ramoatividade = FornCliente_RamosAtividades.raat_cd_ramoatividade " & _
    "WHERE FornCliente_RamosAtividades.focl_cd_FornCli = " & CboFornecedor.BoundText & " " & _
    "ORDER BY RamosAtividades.raat_tx_Descricao", Estatico
    
    CboRamoAtv.Enabled = True
End If

End Sub

Private Sub CboRamoAtv_Click(Area As Integer)

If CboRamoAtv.Text <> "" Then
    CboRequisitoLegal.Text = ""
     subConectarControleDadosNV AdodcRequisitoLegal, "SELECT * FROM FornCli_Ramos_Requisitos " & _
    "INNER JOIN RequisitosLegais on RequisitosLegais.rele_cd_RequisitoLegal = FornCli_Ramos_Requisitos.rele_cd_RequisitoLegal " & _
    "WHERE FornCli_Ramos_Requisitos.raat_cd_RamoAtividade = " & CboRamoAtv.BoundText & " AND focl_cd_FornCli = " & CboFornecedor.BoundText & "" & _
    "ORDER BY RequisitosLegais.rele_tx_Descricao", Estatico
        
    CboRequisitoLegal.Enabled = True
End If

End Sub

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroFornecedor, FiltroRamoAtividade, FiltroRequisitoLegal, FiltroValidade As String
  
  FiltroFornecedor = "Geral"
  FiltroRamoAtividade = "Geral"
  FiltroRequisitoLegal = "Geral"
  FiltroValidade = "Geral"
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período de Validade
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "corl_dt_Validade >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroValidade = "A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "corl_dt_Validade <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroValidade = "Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "corl_dt_Validade >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
      "' AND corl_dt_Validade <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroValidade = "De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
      Format(dtpFim.Value, "dd/mm/yyyy")
  End If
  
   'Fornecedor
  If CboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "focl_cd_FornCli = " & CboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroFornecedor = CboFornecedor.Text
  End If
  
    'Ramo de Atividade
  If CboRamoAtv.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "raat_cd_ramoatividade = " & CboRamoAtv.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroRamoAtividade = CboRamoAtv.Text
  End If
  
    'Requisito Legal
  If CboRequisitoLegal.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "rele_cd_RequisitoLegal = " & CboRequisitoLegal.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroRequisitoLegal = CboRequisitoLegal.Text
  End If
  
 
  'Empresa Ativa
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMPControleRequiLegais WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelControleRequisitosLegais.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    '.GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("Fornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
    .GetItemByName("RamoAtividade").Text = Chr(34) & FiltroRamoAtividade & Chr(34)
    .GetItemByName("RequisitoLegal").Text = Chr(34) & FiltroRequisitoLegal & Chr(34)
    .GetItemByName("Validade").Text = Chr(34) & FiltroValidade & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    Call subCentralizaFormulario(Formulario)
    
  subConectarControleDadosNV AdodcFornecedor, _
    "SELECT * FROM ConsGENFornCli WHERE focl_tx_classe = 'F' and empr_cd_empresa = " & PCodEmpresa & " ORDER BY focl_tx_razaosocial ", Estatico
  'subConectarControleDadosNV AdodcRamoAtv, _
    '"SELECT * FROM RamosAtividades ORDER BY raat_tx_descricao", Estatico
  
  dtpInicio.Value = DateAdd("m", -1, Now)
  dtpFim.Value = Now
  
  CboRamoAtv.Enabled = False
  CboRequisitoLegal.Enabled = False
End Sub

