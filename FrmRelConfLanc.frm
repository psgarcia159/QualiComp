VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSComCt2.ocx"
Begin VB.Form FrmRelConfLanc 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Conferência de Lançamentos"
   ClientHeight    =   2025
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5565
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelConfLanc.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2025
   ScaleWidth      =   5565
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4260
      TabIndex        =   9
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   2880
      TabIndex        =   8
      Top             =   1560
      Width           =   1215
   End
   Begin VB.ComboBox cboOrigem 
      Height          =   315
      ItemData        =   "FrmRelConfLanc.frx":2AFA
      Left            =   780
      List            =   "FrmRelConfLanc.frx":2B0A
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1020
      Width           =   4215
   End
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
      TabIndex        =   0
      Top             =   60
      Width           =   5415
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   900
         TabIndex        =   1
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
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   22609921
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3420
         TabIndex        =   2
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
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   22609921
         CurrentDate     =   37460
      End
      Begin VB.Label LblMA 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   300
         TabIndex        =   4
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   3000
         TabIndex        =   3
         Top             =   360
         Width           =   315
      End
   End
   Begin Threed.SSCommand CmdLimparIni 
      Height          =   330
      Left            =   5040
      TabIndex        =   6
      Top             =   1020
      Width           =   345
      _Version        =   65536
      _ExtentX        =   609
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "FrmRelConfLanc.frx":2B41
      Picture         =   "FrmRelConfLanc.frx":2F93
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Origem:"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   615
   End
End
Attribute VB_Name = "FrmRelConfLanc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XLT_FILTROPERIODO, XLT_FiltroModulo As String

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  'FILTRO DO PERÍODO
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    XLT_FILTROPERIODO = "De " & dtpInicio.Value & " até " & dtpFim.Value
  ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    XLT_FILTROPERIODO = "A partir de " & dtpInicio.Value
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      " lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
    XGT_CONJUNCAO = " AND "
    XLT_FILTROPERIODO = "Até " & dtpFim.Value
  Else
    XLT_FILTROPERIODO = "Geral"
  End If
  
  'FILTRO DO MÓDULO
  If cboOrigem.ListIndex <> 0 Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "Origem = '" & cboOrigem.Text & "'"
    XLT_FiltroModulo = "Módulo: " & cboOrigem.Text
  Else
    XLT_FiltroModulo = "Todos os Módulos"
  End If
  
  'SELEÇÃO DA EMPRESA
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsCONRelConfLanc WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
      "Relatório sem dados"
    Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
  'Carrega o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelConfLancamentos.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("FiltroModulo").Text = Chr(34) & XLT_FiltroModulo & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
End Sub

Private Sub CmdLimparIni_Click()
  cboOrigem.ListIndex = 0
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  dtpInicio.Value = XGD_MESATUAL
  dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
  If XGB_PCAPI Then cboOrigem.AddItem "QualiCAPI"
  If XGB_PQUALIFIN Then cboOrigem.AddItem "QualiFin"
  If XGB_PQUALIEST Then cboOrigem.AddItem "QualiMat"
  cboOrigem.ListIndex = 0
End Sub
