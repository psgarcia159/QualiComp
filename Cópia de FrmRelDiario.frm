VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelDiario 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Diario Geral"
   ClientHeight    =   2385
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   5325
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelDiario.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   5325
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   " Formato do Relatório: "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   60
      TabIndex        =   7
      Top             =   960
      Width           =   5175
      Begin VB.OptionButton optLivro 
         Caption         =   "Livro"
         Height          =   255
         Left            =   2820
         TabIndex        =   9
         Top             =   300
         Width           =   1695
      End
      Begin VB.OptionButton optNormal 
         Caption         =   "Normal"
         Height          =   255
         Left            =   660
         TabIndex        =   8
         Top             =   300
         Value           =   -1  'True
         Width           =   1695
      End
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
      TabIndex        =   2
      Top             =   60
      Width           =   5175
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   840
         TabIndex        =   3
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
         Format          =   3932161
         CurrentDate     =   37460
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3300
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
         CheckBox        =   -1  'True
         CustomFormat    =   "MM/yyyy"
         DateIsNull      =   -1  'True
         Format          =   3932161
         CurrentDate     =   37460
      End
      Begin VB.Label LblMA 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   180
         TabIndex        =   6
         Top             =   360
         Width           =   555
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2760
         TabIndex        =   5
         Top             =   360
         Width           =   435
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4020
      TabIndex        =   1
      Top             =   1860
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   2640
      TabIndex        =   0
      Top             =   1860
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim XLT_FILTROPERIODO As String

  Me.MousePointer = vbHourglass
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""

  'FILTRO DO PERÍODO
  If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd) & _
      " AND lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
    XLT_FILTROPERIODO = "De " & dtpInicio.Value & " até " & dtpFim.Value
    XGT_CONJUNCAO = " AND "
  ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "lanc_dt_data >= " & FunNuloData(dtpInicio.Value, NomeSgbd)
    XLT_FILTROPERIODO = "A partir de " & dtpInicio.Value
    XGT_CONJUNCAO = " AND "
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      " lanc_dt_data <= " & FunNuloData(dtpFim.Value, NomeSgbd)
    XLT_FILTROPERIODO = "Até " & dtpFim.Value
    XGT_CONJUNCAO = " AND "
  Else
    XLT_FILTROPERIODO = "Geral"
  End If
  
  'SELEÇÃO DA EMPRESA
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & PCodEmpresa
  
  'Abre o recordset
  Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsCONRelDiarioGeral WHERE " & XGT_SELECAO)
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  
  'Verifica se o recordset possui registros
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem lançamentos cadastrados para o período escolhido", vbCritical
    Me.MousePointer = vbDefault
    Exit Sub
  End If
  
  'Carrega o relatório
  If optNormal.Value Then
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeral.rpt")
  Else
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelDiarioGeralLivro.rpt")
  End If
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  XGR_RELATORIO.Database.SetDataSource XGO_RSCABECALHO, 3, 2
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With

  Me.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  dtpInicio.Value = XGD_MESATUAL
  dtpFim.Value = DateAdd("d", -1, DateAdd("m", 1, XGD_MESATUAL))
End Sub





