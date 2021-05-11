VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelTempo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tempo dos Processos"
   ClientHeight    =   1635
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4845
   Icon            =   "FrmRelTempo.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1635
   ScaleWidth      =   4845
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame 
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4575
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   375
         Left            =   2880
         TabIndex        =   6
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   118947841
         CurrentDate     =   43549
      End
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   375
         Left            =   600
         TabIndex        =   4
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   118947841
         CurrentDate     =   43549
      End
      Begin VB.Label Label2 
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2520
         TabIndex        =   5
         Top             =   480
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "Inicio:"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   480
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   2040
      TabIndex        =   1
      Top             =   1200
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   3420
      TabIndex        =   0
      Top             =   1200
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelTempo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Private Sub cboSolicitacao_Click(Area As Integer)
'  edtSolicitacao.Text = cboSolicitacao.BoundText
'End Sub

Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroSolicitacao As String
  
  FiltroSolicitacao = "Solicitação: Geral"
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Periodo
  If (Not IsNull(dtpInicio.Value)) And IsNull(dtpFim.Value) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "soli_dt_Solicitacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroSolicitacao = "Período da Solicitação: A partir de " & Format(dtpInicio.Value, "dd/mm/yyyy")
  ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "soli_dt_Solicitacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroSolicitacao = "Período da Solicitação: Até " & Format(dtpFim.Value, "dd/mm/yyyy")
  ElseIf (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
        "soli_dt_Solicitacao >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & _
        "' AND soli_dt_Solicitacao <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    FiltroSolicitacao = "Período da Solicitação: De " & Format(dtpInicio.Value, "dd/mm/yyyy") & " até " & _
    Format(dtpFim.Value, "dd/mm/yyyy")
  End If
    
  
'  'Solicitacao
'  If cboSolicitacao.Text <> "" Then
'    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
'      "soli_cd_codigo = " & cboSolicitacao.BoundText
'    XGT_CONJUNCAO = " AND "
'    FiltroSolicitacao = "Solicitação: " & cboSolicitacao.Text
'  End If
  
  'Empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelTempos WHERE " & XGT_SELECAO & " ORDER BY soli_dt_Autorizacao ")
  
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelTemposProcessos.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroSolicitacao").Text = Chr(34) & FiltroSolicitacao & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

'Private Sub Command1_Click()
'  cboSolicitacao.Text = ""
'End Sub

'Private Sub edtSolicitacao_Change()
'  cboSolicitacao.BoundText = edtSolicitacao.Text
'End Sub

Private Sub Form_Load()
    Set Formulario = Me
'    Call subCentralizaFormulario(Formulario)
'  subConectarControleDadosNV DatSolicitacao, _
'    "SELECT soli_cd_codigo, soli_tx_descricao " & _
'    "FROM Solicitacoes ORDER BY soli_tx_descricao", _
'    Estatico
End Sub
