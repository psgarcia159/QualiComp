VERSION 5.00
Begin VB.Form FrmRelFornecedoresAtivos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório de Fornecedores Ativos e Inativos"
   ClientHeight    =   1605
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5295
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1605
   ScaleWidth      =   5295
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbPeriodo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "FrmRelFornecedoresAtivos.frx":0000
      Left            =   1080
      List            =   "FrmRelFornecedoresAtivos.frx":0019
      TabIndex        =   2
      Top             =   480
      Width           =   1695
   End
   Begin VB.OptionButton rdbInativo 
      Caption         =   "Inativo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1920
      TabIndex        =   1
      Top             =   120
      Width           =   855
   End
   Begin VB.OptionButton rdbAtivo 
      Caption         =   "Ativo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1080
      TabIndex        =   0
      Top             =   120
      Value           =   -1  'True
      Width           =   735
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4200
      TabIndex        =   5
      Top             =   1080
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   3
      Top             =   1080
      Width           =   975
   End
   Begin VB.Label lblPeriodo 
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   480
      Width           =   615
   End
   Begin VB.Label lblStatus 
      Caption         =   "Status"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   120
      Width           =   615
   End
End
Attribute VB_Name = "FrmRelFornecedoresAtivos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdImprimir_Click()
Dim FiltroStatus As String, FiltroData As String
Dim XLD_INICIO As Date, XLD_FIM As Date
Dim XLI_NUMERODIAS As Integer

    FiltroStatus = "Status: Geral"
    FiltroData = "Período: Geral"
        
    If (cmbPeriodo.Text = "30 dias") Then
        XLI_NUMERODIAS = -30
    ElseIf (cmbPeriodo.Text = "60 dias") Then
        XLI_NUMERODIAS = -60
    ElseIf (cmbPeriodo.Text = "90 dias") Then
        XLI_NUMERODIAS = -90
    ElseIf (cmbPeriodo.Text = "120 dias") Then
        XLI_NUMERODIAS = -120
    ElseIf (cmbPeriodo.Text = "6 meses") Then
        XLI_NUMERODIAS = -180
    ElseIf (cmbPeriodo.Text = "1 ano") Then
        XLI_NUMERODIAS = -365
    ElseIf (cmbPeriodo.Text = "2 anos") Then
        XLI_NUMERODIAS = -730
    End If
 
    If (rdbAtivo.Value = True) Then
        XLD_INICIO = DateAdd("d", XLI_NUMERODIAS, Now)
        XLD_FIM = Now
    Else
        XLD_INICIO = CDate("01/01/1900")
        XLD_FIM = DateAdd("d", XLI_NUMERODIAS, Now)
    End If
  
    'Período do Relatório
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "DatadeFechamento >= '" & Format(XLD_INICIO, "mm/dd/yyyy") & _
      "' AND DatadeFechamento <= '" & Format(XLD_FIM, "mm/dd/yyyy") & "'"
    XGT_CONJUNCAO = " AND "
    
    If rdbAtivo.Value = True Then
        FiltroData = "Período: De " & Format(XLD_INICIO, "dd/mm/yyyy") & " até " & Format(XLD_FIM, "dd/mm/yyyy")
    Else
        FiltroData = "Período: Desde o início até " & Format(XLD_FIM, "dd/mm/yyyy")
    End If
   
    'Status
    If rdbAtivo.Value = True Then
        FiltroStatus = "Status: Fornecedores Ativos"
    Else
        FiltroStatus = "Status: Fornecedores Inativos"
    End If
    
    'Empresa 1 ou 2
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "Empresa = " & CStr(PCodEmpresa)

    'Prepara o recordset do relatório
    Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
    Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCompFornecedoresAtivos WHERE " & XGT_SELECAO & " AND ROWNUMBER = 1 order by Fantasia ")
    If XGO_RSRELATORIO.EOF Then
        MsgBox "Não existem registros a serem impressos.", vbInformation, "Relatório sem dados"
    Exit Sub
    End If
  
    'Abre o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelFornecedoresAtivos.rpt")
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    
    'Ativa o relatório
    With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroData").Text = Chr(34) & FiltroData & Chr(34)
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub

