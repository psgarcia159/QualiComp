VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form FrmRelFormAF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Formulário de Autorização de Fornecimento"
   ClientHeight    =   2025
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6420
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelFormAF.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2025
   ScaleWidth      =   6420
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   5040
      TabIndex        =   4
      Top             =   1560
      Width           =   1215
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   3690
      TabIndex        =   3
      Top             =   1560
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Align           =   1  'Align Top
      Height          =   1425
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   6420
      _Version        =   65536
      _ExtentX        =   11324
      _ExtentY        =   2514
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
      Begin VB.TextBox edtComprador 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   315
         Left            =   1620
         TabIndex        =   2
         Top             =   930
         Width           =   4635
      End
      Begin VB.TextBox edtData 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   1
         Top             =   930
         Width           =   1365
      End
      Begin VB.TextBox edtPedido 
         Height          =   315
         Left            =   1740
         TabIndex        =   0
         Top             =   180
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Emissor:"
         Height          =   195
         Left            =   1620
         TabIndex        =   8
         Top             =   660
         Width           =   1185
      End
      Begin VB.Label Label3 
         Caption         =   "Data:"
         Height          =   195
         Left            =   180
         TabIndex        =   7
         Top             =   660
         Width           =   1185
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Nr. da Autorização:"
         Height          =   195
         Left            =   180
         TabIndex        =   6
         Top             =   270
         Width           =   1515
      End
   End
End
Attribute VB_Name = "FrmRelFormAF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  'Verificações
  If edtPedido.Text = "" Then
    MsgBox "Você deve definir uma autorização", vbCritical, "Erro"
    edtPedido.SetFocus
    Exit Sub
  End If
  Imprimir_Formulario edtPedido.Text
End Sub

' Alterado de Integer para Long em 08/06/2022
' -------------------------------------------
Sub Imprimir_Formulario(XLI_CodPedido As Long)
    Dim XLO_RSForn As ADODB.Recordset, XLO_MARGEM As ADODB.Recordset
    Dim CodFornecedor As Integer
      
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    
    'Prepara o recordset do relatorio
    Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMFrmAF WHERE aufo_cd_codigo = " & XLI_CodPedido)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
        Exit Sub
    End If
  
    'Abre o relatório
    If UCase(PCliente) = "COSTA ANDRADE" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\FrmAF CA.rpt")
    ElseIf UCase(PCliente) = "RJ" Then
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\FrmAF RJ.rpt")
    Else
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\FrmAF.rpt")
    End If
    
    'Passa o recordset para o relatorio
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  
    'Define as margens
    SubQOpenRecordset XLO_MARGEM, _
        "SELECT * FROM FormulariosMargens WHERE foma_tx_formulario = 'Autorização de Fornecimento'", Estatico
    If Not XLO_MARGEM.EOF Then
        XGR_RELATORIO.TopMargin = 567 * XLO_MARGEM("foma_nr_superior").Value
        XGR_RELATORIO.BottomMargin = 567 * XLO_MARGEM("foma_nr_inferior").Value
        XGR_RELATORIO.LeftMargin = 567 * XLO_MARGEM("foma_nr_esquerda").Value
        XGR_RELATORIO.RightMargin = 567 * XLO_MARGEM("foma_nr_direita").Value
    End If

    'Coloca o relatório no componente para visualização
    FrmVisRelatorios.CrvRelatorio.ReportSource = XGR_RELATORIO
    FrmVisRelatorios.CrvRelatorio.ViewReport
    FrmVisRelatorios.Show
End Sub

Private Sub edtPedido_LostFocus()
  Dim XLO_RSSOLI As ADODB.Recordset
  Dim XLT_SQL As String
  
  If edtPedido.Text = "" Then
    edtData.Text = ""
    edtComprador.Text = ""
    Exit Sub
  End If
  If IsNumeric(edtPedido.Text) Then
    XLT_SQL = _
      "SELECT aufo_dt_emissao, func_tx_nome " & _
      "FROM AutorizacoesFornecimentos" & _
      "  INNER JOIN Funcionarios" & _
      "  ON (AutorizacoesFornecimentos.func_cd_emitente = Funcionarios.func_cd_operador) " & _
      "WHERE aufo_cd_codigo = " & edtPedido.Text & _
      " AND aufo_dt_fechamento IS NULL"
    SubQOpenRecordset XLO_RSSOLI, XLT_SQL, Estatico
    If Not XLO_RSSOLI.EOF Then
      edtData.Text = Format(XLO_RSSOLI("aufo_dt_emissao").Value, "dd/mm/yy")
      edtComprador.Text = XLO_RSSOLI("func_tx_nome").Value
    Else
      MsgBox "Não existe autorizacao com este número ou este fornecimento já foi recebido.", vbCritical, _
        "Autorização inválida"
      edtPedido.SetFocus
      Exit Sub
    End If
  Else
    MsgBox "O número digitado não é válido", vbCritical, "Erro"
    edtPedido.SetFocus
    Exit Sub
  End If
End Sub

Private Sub Form_Load()
    Set Formulario = Me
    Call subCentralizaFormulario(Formulario)
End Sub
