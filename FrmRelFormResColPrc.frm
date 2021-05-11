VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.ocx"
Begin VB.Form FrmRelFormResColPrc 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Formulário de Resumo de Coleta de Preços"
   ClientHeight    =   4515
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7275
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelFormResColPrc.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   7275
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel SSPanel2 
      Align           =   1  'Align Top
      Height          =   2535
      Left            =   0
      TabIndex        =   11
      Top             =   1425
      Width           =   7275
      _Version        =   65536
      _ExtentX        =   12832
      _ExtentY        =   4471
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
      Begin VB.CommandButton cmdRemoverTodos 
         Caption         =   "<< Remover Todos"
         Height          =   315
         Left            =   2760
         TabIndex        =   24
         Top             =   1920
         Width           =   1635
      End
      Begin VB.CommandButton Command4 
         Height          =   375
         Left            =   6660
         Picture         =   "FrmRelFormResColPrc.frx":2AFA
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   1560
         Width           =   375
      End
      Begin VB.CommandButton Command3 
         Height          =   375
         Left            =   6660
         Picture         =   "FrmRelFormResColPrc.frx":2E6C
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   1140
         Width           =   375
      End
      Begin VB.CommandButton Command2 
         Caption         =   "< Remover Um"
         Height          =   315
         Left            =   2760
         TabIndex        =   15
         Top             =   1560
         Width           =   1635
      End
      Begin VB.ListBox lstImprimir 
         Height          =   1620
         Index           =   0
         ItemData        =   "FrmRelFormResColPrc.frx":31DD
         Left            =   4560
         List            =   "FrmRelFormResColPrc.frx":31DF
         TabIndex        =   14
         Top             =   720
         Width           =   2055
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Adicionar Um >"
         Height          =   315
         Left            =   2760
         TabIndex        =   13
         Top             =   1200
         Width           =   1635
      End
      Begin VB.ListBox lstEncontrado 
         Height          =   1620
         Index           =   0
         ItemData        =   "FrmRelFormResColPrc.frx":31E1
         Left            =   540
         List            =   "FrmRelFormResColPrc.frx":31E3
         TabIndex        =   12
         Top             =   720
         Width           =   2055
      End
      Begin VB.ListBox lstEncontrado 
         Height          =   1620
         Index           =   1
         ItemData        =   "FrmRelFormResColPrc.frx":31E5
         Left            =   720
         List            =   "FrmRelFormResColPrc.frx":31E7
         TabIndex        =   21
         Top             =   720
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.ListBox lstImprimir 
         Height          =   1620
         Index           =   1
         ItemData        =   "FrmRelFormResColPrc.frx":31E9
         Left            =   4560
         List            =   "FrmRelFormResColPrc.frx":31EB
         TabIndex        =   22
         Top             =   720
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.CommandButton cmdAdicionarTodos 
         Caption         =   "Adicionar Todos >>"
         Height          =   315
         Left            =   2760
         TabIndex        =   23
         Top             =   840
         Width           =   1635
      End
      Begin VB.Label Label7 
         Caption         =   "Fornecedores:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   120
         Width           =   1395
      End
      Begin VB.Label Label6 
         Caption         =   "Imprimir:"
         Height          =   195
         Left            =   4560
         TabIndex        =   17
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label5 
         Caption         =   "Encontrados:"
         Height          =   195
         Left            =   540
         TabIndex        =   16
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   4440
      TabIndex        =   1
      Top             =   4080
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   5820
      TabIndex        =   2
      Top             =   4080
      Width           =   1215
   End
   Begin Threed.SSPanel SSPanel1 
      Align           =   1  'Align Top
      Height          =   1425
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   7275
      _Version        =   65536
      _ExtentX        =   12832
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
      Begin VB.TextBox edtStatus 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   315
         Left            =   4860
         TabIndex        =   9
         Top             =   930
         Width           =   2220
      End
      Begin VB.TextBox edtPedido 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   180
         Width           =   855
      End
      Begin VB.TextBox edtData 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   315
         Left            =   270
         TabIndex        =   5
         Top             =   930
         Width           =   1245
      End
      Begin VB.TextBox edtComprador 
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         Height          =   315
         Left            =   1620
         TabIndex        =   4
         Top             =   930
         Width           =   3120
      End
      Begin VB.Label Label2 
         Caption         =   "Status:"
         Height          =   195
         Left            =   4860
         TabIndex        =   10
         Top             =   660
         Width           =   1185
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Nr. do Pedido:"
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   270
         Width           =   1095
      End
      Begin VB.Label Label3 
         Caption         =   "Data do Pedido:"
         Height          =   195
         Left            =   270
         TabIndex        =   7
         Top             =   660
         Width           =   1185
      End
      Begin VB.Label Label4 
         Caption         =   "Comprador:"
         Height          =   195
         Left            =   1620
         TabIndex        =   6
         Top             =   660
         Width           =   1185
      End
   End
End
Attribute VB_Name = "FrmRelFormResColPrc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdAdicionarTodos_Click()
  
  Dim XLI_INDICE As Integer

    If lstEncontrado(0).ListCount < 6 Then
    
    For XLI_INDICE = 0 To lstEncontrado(0).ListCount - 1
        'Adicionando item na lista de imprimir
        lstImprimir(0).AddItem lstEncontrado(0).List(XLI_INDICE)
        lstImprimir(1).AddItem lstEncontrado(1).List(XLI_INDICE)
    Next XLI_INDICE
    
    For XLI_INDICE = lstImprimir(0).ListCount - 1 To 0 Step -1
        'Removendo item na lista de encontrados
        If XLI_INDICE < lstEncontrado(0).ListCount Then
            lstEncontrado(0).RemoveItem XLI_INDICE
            lstEncontrado(1).RemoveItem XLI_INDICE
        End If
    Next XLI_INDICE
    
    Else
        MsgBox "O relatório só pode listar os dados de até cinco fornecedores" & _
        vbInformation, "Limite de fornecedores alcaçado"
  End If
End Sub

Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim XLO_RSForn As ADODB.Recordset
  Dim XLT_SQL As String
  Dim VLI_CodForn(4) As Integer
  Dim XLI_X As Integer

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  XLI_X = 0
  
  'Verificações
  If edtPedido.Text = "" Then
    MsgBox "Você deve definir um pedido", vbCritical, "Erro"
    edtPedido.SetFocus
    Exit Sub
  End If

  'Pedido
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "pedi_cd_pedido = " & edtPedido.Text
  XGT_CONJUNCAO = " AND "
  
  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XLO_RSForn = Conexao.Execute("SELECT * FROM FornClientes")
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMFrmResCol WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Atribui uma coluna do relatório para cada fornecedor na lista
  For XLI_X = 0 To lstImprimir(0).ListCount - 1
    VLI_CodForn(XLI_X) = lstImprimir(1).List(XLI_X)
  Next
  
  'Abre o relatório
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\FrmResColPrecos.rpt")
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    For XLI_X = 0 To 4
      .GetItemByName("LForn" & XLI_X + 1 & "_Preco").Text = VLI_CodForn(XLI_X)
    Next
    .GetItemByName("Codigo").Text = PCodEmpresa
  End With
  With FrmVisRelatorios
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XLO_RSForn, "Fornecedor"
    .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "Forn_Valor"
    .SubVerRelatorio XGR_RELATORIO, ""
  End With
End Sub

Private Sub cmdRemoverTodos_Click()
    
    Dim XLI_INDICE As Integer

    If lstImprimir(0).ListCount > 0 Then
        
        For XLI_INDICE = 0 To lstImprimir(0).ListCount - 1
            'Adicionando item na lista de encontrados
            lstEncontrado(0).AddItem lstImprimir(0).List(XLI_INDICE)
            lstEncontrado(1).AddItem lstImprimir(1).List(XLI_INDICE)
        Next XLI_INDICE
    
        For XLI_INDICE = lstEncontrado(0).ListCount - 1 To 0 Step -1
            'Removendo item na lista de imprimir
            If XLI_INDICE < lstImprimir(0).ListCount Then
                lstImprimir(0).RemoveItem XLI_INDICE
                lstImprimir(1).RemoveItem XLI_INDICE
            End If
        Next XLI_INDICE
    End If
    
End Sub

Private Sub Command1_Click()
  Dim XLI_INDICE As Integer
  
  XLI_INDICE = lstEncontrado(0).ListIndex
  If XLI_INDICE <> -1 Then
    If lstImprimir(0).ListCount < 5 Then
      'Adicionando item na lista de imprimir
      lstImprimir(0).AddItem lstEncontrado(0).List(XLI_INDICE)
      lstImprimir(1).AddItem lstEncontrado(1).List(XLI_INDICE)
      
      'Removendo item na lista de encontrados
      lstEncontrado(0).RemoveItem XLI_INDICE
      lstEncontrado(1).RemoveItem XLI_INDICE
    Else
      MsgBox "O relatório só pode listar os dados de até cinco fornecedores" & _
        Chr(13) & "Remova um fornecedor da lista para adicionar o fornecedor selecionado", _
        vbInformation, "Limite de fornecedores alcaçado"
    End If
  End If
End Sub

Private Sub Command2_Click()
  Dim XLI_INDICE As Integer
  
  XLI_INDICE = lstImprimir(0).ListIndex
  If XLI_INDICE <> -1 Then
    'Removendo item da lista de imprimir
    lstEncontrado(0).AddItem lstImprimir(0).List(XLI_INDICE)
    lstEncontrado(1).AddItem lstImprimir(1).List(XLI_INDICE)
        
    'Adicionando item na lista de encontrados
    lstImprimir(0).RemoveItem XLI_INDICE
    lstImprimir(1).RemoveItem XLI_INDICE
  End If
End Sub

Private Sub Command3_Click()
  Dim XLI_INDICE As Integer
  
  XLI_INDICE = lstImprimir(0).ListIndex
  If XLI_INDICE > 0 Then
    lstImprimir(0).AddItem lstImprimir(0).List(XLI_INDICE), XLI_INDICE - 1
    lstImprimir(0).RemoveItem XLI_INDICE + 1
    
    lstImprimir(1).AddItem lstImprimir(1).List(XLI_INDICE), XLI_INDICE - 1
    lstImprimir(1).RemoveItem XLI_INDICE + 1
  End If
End Sub

Private Sub Command4_Click()
  Dim XLI_INDICE As Integer
  
  XLI_INDICE = lstImprimir(0).ListIndex
  If (XLI_INDICE <> -1) And (XLI_INDICE < (lstImprimir(0).ListCount - 1)) Then
    lstImprimir(0).AddItem lstImprimir(0).List(XLI_INDICE), XLI_INDICE + 2
    lstImprimir(0).RemoveItem XLI_INDICE
    
    lstImprimir(1).AddItem lstImprimir(1).List(XLI_INDICE), XLI_INDICE + 2
    lstImprimir(1).RemoveItem XLI_INDICE
  End If
End Sub

Private Sub edtPedido_LostFocus()
  Dim XLO_RSPEDIDO As ADODB.Recordset
  Dim XLO_RsFornecedores As ADODB.Recordset
  Dim XLT_SQL As String
  
  If edtPedido.Text = "" Then
    edtData.Text = ""
    edtComprador.Text = ""
    edtStatus.Text = ""
    lstEncontrado(0).Clear
    lstImprimir(0).Clear
    lstEncontrado(1).Clear
    lstImprimir(1).Clear
    Exit Sub
  End If
  If IsNumeric(edtPedido.Text) Then
    XLT_SQL = "SELECT pedi_cd_pedido, pedi_dt_elaboracao, func_tx_nome, cost_tx_descricao " & _
      "FROM Pedidos " & _
      "  INNER JOIN Funcionarios " & _
      "  ON (Funcionarios.func_cd_operador = Pedidos.func_cd_comprador) " & _
      "  INNER JOIN ControleStatus " & _
      "  ON (ControleStatus.cost_cd_codigo = Pedidos.pedi_tx_status) " & _
      "WHERE pedi_cd_pedido = " & edtPedido.Text
    SubQOpenRecordset XLO_RSPEDIDO, XLT_SQL, Estatico
    If Not XLO_RSPEDIDO.EOF Then
      edtData.Text = Format(XLO_RSPEDIDO("pedi_dt_elaboracao").Value, "dd/mm/yy")
      edtComprador.Text = XLO_RSPEDIDO("func_tx_nome").Value
      edtStatus.Text = XLO_RSPEDIDO("cost_tx_descricao").Value
  
      'Abre o recordset com os fornecedores do pedido atual
      XLT_SQL = "SELECT focl_tx_fantasia, FornClientes.focl_cd_forncli " & _
        "FROM FornecedoresPedidos " & _
        "  INNER JOIN FornClientes " & _
        "  ON (FornClientes.focl_cd_forncli = FornecedoresPedidos.focl_cd_forncli) " & _
        "WHERE pedi_cd_pedido = " & edtPedido.Text
      SubQOpenRecordset XLO_RsFornecedores, XLT_SQL, "Estatico"
      
      'Preenche o listbox com os fornecedores encontrados
      lstEncontrado(0).Clear
      lstEncontrado(1).Clear
      lstImprimir(0).Clear
      lstImprimir(1).Clear
      While Not XLO_RsFornecedores.EOF
        lstEncontrado(0).AddItem XLO_RsFornecedores("focl_tx_fantasia").Value
        lstEncontrado(1).AddItem XLO_RsFornecedores("focl_cd_forncli").Value
        XLO_RsFornecedores.MoveNext
      Wend
      
    Else
      MsgBox "Não existe pedido com este número.", vbCritical, "Pedido inválido"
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
