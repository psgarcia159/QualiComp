VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form FrmCodigosAglutinacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Códigos de Aglutinação"
   ClientHeight    =   3075
   ClientLeft      =   690
   ClientTop       =   2685
   ClientWidth     =   6885
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3075
   ScaleWidth      =   6885
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc DatSubtotalizar 
      Height          =   375
      Left            =   480
      Top             =   2640
      Visible         =   0   'False
      Width           =   2535
      _ExtentX        =   4471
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
      Caption         =   "DatSubtotalizar"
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
   Begin VB.Frame FraDepreciacao 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1380
      Left            =   80
      TabIndex        =   9
      Top             =   1200
      Width           =   6765
      Begin VB.ComboBox CboSituacaoValorConta 
         Height          =   315
         ItemData        =   "FrmCodigosAglutinacao.frx":0000
         Left            =   120
         List            =   "FrmCodigosAglutinacao.frx":0010
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   960
         Width           =   6495
      End
      Begin VB.ComboBox CboGrupoBalanco 
         Height          =   315
         ItemData        =   "FrmCodigosAglutinacao.frx":00BC
         Left            =   120
         List            =   "FrmCodigosAglutinacao.frx":00C6
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   360
         Width           =   6495
      End
      Begin VB.Label Label3 
         Caption         =   "Indicador da Situação do Valor na Conta (DRE)"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   720
         Width           =   3975
      End
      Begin VB.Label Label2 
         Caption         =   "Indicador do Grupo do Balanço"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Width           =   4215
      End
   End
   Begin VB.Frame Frame3 
      Height          =   1095
      Left            =   60
      TabIndex        =   6
      Top             =   0
      Width           =   6765
      Begin VB.TextBox TxtCod 
         Height          =   285
         Left            =   1100
         TabIndex        =   12
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox TxtCodigo 
         Height          =   285
         Left            =   1100
         TabIndex        =   0
         Top             =   240
         Width           =   1575
      End
      Begin VB.TextBox TxtDescricao 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """R$ ""#.##0,0000;(""R$ ""#.##0,0000)"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
         Height          =   285
         Left            =   1100
         MaxLength       =   60
         MultiLine       =   -1  'True
         TabIndex        =   2
         Top             =   660
         Width           =   5520
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição :"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   150
         TabIndex        =   8
         Top             =   705
         Width           =   840
      End
      Begin VB.Label LblCodigoEstruturado 
         Alignment       =   1  'Right Justify
         Caption         =   "Código:"
         Height          =   315
         Left            =   255
         TabIndex        =   7
         Top             =   300
         Width           =   735
      End
   End
   Begin VB.CommandButton CmdGravar 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   4440
      TabIndex        =   1
      Top             =   2640
      Width           =   1170
   End
   Begin VB.CommandButton CmdSairLib 
      Caption         =   "&Sair"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   5670
      TabIndex        =   5
      Top             =   2640
      Width           =   1170
   End
End
Attribute VB_Name = "FrmCodigosAglutinacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub CmdGravar_Click()
  
    Dim XLO_SQL As String
    Dim SituacaoValorConta As String
    Dim XLO_EXISTE As Object
    
    SituacaoValorConta = ""
    
    'Função para verificar preenchimento dos campos obrigatórios
    If FunObrigatorioTXT(TxtCod, "O preenchimento do campo Código é obrigatório") Then Exit Sub
    If FunObrigatorioTXT(TxtDescricao, "O preenchimento do campo Descrição é obrigatório") Then Exit Sub
    'If FunObrigatorioCBOX(CboGrupoBalanco, "É obrigatório informar um indicador para o Grupo do Balanço") Then Exit Sub
    If CboGrupoBalanco.Text = "" And CboSituacaoValorConta.Text = "" Then
        MsgBox "É obrigatório informar o Indicador do Grupo do Balanço ou o Indicador da Situação do Valor na Conta (DRE)", vbInformation, "CAMPO OBRIGATÓRIO"
        Exit Sub
    End If
    
    If CboSituacaoValorConta.ListIndex > -1 Then
        If CboSituacaoValorConta.ItemData(CboSituacaoValorConta.ListIndex) = 0 Then
            SituacaoValorConta = "D"
        ElseIf CboSituacaoValorConta.ItemData(CboSituacaoValorConta.ListIndex) = 1 Then
            SituacaoValorConta = "R"
        ElseIf CboSituacaoValorConta.ItemData(CboSituacaoValorConta.ListIndex) = 2 Then
            SituacaoValorConta = "P"
        Else
            SituacaoValorConta = "N"
        End If
    End If
    
   XLO_SQL = "SELECT * FROM CodigosAglutinacao WHERE coag_tx_Codigo = '" & TxtCod.Text & "' AND empr_cd_Empresa = " & PCodEmpresa & ""
   SubQOpenRecordset XLO_EXISTE, XLO_SQL, Dinamico
   
   If Not XLO_EXISTE.EOF And XInserir = "I" Then
        MsgBox "O código informado já existe!", vbInformation, "Atenção"
        XLO_EXISTE.Close
        Exit Sub
   End If
   
   Conexao.BeginTrans
   If XInserir = "I" Then
        XLO_SQL = "INSERT INTO CodigosAglutinacao (coag_tx_Codigo, coag_tx_Descricao, coag_nr_Nivel, coag_tx_GrupoBalanco, coag_tx_SituacaoValor, empr_cd_Empresa)" & _
        "VALUES ('" & TxtCod.Text & "','" & TxtDescricao.Text & "'," & funVerificaNivelCodigo(TxtCod.Text) & "," & IIf(CboGrupoBalanco.Text <> "", IIf(CboGrupoBalanco.Text = "Ativo", "'1'", "'2'"), "Null") & ",'" & SituacaoValorConta & "'," & PCodEmpresa & ")"
    Else
        XLO_SQL = "UPDATE CodigosAglutinacao Set " & _
              " coag_tx_Codigo = '" & TxtCod.Text & "'" & _
              ", coag_tx_Descricao = '" & TxtDescricao.Text & "'" & _
              ", coag_nr_Nivel = " & funVerificaNivelCodigo(TxtCod.Text) & "" & _
              ", coag_tx_GrupoBalanco = " & IIf(CboGrupoBalanco.Text <> "", IIf(CboGrupoBalanco.Text = "Ativo", "'1'", "'2'"), "Null") & _
              ", coag_tx_SituacaoValor = '" & FunNulo(SituacaoValorConta) & "'" & _
              ", empr_cd_Empresa = " & PCodEmpresa & "" & _
              " WHERE coag_cd_CodigoAglutinacao = " & TelaCodigosAglutinacao.Adodc1.Recordset.Fields("coag_cd_CodigoAglutinacao")
    End If
    
    Conexao.Execute XLO_SQL
    Conexao.CommitTrans
    
    funLimpaCampos
    
    If XInserir = "A" Then
      MsgBox "Cadastro Alterado!", vbInformation, "Informação"
    Else
      MsgBox "Cadastro Realizado!", vbInformation, "Informação"
    End If
    
    Unload Me
    
    Unload TelaCodigosAglutinacao
        
Exit Sub

TrataErro:
   MsgBox Err.Description, vbCritical, "ERRO"

End Sub



Private Sub Form_Load()
  Dim XGT_SQL As String

   If XInserir = "A" Then
   
        Me.Caption = "Manutenção de Códigos de Aglutinação"
        
        TxtCod.Text = TelaCodigosAglutinacao.Adodc1.Recordset.Fields("coag_tx_Codigo")
        TxtDescricao.Text = TelaCodigosAglutinacao.Adodc1.Recordset.Fields("coag_tx_Descricao")
        If TelaCodigosAglutinacao.Adodc1.Recordset.Fields("GrupoBalanco") <> Null Or TelaCodigosAglutinacao.Adodc1.Recordset.Fields("GrupoBalanco") <> "" Then
            CboGrupoBalanco.Text = FunNulo(TelaCodigosAglutinacao.Adodc1.Recordset.Fields("GrupoBalanco"))
        End If
        If TelaCodigosAglutinacao.Adodc1.Recordset.Fields("SituacaoValor") <> Null Or TelaCodigosAglutinacao.Adodc1.Recordset.Fields("SituacaoValor") <> "" Then
            CboSituacaoValorConta.Text = TelaCodigosAglutinacao.Adodc1.Recordset.Fields("SituacaoValor")
        End If
   End If

End Sub

Private Function funVerificaNivelCodigo(texto As String) As Integer
    Dim x As Integer
    Dim xCaracter As String
    Dim xNivel As Integer
    
    xNivel = 1
    For x = 1 To Len(texto)
        xCaracter = Mid(texto, x, 1)
        If xCaracter = "." Then
            xNivel = xNivel + 1
        End If
        If xCaracter = " " Then
            Exit For
        End If
    Next
    
    funVerificaNivelCodigo = xNivel
End Function
    
Private Function funLimpaCampos()

  TxtCod.Text = ""
  TxtDescricao.Text = ""
  CboGrupoBalanco.ListIndex = CboGrupoBalanco.NewIndex
  CboSituacaoValorConta.ListIndex = CboSituacaoValorConta.NewIndex
  
End Function

Private Sub CmdSairLib_Click()
    Unload TelaCodigosAglutinacao
End Sub

Private Sub Form_Unload(Cancel As Integer)

  subManutencaoJanelasAtivas "R", "FrmCodigosAglutinacao"

End Sub
