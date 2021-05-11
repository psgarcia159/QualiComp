VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRetornoFornecimento 
   Caption         =   "Retorno de Fornecimento"
   ClientHeight    =   5520
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6960
   DrawStyle       =   1  'Dash
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5520
   ScaleWidth      =   6960
   Begin VB.CommandButton CmdSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   5760
      TabIndex        =   12
      Top             =   5040
      Width           =   1095
   End
   Begin VB.CommandButton CmdGravar 
      Caption         =   "Gravar"
      Height          =   375
      Left            =   4440
      TabIndex        =   11
      Top             =   5040
      Width           =   1215
   End
   Begin VB.Frame FrameItensAvaliados 
      Caption         =   "Itens Avaliados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6735
      Begin VB.Frame Frame4 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   3840
         TabIndex        =   22
         Top             =   1630
         Width           =   2775
         Begin VB.OptionButton OptNaoAtendeu4 
            Caption         =   "Não Atendeu"
            Height          =   255
            Left            =   1440
            TabIndex        =   24
            Top             =   120
            Width           =   1455
         End
         Begin VB.OptionButton OptAtendeu4 
            Caption         =   "Atendeu"
            Height          =   255
            Left            =   120
            TabIndex        =   23
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   3840
         TabIndex        =   19
         Top             =   1140
         Width           =   2775
         Begin VB.OptionButton OptNaoAtendeu3 
            Caption         =   "Não Atendeu"
            Height          =   375
            Left            =   1440
            TabIndex        =   21
            Top             =   120
            Width           =   1335
         End
         Begin VB.OptionButton OptAtendeu3 
            Caption         =   "Atendeu"
            Height          =   375
            Left            =   120
            TabIndex        =   20
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.Frame Frame2 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   3960
         TabIndex        =   16
         Top             =   710
         Width           =   2655
         Begin VB.OptionButton OptNaoAtendeu2 
            Caption         =   "Não Atendeu"
            Height          =   375
            Left            =   1320
            TabIndex        =   18
            Top             =   120
            Width           =   1335
         End
         Begin VB.OptionButton OptAtendeu2 
            Caption         =   "Atendeu"
            Height          =   375
            Left            =   0
            TabIndex        =   17
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   3840
         TabIndex        =   13
         Top             =   300
         Width           =   2775
         Begin VB.OptionButton OptNaoAtendeu1 
            Caption         =   "Não Atendeu"
            Height          =   375
            Left            =   1440
            TabIndex        =   15
            Top             =   120
            Width           =   1335
         End
         Begin VB.OptionButton OptAtendeu1 
            Caption         =   "Atendeu"
            Height          =   375
            Left            =   120
            TabIndex        =   14
            Top             =   120
            Width           =   975
         End
      End
      Begin VB.TextBox TxtEmissor 
         Enabled         =   0   'False
         Height          =   285
         Left            =   960
         TabIndex        =   8
         Top             =   4320
         Width           =   2895
      End
      Begin VB.TextBox TxtComentarios 
         Height          =   1575
         Left            =   180
         TabIndex        =   5
         Top             =   2520
         Width           =   6375
      End
      Begin MSComCtl2.DTPicker DtpData 
         Height          =   330
         Left            =   5010
         TabIndex        =   9
         Top             =   4320
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   582
         _Version        =   393216
         Enabled         =   0   'False
         Format          =   94437377
         CurrentDate     =   37434.7370601852
      End
      Begin VB.Label lblData 
         Caption         =   "Data:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4440
         TabIndex        =   10
         Top             =   4320
         Width           =   615
      End
      Begin VB.Label lblEmissor 
         Caption         =   "Emissor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   180
         TabIndex        =   7
         Top             =   4320
         Width           =   735
      End
      Begin VB.Label lblComentarios 
         Caption         =   "Comentários:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   6
         Top             =   2280
         Width           =   1575
      End
      Begin VB.Label lblCumprimentoPrazo 
         Caption         =   "Cumprimento de prazo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1700
         TabIndex        =   4
         Top             =   1755
         Width           =   2040
      End
      Begin VB.Label lblQuantidadeSolicitado 
         Caption         =   "Quantidade conforme solicitado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   900
         TabIndex        =   3
         Top             =   1320
         Width           =   2775
      End
      Begin VB.Label lblProdutoServico 
         Caption         =   "Produto/Serviço conforme especificação:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   900
         Width           =   3975
      End
      Begin VB.Label lblQualidadeAtendimento 
         Caption         =   "Qualidade do atendimendo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1320
         TabIndex        =   1
         Top             =   480
         Width           =   2415
      End
   End
End
Attribute VB_Name = "frmRetornoFornecimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Ok As Boolean


Private Sub CmdGravar_Click()

    Dim XLT_SQL As String
    Dim XLO_RetornoFornecimento As Object

    If OptAtendeu1.Value = False And OptNaoAtendeu1.Value = False Then
         MsgBox "É obrigatório informar uma resposta para Qualidade do Atendimento", vbCritical, "ATENÇÃO"
         Exit Sub
    End If
    
    If OptAtendeu2.Value = False And OptNaoAtendeu2.Value = False Then
         MsgBox "É obrigatório informar uma resposta para Produto/Serviço conforme especificação", vbCritical, "ATENÇÃO"
         Exit Sub
    End If
    
    If OptAtendeu3.Value = False And OptNaoAtendeu3.Value = False Then
         MsgBox "É obrigatório informar uma resposta para Quantidade conforme solicitado", vbCritical, "ATENÇÃO"
         Exit Sub
    End If
    
    If OptAtendeu4.Value = False And OptNaoAtendeu4.Value = False Then
         MsgBox "É obrigatório informar uma resposta para Cumprimento do prazo", vbCritical, "ATENÇÃO"
         Exit Sub
    End If
    
    Conexao.BeginTrans

    XLT_SQL = "INSERT INTO RetornoFornecimento (aufo_cd_Codigo, func_cd_Funcionario, refo_dt_Data, refo_tx_Comentarios) VALUES (" & TelaAF.Adodc1.Recordset.Fields("aufo_cd_Codigo") & "," & func_cd_operador & ", '" & Format(DtpData.Value, "mm/dd/yyyy") & "', '" & FunNulo(TxtComentarios.Text) & "')"
    
    Conexao.Execute XLT_SQL
    
    SubQOpenRecordset XLO_RetornoFornecimento, "SELECT refo_cd_Codigo FROM RetornoFornecimento WHERE aufo_cd_Codigo = " & TelaAF.Adodc1.Recordset.Fields("aufo_cd_Codigo"), Dinamico
    
    XLT_SQL = "INSERT INTO AvaliacaoRetornoFornecimento (refo_cd_Codigo, avrf_tx_Pergunta, avrf_bl_Resposta) VALUES (" & XLO_RetornoFornecimento!refo_cd_Codigo & ", '" & lblQualidadeAtendimento.Caption & "', " & ChecaResposta(OptAtendeu1.Value) & ")"
    Conexao.Execute XLT_SQL
    
    XLT_SQL = "INSERT INTO AvaliacaoRetornoFornecimento (refo_cd_Codigo, avrf_tx_Pergunta, avrf_bl_Resposta) VALUES (" & XLO_RetornoFornecimento!refo_cd_Codigo & ", '" & lblProdutoServico.Caption & "', " & ChecaResposta(OptAtendeu2.Value) & ")"
    Conexao.Execute XLT_SQL
    
    XLT_SQL = "INSERT INTO AvaliacaoRetornoFornecimento (refo_cd_Codigo, avrf_tx_Pergunta, avrf_bl_Resposta) VALUES (" & XLO_RetornoFornecimento!refo_cd_Codigo & ", '" & lblQuantidadeSolicitado.Caption & "', " & ChecaResposta(OptAtendeu3.Value) & ")"
    Conexao.Execute XLT_SQL
    
    XLT_SQL = "INSERT INTO AvaliacaoRetornoFornecimento (refo_cd_Codigo, avrf_tx_Pergunta, avrf_bl_Resposta) VALUES (" & XLO_RetornoFornecimento!refo_cd_Codigo & ", '" & lblCumprimentoPrazo.Caption & "', " & ChecaResposta(OptAtendeu4.Value) & ")"
    Conexao.Execute XLT_SQL
    
    Conexao.CommitTrans
    
    MsgBox "Avaliação cadastrada.", vbInformation, "ATENÇÃO"
    Ok = True
    
    Unload Me
End Sub

Private Sub CmdSair_Click()
    Ok = False
    Unload Me
End Sub

Private Sub Form_Load()
    
    TxtEmissor.Text = XGT_USUARIO
    DtpData.Value = Format(Now, "dd/mm/yyyy")
    Ok = False

End Sub


Private Function ChecaResposta(opcao As Boolean) As Integer

    If opcao = True Then
        ChecaResposta = 1
    Else
        ChecaResposta = 0
    End If

End Function


