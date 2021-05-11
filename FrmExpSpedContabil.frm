VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExpSpedContabil 
   Caption         =   "ECD - Escrituração Contábil Digital"
   ClientHeight    =   9810
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9105
   LinkTopic       =   "EFD PIS/CONFINS"
   MaxButton       =   0   'False
   ScaleHeight     =   9810
   ScaleWidth      =   9105
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   345
      Left            =   7950
      TabIndex        =   22
      Top             =   9360
      Width           =   900
   End
   Begin VB.CommandButton CmdExportar 
      Caption         =   "&Exportar"
      Height          =   345
      Left            =   6800
      TabIndex        =   21
      Top             =   9360
      Width           =   1020
   End
   Begin Threed.SSPanel SSPanel3 
      Height          =   9045
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8850
      _Version        =   65536
      _ExtentX        =   15610
      _ExtentY        =   15954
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
      Begin VB.Frame Frame2 
         Caption         =   "Exportação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   120
         TabIndex        =   48
         Top             =   100
         Width           =   8535
         Begin VB.OptionButton optPlanoSegmentado 
            Caption         =   "Plano de Contas (Segmentado)"
            Height          =   375
            Left            =   4200
            TabIndex        =   50
            Top             =   240
            Width           =   2775
         End
         Begin VB.OptionButton optPlanoNormal 
            Caption         =   "Plano de Contas (Normal)"
            Height          =   375
            Left            =   120
            TabIndex        =   49
            Top             =   240
            Value           =   -1  'True
            Width           =   2295
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Dados do Signatário"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   120
         TabIndex        =   37
         Top             =   7200
         Width           =   8535
         Begin VB.TextBox txtNomeSignatario 
            Height          =   330
            Left            =   1695
            MaxLength       =   100
            TabIndex        =   19
            Top             =   675
            Width           =   6650
         End
         Begin VB.TextBox txtCRCSignatario 
            Height          =   330
            Left            =   4440
            MaxLength       =   15
            TabIndex        =   18
            Top             =   240
            Width           =   1815
         End
         Begin VB.ComboBox cboQualificacaoSignatario 
            Height          =   315
            ItemData        =   "FrmExpSpedContabil.frx":0000
            Left            =   1680
            List            =   "FrmExpSpedContabil.frx":0054
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   1200
            Width           =   6690
         End
         Begin MSMask.MaskEdBox mskCPFSignatario 
            Height          =   330
            Left            =   1695
            TabIndex        =   17
            Top             =   240
            Width           =   2085
            _ExtentX        =   3678
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   11
            PromptChar      =   " "
         End
         Begin VB.Label Label7 
            Height          =   285
            Left            =   120
            TabIndex        =   42
            Top             =   2040
            Width           =   645
         End
         Begin VB.Label Label6 
            Caption         =   "Nome:"
            Height          =   285
            Left            =   135
            TabIndex        =   41
            Top             =   750
            Width           =   555
         End
         Begin VB.Label Label5 
            Caption         =   "CPF:"
            Height          =   285
            Left            =   135
            TabIndex        =   40
            Top             =   360
            Width           =   645
         End
         Begin VB.Label Label4 
            Caption         =   "CRC:"
            Height          =   255
            Left            =   3960
            TabIndex        =   39
            Top             =   360
            Width           =   495
         End
         Begin VB.Label Label3 
            Caption         =   "Qualificação do Assinante:"
            Height          =   405
            Left            =   120
            TabIndex        =   38
            Top             =   1080
            Width           =   1275
         End
      End
      Begin VB.Frame fraTipoEscrituracao 
         Caption         =   "Tipo de Escrituração"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1935
         Left            =   150
         TabIndex        =   35
         Top             =   900
         Width           =   4350
         Begin VB.OptionButton OptTipoA 
            Caption         =   "A - Livro Diário Auxiliar com Escrituração Resumida"
            Height          =   375
            Left            =   120
            TabIndex        =   52
            Top             =   1080
            Width           =   3975
         End
         Begin VB.OptionButton OptTipoR 
            Caption         =   "R - Livro Diário (com escrituração auxiliar)"
            Height          =   375
            Left            =   120
            TabIndex        =   51
            Top             =   720
            Width           =   4095
         End
         Begin VB.OptionButton OptTipoB 
            Caption         =   "B - Livro Balancetes Diários e Balanços"
            Height          =   375
            Left            =   120
            TabIndex        =   2
            Top             =   1440
            Width           =   3135
         End
         Begin VB.OptionButton optTipoG 
            Caption         =   "G - Livro Diário (completo, sem escrituração auxiliar)"
            Height          =   375
            Left            =   120
            TabIndex        =   1
            Top             =   360
            Value           =   -1  'True
            Width           =   4095
         End
      End
      Begin VB.Frame fraOutrasInformacoes 
         Caption         =   "Outras Informações"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   120
         TabIndex        =   31
         Top             =   2880
         Width           =   8535
         Begin VB.ComboBox CboIndicadorNIRE 
            Height          =   315
            ItemData        =   "FrmExpSpedContabil.frx":0208
            Left            =   2595
            List            =   "FrmExpSpedContabil.frx":0212
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1125
            Width           =   5775
         End
         Begin VB.TextBox txtNumeroLivro 
            Height          =   300
            Left            =   6840
            MaxLength       =   100
            TabIndex        =   9
            Top             =   1560
            Width           =   1515
         End
         Begin MSComCtl2.DTPicker dtpArquivamentoAtos 
            Height          =   315
            Left            =   6840
            TabIndex        =   5
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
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
            CustomFormat    =   "MM/yyyy"
            Format          =   85852161
            CurrentDate     =   38168.6137615741
         End
         Begin MSComCtl2.DTPicker dtpArquivamentoConversao 
            Height          =   315
            Left            =   6840
            TabIndex        =   6
            Top             =   680
            Width           =   1515
            _ExtentX        =   2672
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
            Format          =   85852161
            CurrentDate     =   38168.6137615741
         End
         Begin MSMask.MaskEdBox mskNIRE 
            Height          =   330
            Left            =   2580
            TabIndex        =   8
            Top             =   1560
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            PromptChar      =   " "
         End
         Begin VB.Label Label9 
            Caption         =   "Indicador de existência de NIRE:"
            Height          =   255
            Left            =   120
            TabIndex        =   44
            Top             =   1140
            Width           =   3855
         End
         Begin VB.Label lblNire 
            Caption         =   "NIRE:"
            Height          =   255
            Left            =   120
            TabIndex        =   43
            Top             =   1580
            Width           =   615
         End
         Begin VB.Label LblJuntacomercial 
            Caption         =   "Data Arquivamento Atos Constitutivos:"
            Height          =   345
            Left            =   120
            TabIndex        =   34
            Top             =   360
            Width           =   4050
         End
         Begin VB.Label LblDtImpressao 
            Caption         =   "Data de arquivamento do ato de conversão de sociedade simples em sociedade empresária:"
            Height          =   405
            Left            =   120
            TabIndex        =   33
            Top             =   740
            Width           =   7005
         End
         Begin VB.Label LblNumLivro 
            Caption         =   "Livro nº:"
            Height          =   225
            Left            =   5500
            TabIndex        =   32
            Top             =   1580
            Width           =   780
         End
      End
      Begin VB.Frame fraPeriodoBaseDeclaracao 
         Caption         =   "Período"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   4590
         TabIndex        =   27
         Top             =   900
         Width           =   4095
         Begin MSComCtl2.DTPicker txtPeriodoBaseInicial 
            Height          =   315
            Left            =   2460
            TabIndex        =   3
            Top             =   250
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   85852163
            CurrentDate     =   40179
         End
         Begin MSComCtl2.DTPicker txtPeriodoBaseFinal 
            Height          =   315
            Left            =   2460
            TabIndex        =   4
            Top             =   700
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   85852163
            CurrentDate     =   40179
         End
         Begin VB.Label lblTituloPeriodoBaseFinal 
            Caption         =   "Término:"
            Height          =   285
            Left            =   120
            TabIndex        =   29
            Top             =   700
            Width           =   645
         End
         Begin VB.Label lblPeriodoBaseInicial 
            Caption         =   "Início:"
            Height          =   285
            Left            =   120
            TabIndex        =   28
            Top             =   250
            Width           =   645
         End
      End
      Begin VB.Frame FraDadosContador 
         Caption         =   "Dados do Contador"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   120
         TabIndex        =   23
         Top             =   5040
         Width           =   8535
         Begin VB.TextBox txtTelefoneContador 
            Height          =   330
            Left            =   1680
            MaxLength       =   14
            TabIndex        =   14
            Top             =   1080
            Width           =   2085
         End
         Begin VB.TextBox txtEmailContador 
            Height          =   330
            Left            =   4500
            MaxLength       =   60
            TabIndex        =   15
            Top             =   1100
            Width           =   3855
         End
         Begin VB.ComboBox CboUFCRC 
            Height          =   315
            ItemData        =   "FrmExpSpedContabil.frx":0296
            Left            =   7500
            List            =   "FrmExpSpedContabil.frx":030E
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   240
            Width           =   855
         End
         Begin VB.ComboBox cboQualificacaoContador 
            Enabled         =   0   'False
            Height          =   315
            ItemData        =   "FrmExpSpedContabil.frx":0380
            Left            =   1680
            List            =   "FrmExpSpedContabil.frx":0389
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   1500
            Width           =   6690
         End
         Begin VB.TextBox txtCRCContador 
            Height          =   330
            Left            =   4440
            MaxLength       =   15
            TabIndex        =   11
            Top             =   270
            Width           =   1815
         End
         Begin VB.TextBox txtNomeContador 
            Height          =   330
            Left            =   1695
            MaxLength       =   100
            TabIndex        =   13
            Top             =   675
            Width           =   6650
         End
         Begin MSMask.MaskEdBox mskCPFContador 
            Height          =   330
            Left            =   1695
            TabIndex        =   10
            Top             =   270
            Width           =   2085
            _ExtentX        =   3678
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   11
            PromptChar      =   " "
         End
         Begin VB.Label Label12 
            Caption         =   "E-mail:"
            Height          =   255
            Left            =   3960
            TabIndex        =   47
            Top             =   1150
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Telefone:"
            Height          =   285
            Left            =   120
            TabIndex        =   46
            Top             =   1150
            Width           =   1395
         End
         Begin VB.Label Label10 
            Caption         =   "UF CRC:"
            Height          =   255
            Left            =   6550
            TabIndex        =   45
            Top             =   340
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Qualificação do Assinante:"
            Height          =   405
            Left            =   120
            TabIndex        =   36
            Top             =   1440
            Width           =   1275
         End
         Begin VB.Label Label8 
            Caption         =   "CRC:"
            Height          =   255
            Left            =   3960
            TabIndex        =   30
            Top             =   340
            Width           =   495
         End
         Begin VB.Label LblCPF 
            Caption         =   "CPF:"
            Height          =   285
            Left            =   135
            TabIndex        =   26
            Top             =   340
            Width           =   645
         End
         Begin VB.Label LblNome 
            Caption         =   "Nome:"
            Height          =   285
            Left            =   135
            TabIndex        =   25
            Top             =   750
            Width           =   555
         End
         Begin VB.Label Label1 
            Height          =   285
            Left            =   120
            TabIndex        =   24
            Top             =   2040
            Width           =   645
         End
      End
   End
   Begin MSComDlg.CommonDialog DlgSalvar 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmExpSpedContabil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub CboIndicadorNIRE_Click()
    If CboIndicadorNIRE.ListIndex = 0 Then
        mskNIRE.Enabled = False
    Else
        mskNIRE.Enabled = True
        mskNIRE.Text = ""
    End If
End Sub

Private Sub Form_Load()
    On Error GoTo HandlerError
    Me.MousePointer = vbHourglass
    Dim XLD_PERIODOBASEFINAL As Date
    
    txtPeriodoBaseInicial.Value = CDate("01/" & DateTime.Month(DateTime.Now) & "/" & DateTime.Year(DateTime.Now))
    txtPeriodoBaseFinal.Value = CDate("01/" & DateTime.Month(DateTime.Now) & "/" & DateTime.Year(DateTime.Now))
    
    cboQualificacaoContador.Text = "900 Contador"
    
    If PCliente = "APAE" Then
        optPlanoSegmentado.Enabled = True
    Else
        optPlanoSegmentado.Enabled = False
    End If
    
    Me.MousePointer = vbDefault
    Exit Sub
HandlerError:
    Me.MousePointer = vbDefault
    funTrataErros (ComMensagem)
End Sub

Private Sub rdbTipoDeclaracaoOriginal_Click()
    On Error GoTo HandlerError
    
    txtReciboEscrituracaoRetificadora.Enabled = False
    txtReciboEscrituracaoRetificadora.BackColor = &H8000000A
    txtReciboEscrituracaoRetificadora.Text = ""
                
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub rdbTipoDeclaracaoRetificadora_Click()
    On Error GoTo HandlerError
    
    txtReciboEscrituracaoRetificadora.Enabled = True
    txtReciboEscrituracaoRetificadora.BackColor = &H80000005
                
    Exit Sub
HandlerError:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdExportar_Click()
'On Error GoTo HandlerError
    Dim XLV_Mes As Variant

    XLV_Mes = funMesesAbertos(XGD_MESATUAL)
    If Not IsNull(XLV_Mes) Then
      MsgBox "Existem meses em aberto, favor realizar o fechamento para depois prosseguir." & _
      "Controle -> Controle de Meses.", vbCritical, "Meses em aberto"
        Exit Sub
    End If
    
    If (CboIndicadorNIRE.Text = "") Then
        MsgBox "Indicador de existência de NIRE é um campo obrigatório", vbCritical, "CAMPO OBRIGATÓRIO"
        Exit Sub
    End If
    If (CboIndicadorNIRE.ListIndex = 1) Then
        If (FunObrigatorioMSK(mskNIRE, "Número do NIRE é um campo obrigatório")) Then Exit Sub
    End If
    If (FunObrigatorioTXT(txtNumeroLivro, "Número do livro é um campo obrigatório")) Then Exit Sub
    If (FunObrigatorioMSK(mskCPFContador, "CPF do Contabilista é um campo obrigatório")) Then Exit Sub
    If (FunObrigatorioTXT(txtCRCContador, "CRC do Contabilista é um campo obrigatório")) Then Exit Sub
    If (CboUFCRC.Text = "") Then
        MsgBox "UF do CRC é um campo obrigatório", vbCritical, "CAMPO OBRIGATÓRIO"
        Exit Sub
    End If
    If (FunObrigatorioTXT(txtNomeContador, "Nome do Contabilista é um campo obrigatório")) Then Exit Sub
    If (FunObrigatorioMSK(mskCPFSignatario, "CPF do Signatário é um campo obrigatório")) Then Exit Sub
    If (FunObrigatorioTXT(txtNomeSignatario, "Nome do Signatário é um campo obrigatório")) Then Exit Sub
    'If (FunObrigatorioMSK(mskNIRE, "Número do NIRe é um campo obrigatório")) Then Exit Sub

    If (FunObrigatorioTXT(txtTelefoneContador, "Telefone do contador é um campo obrigatório")) Then Exit Sub
    If (FunObrigatorioTXT(txtEmailContador, "E-mail do contador é um campo obrigatório")) Then Exit Sub
    
    If (cboQualificacaoSignatario.Text = "") Then
        MsgBox "Qualificação do signatário é campo obrigatório", vbCritical, "CAMPO OBRIGATÓRIO"
        cboQualificacaoSignatario.SetFocus
        Exit Sub
    End If
    
    mskCPFContador.PromptInclude = False
    If Not FunConfereCPF(mskCPFContador.Text) Then
       MsgBox "CPF Invalido!", vbCritical, "Atenção!"
       mskCPFContador.SetFocus
       mskCPFContador.PromptInclude = True
       Exit Sub
     End If
    mskCPFContador.PromptInclude = True
    
    mskCPFSignatario.PromptInclude = False
    If Not FunConfereCPF(mskCPFSignatario.Text) Then
       MsgBox "CPF Invalido!", vbCritical, "Atenção!"
       mskCPFSignatario.SetFocus
       mskCPFSignatario.PromptInclude = True
       Exit Sub
     End If
    mskCPFSignatario.PromptInclude = True
    
    Me.MousePointer = vbHourglass
    Dim XLT_SQL As String
    Dim XLO_COMANDO As New ADODB.Command
    Dim XLO_EXPORTA As ADODB.Recordset
    

    With XLO_COMANDO
        .CommandTimeout = 0
        If optPlanoNormal.Value = True Then
            .CommandText = "pr_sel_SpedContabil"
        Else
            .CommandText = "pr_sel_SpedContabilPlanoSegmentado"
        End If
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = Conexao
        'Cria automaticamente todos os parâmetros dentro do objeto Comando
        .Parameters.Refresh
    End With

    'Adiciona os parâmetros a procedure
    XLO_COMANDO.Parameters(1).Value = PCodEmpresa
    XLO_COMANDO.Parameters(2).Value = CDate(txtPeriodoBaseInicial.Value)
    XLO_COMANDO.Parameters(3).Value = CDate(txtPeriodoBaseFinal.Value)
    If (optTipoG.Value = True) Then
        XLO_COMANDO.Parameters(4).Value = "G"
    ElseIf (OptTipoR.Value = True) Then
        XLO_COMANDO.Parameters(4).Value = "R"
    ElseIf (OptTipoA.Value = True) Then
        XLO_COMANDO.Parameters(4).Value = "A"
    Else
        XLO_COMANDO.Parameters(4).Value = "B"
    End If
    
    XLO_COMANDO.Parameters(5).Value = txtNumeroLivro.Text
    If (optTipoG.Value = True) Then
        XLO_COMANDO.Parameters(6).Value = "DIÁRIO GERAL"
    ElseIf (OptTipoR.Value = True) Then
        XLO_COMANDO.Parameters(6).Value = "DIÁRIO COM ESCRITURAÇÃO RESUMIDA"
    ElseIf (OptTipoA.Value = True) Then
        XLO_COMANDO.Parameters(6).Value = "DIÁRIO AUXILIAR"
    Else
        XLO_COMANDO.Parameters(6).Value = "BALANCETE"
    End If
    
    If (mskNIRE.Text <> "") Then XLO_COMANDO.Parameters(7).Value = mskNIRE.Text
    XLO_COMANDO.Parameters(8).Value = CDate(dtpArquivamentoAtos.Value)
    If Not IsNull(dtpArquivamentoConversao.Value) Then XLO_COMANDO.Parameters(9).Value = CDate(dtpArquivamentoConversao.Value) Else XLO_COMANDO.Parameters(9).Value = Null
    XLO_COMANDO.Parameters(10).Value = LTrim(RTrim(txtNomeSignatario.Text))
    XLO_COMANDO.Parameters(11).Value = LTrim(RTrim(mskCPFSignatario.Text))
    XLO_COMANDO.Parameters(12).Value = LTrim(RTrim(Mid(cboQualificacaoSignatario.Text, 5)))
    XLO_COMANDO.Parameters(13).Value = Mid(cboQualificacaoSignatario.Text, 1, 3)
    If Len(RTrim(LTrim(txtCRCSignatario.Text))) > 0 Then XLO_COMANDO.Parameters(14).Value = LTrim(RTrim(txtCRCSignatario.Text)) Else XLO_COMANDO.Parameters(14).Value = ""
    XLO_COMANDO.Parameters(15).Value = LTrim(RTrim(txtNomeContador.Text))
    XLO_COMANDO.Parameters(16).Value = LTrim(RTrim(mskCPFContador.Text))
    XLO_COMANDO.Parameters(17).Value = Mid(cboQualificacaoContador.Text, 5)
    XLO_COMANDO.Parameters(18).Value = Mid(cboQualificacaoContador.Text, 1, 3)
    If Len(RTrim(LTrim(txtCRCContador.Text))) > 0 Then XLO_COMANDO.Parameters(19).Value = LTrim(RTrim(txtCRCContador.Text))
    XLO_COMANDO.Parameters(20).Value = CboUFCRC.Text
    XLO_COMANDO.Parameters(21).Value = Mid(CboIndicadorNIRE.Text, 1, 1)
    XLO_COMANDO.Parameters(22).Value = LTrim(RTrim(txtTelefoneContador.Text))
    XLO_COMANDO.Parameters(23).Value = LTrim(RTrim(txtEmailContador.Text))
    
    Set XLO_EXPORTA = XLO_COMANDO.Execute
            
    DlgSalvar.Filter = "Exportação SPED ECD (*.txt)|*.txt"
    DlgSalvar.FileName = "SPED_ECD_-_" & Format(DateTime.Month(txtPeriodoBaseInicial.Value), "0#") & DateTime.Year(txtPeriodoBaseInicial.Value) & IIf(optTipoG.Value, "DIARIO", "BALANCO") & ".txt"
    DlgSalvar.DialogTitle = "Arquivo de Exportação SPED ECD"
    DlgSalvar.InitDir = "C:\"
    DlgSalvar.CancelError = True
    DlgSalvar.ShowSave
    
    If DlgSalvar.FileName = "" Then
        Exit Sub
    End If
    
    If DlgSalvar.FileName <> "" Then
        XGT_LOCALARQ = DlgSalvar.FileName
    End If
    
    Open XGT_LOCALARQ For Output As #1
        
    While Not XLO_EXPORTA.EOF
        Print #1, XLO_EXPORTA!Conteudo
        XLO_EXPORTA.MoveNext
    Wend
    Close #1
    XLO_EXPORTA.Close
       
    MsgBox "Exportação realizada com sucesso", vbInformation, "Informação"
    
    Me.MousePointer = vbDefault
    Exit Sub
'HandlerError:
'    Me.MousePointer = vbDefault
'    If Err.Source <> "CommonDialog" Then
'        funTrataErros (ComMensagem)
'    End If
End Sub

Private Sub cmdCancelar_Click()
    Unload Me
End Sub


Private Sub txtTelefoneContador_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub txtTelefoneContador_LostFocus()
  If Len(txtTelefoneContador) < 11 Then
        MsgBox "O campo telefone deve conter entre 11 e 14 caracteres. DDD + NÚMERO", vbInformation, "INFORMAÇÃO"
  End If
End Sub

Private Sub mskCPFContador_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub mskCPFSignatario_KeyPress(KeyAscii As Integer)
  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub




