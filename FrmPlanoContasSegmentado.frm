VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmPlanoContasSegmentado 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastro de Contas Contábeis Segmentadas"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   7680
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc DatContaContabilReferencial 
      Height          =   330
      Left            =   2520
      Top             =   5040
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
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
      Caption         =   "DatContaContabilReferencial"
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
   Begin VB.Frame Frame1 
      Height          =   4935
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   7455
      Begin VB.Frame fraPlanoContasReferencial 
         Caption         =   "Conta Contábil do Plano Referencial"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   19
         Top             =   3840
         Width           =   7215
         Begin MSDataListLib.DataCombo CboContaContabilReferencial 
            Bindings        =   "FrmPlanoContasSegmentado.frx":0000
            Height          =   330
            Left            =   120
            TabIndex        =   20
            Top             =   315
            Width           =   6585
            _ExtentX        =   11615
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "plcr_tx_descricao"
            BoundColumn     =   "plcr_cd_planocontasreferencial"
            Text            =   "CboContaContabilReferencial"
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
         Begin Threed.SSCommand CmdLimparContaContabilReferencial 
            Height          =   330
            Left            =   6720
            TabIndex        =   21
            Top             =   300
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmPlanoContasSegmentado.frx":002A
            Picture         =   "FrmPlanoContasSegmentado.frx":047C
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Natureza ECD"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   890
         Left            =   120
         TabIndex        =   16
         Top             =   2880
         Width           =   7215
         Begin VB.ComboBox CboNaturezaECD 
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            ItemData        =   "FrmPlanoContasSegmentado.frx":058E
            Left            =   120
            List            =   "FrmPlanoContasSegmentado.frx":05A7
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   360
            Width           =   6585
         End
         Begin Threed.SSCommand CmdLimparNaturezaECD 
            Height          =   330
            Left            =   6720
            TabIndex        =   18
            Top             =   360
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmPlanoContasSegmentado.frx":05F1
            Picture         =   "FrmPlanoContasSegmentado.frx":0A43
         End
      End
      Begin VB.Frame FraTipo 
         Caption         =   "Tipo:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   1620
         TabIndex        =   5
         Top             =   2040
         Width           =   2865
         Begin VB.OptionButton OptSintetico 
            Caption         =   "Sintético"
            Height          =   255
            Left            =   1560
            TabIndex        =   7
            Top             =   300
            Width           =   1005
         End
         Begin VB.OptionButton OptAnalitico 
            Caption         =   "Analítico"
            Height          =   255
            Left            =   240
            TabIndex        =   6
            Top             =   300
            Value           =   -1  'True
            Width           =   990
         End
      End
      Begin VB.TextBox TxtCodReduzido 
         Height          =   315
         Left            =   1605
         MaxLength       =   7
         TabIndex        =   4
         Top             =   360
         Width           =   1320
      End
      Begin VB.TextBox TxtDescricao 
         Height          =   315
         Left            =   1605
         MaxLength       =   50
         TabIndex        =   3
         Top             =   1200
         Width           =   5430
      End
      Begin MSMask.MaskEdBox MskPlanoC 
         Height          =   315
         Left            =   1605
         TabIndex        =   8
         Top             =   780
         Width           =   2535
         _ExtentX        =   4471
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
         PromptChar      =   " "
      End
      Begin MSDataListLib.DataCombo CboLinhaNegocio 
         Bindings        =   "FrmPlanoContasSegmentado.frx":0B55
         Height          =   315
         Left            =   1620
         TabIndex        =   9
         Top             =   1680
         Width           =   4050
         _ExtentX        =   7144
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "line_tx_descricao"
         BoundColumn     =   "line_cd_linhanegocio"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand CmdLimparLinhaNegocio 
         Height          =   330
         Left            =   5700
         TabIndex        =   10
         Top             =   1680
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmPlanoContasSegmentado.frx":0B73
         Picture         =   "FrmPlanoContasSegmentado.frx":0FC5
      End
      Begin VB.Label LblCodReduzido 
         Alignment       =   1  'Right Justify
         Caption         =   "Código Reduzido:"
         Height          =   255
         Left            =   30
         TabIndex        =   15
         Top             =   420
         Width           =   1515
      End
      Begin VB.Label LblExemplo 
         Caption         =   "(Ex.: 01.02.023)"
         ForeColor       =   &H000000C0&
         Height          =   225
         Left            =   4260
         TabIndex        =   14
         Top             =   840
         Width           =   2670
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         Caption         =   "Descrição:"
         Height          =   255
         Left            =   30
         TabIndex        =   13
         Top             =   1260
         Width           =   1515
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         Caption         =   "Código Estruturado:"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   840
         Width           =   1425
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Linha de Negócio:"
         Height          =   255
         Left            =   60
         TabIndex        =   11
         Top             =   1680
         Width           =   1515
      End
   End
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   5040
      TabIndex        =   0
      Top             =   5040
      Width           =   1215
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   6360
      TabIndex        =   1
      Top             =   5040
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   120
      Top             =   5400
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "DatConta"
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
   Begin MSAdodcLib.Adodc DatLinhaNegocio 
      Height          =   330
      Left            =   120
      Top             =   5040
      Visible         =   0   'False
      Width           =   2400
      _ExtentX        =   4233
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
      Caption         =   "DatLinhaNegocio"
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
   Begin MSAdodcLib.Adodc DatNaturezaECD 
      Height          =   330
      Left            =   2520
      Top             =   5400
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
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
      Caption         =   "DatNaturezaECD"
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
Attribute VB_Name = "FrmPlanoContasSegmentado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdConfirmar_Click()
  Dim XLT_CLASSIFICACAO         As String
  Dim XLT_ULTCR                 As String
  Dim XLI_ULTNIVEL              As Integer
  Dim XLI_TAMNIVEL              As Integer
  Dim XLT_Natureza              As String
  Dim XLT_TIPO                  As String
  Dim XLT_ORCAMENTO             As String
  Dim XLT_NIVELSUP              As String
  Dim XLT_CODESTRUTSM           As String           'Código Estruturado sem máscara
  Dim XLO_EXISTE                As ADODB.Recordset
  Dim XLI_NATUCONT              As Integer          'Guarda a natureza contábil da conta
  Dim XLT_TAXAADM               As String
  Dim XLB_TRANSATIVA            As Boolean
  Dim XLT_BASECAIXA             As String           'Indica se a conta é Base Caixa (Compõe o relatório de fluxo de caixa
  Dim XLT_SLDANTERIOR           As String           'Indica se a conta irá compor o saldo anterior (relatório de fluxo de caixa
  Dim VLT_MSKPADRAO()           As String
  Dim VLT_MSKDIGITADA()         As String
  Dim X As Integer
  
  On Error GoTo Erro
    
  XLB_TRANSATIVA = False
  
 'Validação da Máscara
  VLT_MSKPADRAO() = Split(pPlanoCmascara, ".")
  VLT_MSKDIGITADA() = Split(MskPlanoC, ".")
  
  For X = LBound(VLT_MSKPADRAO) To UBound(VLT_MSKPADRAO)
      If Trim(VLT_MSKDIGITADA(X)) <> "" Then
          If Len(VLT_MSKPADRAO(X)) <> Len(VLT_MSKDIGITADA(X)) Then
               MsgBox "Máscara Inválida!", vbCritical + vbOKOnly, "ATENÇÃO"
               Exit Sub
          End If
      End If
  Next

  'Verifica se uma conta anterior já foi cadastrada
  XLT_NIVELSUP = FunVerificaContaAnt(MskPlanoC.Text)
  If XLT_NIVELSUP <> "" Then
    XGT_SQL = "SELECT * FROM PlanoContasSegmentado LEFT JOIN LinhaNegocio ON LinhaNegocio.line_cd_linhanegocio = PlanoContasSegmentado.line_cd_linhanegocio AND LinhaNegocio.empr_cd_empresa = PlanoContasSegmentado.empr_cd_empresa WHERE PlanoContasSegmentado.empr_cd_empresa = " & CStr(PCodEmpresa) & " AND plse_cd_estruturado = '" & XLT_NIVELSUP & "'"
    SubQOpenRecordset XLO_EXISTE, XGT_SQL, Estatico
    If XLO_EXISTE.EOF Then
      MsgBox "O cadastro de uma conta de um nível acima é obrigatório.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskPlanoC.SetFocus
      XLO_EXISTE.Close
      Exit Sub
    End If
    XLO_EXISTE.Close
  End If
    
  'Função para verificar preenchimento dos campos obrigatórios
  'Codigo estruturado
  MskPlanoC.PromptInclude = False
  If MskPlanoC.Text = "" Or TxtDescricao.Text = "" Or TxtCodReduzido.Text = "" Then
      MsgBox "O preenchimento dos campos Código Estrutural, Código Reduzido e Descrição são obrigatórios.", vbCritical + vbOKOnly, "ATENÇÃO"
      Exit Sub
  End If
  XLT_CODESTRUTSM = MskPlanoC.Text
  MskPlanoC.PromptInclude = True
    
  'Conta contábil já cadastrada
  If XInserir = "I" Then
    XGT_SQL = _
      "SELECT * FROM PlanoContasSegmentado WHERE " & _
      "(plse_cd_estruturado = '" & MskPlanoC.Text & _
      "' and empr_cd_empresa =" & PCodEmpresa & _
      ") or (plse_cd_CodReduzido = '" & TxtCodReduzido.Text & _
      "' and empr_cd_empresa =" & PCodEmpresa & ")"
    SubQOpenRecordset XLO_EXISTE, XGT_SQL, Dinamico
    If Not XLO_EXISTE.EOF Then
      MsgBox "O Código Estrutural ou o Código Reduzido já foram cadastrados. Tente outro.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskPlanoC.SetFocus
      XLO_EXISTE.Close
      Exit Sub
    End If
    XLO_EXISTE.Close
  End If
  
          
  XLI_ULTNIVEL = FunDefineUltimoNivel(MskPlanoC.Text)
  XLI_TAMNIVEL = FunTamanhoNivel(MskPlanoC.Text, XLI_ULTNIVEL)
    
  'Tipo da conta
  If OptAnalitico Then
      XLT_TIPO = "A"
  Else 'Sintético
      XLT_TIPO = "S"
  End If
    
  Conexao.BeginTrans
  XLB_TRANSATIVA = True
  If XInserir = "I" Then
    
        XGT_SQL = _
          "INSERT INTO PlanoContasSegmentado (" & _
          "  plse_cd_CodReduzido, " & _
          "  plse_cd_estruturado, " & _
          "  plse_cd_estruturadosm, " & _
          "  plse_tx_descricao, " & _
          "  plse_tx_tipo, " & _
          "  line_cd_linhanegocio, " & _
          "  plse_nr_NaturezaECD, " & _
          "  plcr_cd_planocontasreferencial, " & _
          "  empr_cd_empresa " & _
          "  ) "
          
        XGT_SQL = XGT_SQL & _
          "VALUES (" & _
            "'" & TxtCodReduzido.Text & "'," & _
            "'" & MskPlanoC.Text & "'," & _
            "'" & XLT_CODESTRUTSM & "'," & _
            "'" & TxtDescricao.Text & "'," & _
            "'" & XLT_TIPO & "',"
        
        If CStr(CboLinhaNegocio.BoundText) <> "" Then
            XGT_SQL = XGT_SQL & CboLinhaNegocio.BoundText & ","
        Else
            XGT_SQL = XGT_SQL & "null,"
        End If
        
        XGT_SQL = XGT_SQL & FunNuloBanco(CboNaturezaECD.ItemData(CboNaturezaECD.ListIndex)) & ","

        If CStr(CboContaContabilReferencial.BoundText) <> "" Then
            XGT_SQL = XGT_SQL & CboContaContabilReferencial.BoundText
        Else
            XGT_SQL = XGT_SQL & "null"
        End If
        
        XGT_SQL = XGT_SQL & ", " & PCodEmpresa & ")"
         

  Else 'Alteração
        'Inserido o campo cere_tx_EmpObr em 09/06/08 - Patrícia
        XGT_SQL = _
            "UPDATE PlanoContasSegmentado SET " & _
            " plse_tx_descricao = '" & FunNulo(TxtDescricao.Text) & "'," & _
            " plse_cd_estruturado = '" & MskPlanoC.Text & "'," & _
            " plse_cd_estruturadosm = '" & XLT_CODESTRUTSM & "'," & _
            " plse_tx_tipo = '" & XLT_TIPO & "', "

        If CStr(CboLinhaNegocio.BoundText) <> "" Then
            XGT_SQL = XGT_SQL & " line_cd_linhanegocio = " & CboLinhaNegocio.BoundText & ","
        Else
            XGT_SQL = XGT_SQL & " line_cd_linhanegocio = null,"
        End If
        
        XGT_SQL = XGT_SQL & " plse_nr_NaturezaECD = " & FunNuloBanco(CboNaturezaECD.ItemData(CboNaturezaECD.ListIndex)) & ","
        
        If CStr(CboContaContabilReferencial.BoundText) <> "" Then
            XGT_SQL = XGT_SQL & " plcr_cd_planocontasreferencial = " & CboContaContabilReferencial.BoundText
        Else
            XGT_SQL = XGT_SQL & " plcr_cd_planocontasreferencial = null"
        End If
      
        XGT_SQL = XGT_SQL & "  WHERE plse_cd_planocontasegmentado = '" & Chave & "'"
      
  End If
  Conexao.Execute XGT_SQL
  
  Conexao.CommitTrans
    
  XGB_RESPOSTA = True
  Unload Me
  Exit Sub

Erro:
  If XLB_TRANSATIVA Then Conexao.RollbackTrans
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "ATENÇÃO"
  Exit Sub
End Sub

Private Sub CmdLimparContaContabilReferencial_Click()
    CboContaContabilReferencial.BoundText = 0
End Sub

Private Sub CmdLimparLinhaNegocio_Click()
 CboLinhaNegocio.BoundText = 0
    CboLinhaNegocio.Text = ""
End Sub

Private Sub CmdLimparNaturezaECD_Click()
    CboNaturezaECD.ListIndex = 0
End Sub

Private Sub CmdSair_Click()
  XGB_RESPOSTA = False
  Unload Me
End Sub



Private Sub Form_Load()
  Dim XLO_RSCONTA As New ADODB.Recordset
  Dim XLO_NOTA As New ADODB.Recordset

    XGT_SQL = _
        "SELECT plcr_cd_planocontasreferencial, plcr_tx_codigoestruturado, plcr_tx_codigoestruturado + ' - ' +  plcr_tx_descricao plcr_tx_descricao " & vbCrLf & _
        "FROM " & vbCrLf & _
        "PlanoContasReferencial " & vbCrLf & _
        "WHERE (plcr_dt_fimvalidade IS NULL OR plcr_dt_fimvalidade <= CAST(FLOOR(CAST( getdate() AS float)) AS datetime)) " & vbCrLf & _
        "AND convert(decimal(18,2), plcr_tx_versao) = (select distinct max(convert(decimal(18,2), plcr_tx_versao)) from PlanoContasReferencial)  " & vbCrLf & _
        "AND plcr_nr_tipoplano = ISNULL((SELECT empr_nr_TipoPlanoReferencial FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa & "),0) " & _
        "ORDER BY plcr_tx_codigoestruturado "
    subConectarControleDadosNV DatContaContabilReferencial, XGT_SQL, Estatico

    subConectarControleDados DatLinhaNegocio, "SELECT * FROM LinhaNegocio WHERE empr_cd_empresa =  " & CStr(PCodEmpresa), Estatico
    
  subConectarControleDados DatConta, _
    "SELECT * FROM ConsGENPSegmentadoCombo " & _
    "WHERE empr_cd_empresa = " & PCodEmpresa & _
    "  AND plse_tx_tipo = 'A' " & _
    "ORDER BY plse_tx_descricao", _
    Estatico
  MskPlanoC.Mask = pPlanoCmascara
  LblExemplo.Caption = "(Ex.: " & pPlanoCmascara & ")"

  If XInserir = "I" Then
    Caption = "Cadastro de Conta Contábil "
  Else
    Caption = "Alteração de Conta Contábil"
  
    TxtCodReduzido.Enabled = False
    
    Set XLO_RSCONTA = Conexao.Execute("SELECT * FROM PlanoContasSegmentado  LEFT JOIN LinhaNegocio ON LinhaNegocio.line_cd_linhanegocio = PlanoContasSegmentado.line_cd_linhanegocio AND LinhaNegocio.empr_cd_empresa = PlanoContasSegmentado.empr_cd_empresa WHERE PlanoContasSegmentado.empr_cd_empresa = " & CStr(PCodEmpresa) & " AND plse_cd_planocontasegmentado = " & Chave)
    'Codigo reduzido
    TxtCodReduzido.Text = XLO_RSCONTA("plse_cd_CodReduzido").Value
    'Codigo estruturado
    MskPlanoC.PromptInclude = False
    MskPlanoC.Text = XLO_RSCONTA("plse_cd_estruturado").Value
    MskPlanoC.PromptInclude = True
    'Descricao
    TxtDescricao.Text = XLO_RSCONTA("plse_tx_descricao").Value
    
    If IsNull(XLO_RSCONTA("plcr_cd_planocontasreferencial")) Then
        CboContaContabilReferencial.Text = ""
    Else
        CboContaContabilReferencial.BoundText = XLO_RSCONTA("plcr_cd_planocontasreferencial")
    End If
    
    If XLO_RSCONTA("line_cd_linhanegocio") <> vbNull Then
        CboLinhaNegocio.BoundText = XLO_RSCONTA("line_cd_linhanegocio")
    Else
        CboLinhaNegocio.BoundText = 0
    End If
    
    If Not IsNull(XLO_RSCONTA("plse_nr_NaturezaECD").Value) Then
    
        CboNaturezaECD.ListIndex = IndiceCboNaturezaECD(XLO_RSCONTA("plse_nr_NaturezaECD").Value)
    Else
        CboNaturezaECD.ListIndex = 0
        
    End If
    
    If XLO_RSCONTA("plse_tx_tipo").Value = "A" Then
        
        OptAnalitico.Value = True
    Else
        OptSintetico.Value = True
        
    End If

    
    XLO_RSCONTA.Close
  End If
    

'**Inicio - Larissa Moura 28/05/08
    'Desabilita a opção de mudar o tipo da conta contábil
    'FraTipo.Enabled = False
    'OptAnalitico.Enabled = False
    'OptSintetico.Enabled = False
'**Fim - Larissa Moura 28/05/08
End Sub

Private Function IndiceCboNaturezaECD(codigo As Integer) As Integer
    
    Dim indice As Integer
    indice = 0
    
    Select Case codigo
        Case 1
            indice = 1
        Case 2
            indice = 2
        Case 3
            indice = 3
        Case 4
             indice = 4
        Case 5
             indice = 5
        Case 9
             indice = 6
    End Select
    
    IndiceCboNaturezaECD = indice
    
End Function

Private Sub MskPlanoC_LostFocus()
    Dim VLT_MSKDIGITADA() As String
    Dim X As Integer

    VLT_MSKDIGITADA() = Split(MskPlanoC, ".")

    For X = LBound(VLT_MSKDIGITADA) To UBound(VLT_MSKDIGITADA)
        If Trim(VLT_MSKDIGITADA(X)) = "" Then
            OptSintetico.Value = True
            Exit Sub
        End If
    Next
    
    OptAnalitico.Value = True
End Sub

Private Sub TxtCodReduzido_LostFocus()
  If TxtCodReduzido.Text <> "" And Mid(XGT_MSKCODREDUZIDO, 1, 1) = "0" Then
    TxtCodReduzido.Text = Format(TxtCodReduzido.Text, XGT_MSKCODREDUZIDO)
  End If
End Sub

