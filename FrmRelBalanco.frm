VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBalanco 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Balanço"
   ClientHeight    =   3450
   ClientLeft      =   4905
   ClientTop       =   4995
   ClientWidth     =   6210
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelBalanco.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3450
   ScaleWidth      =   6210
   Begin VB.Frame Frame1 
      Caption         =   "Saldo:"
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
      Left            =   3300
      TabIndex        =   10
      Top             =   60
      Width           =   2835
      Begin VB.OptionButton Option2 
         Caption         =   "Do Mês"
         Height          =   195
         Left            =   1620
         TabIndex        =   12
         Top             =   360
         Width           =   1035
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Acumulado"
         Height          =   195
         Left            =   240
         TabIndex        =   11
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame FraContas 
      Caption         =   "Contas:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   60
      TabIndex        =   5
      Top             =   960
      Width           =   6075
      Begin VB.TextBox TxtNivelMax 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1320
         TabIndex        =   8
         Top             =   360
         Width           =   855
      End
      Begin VB.OptionButton OptTodas 
         Caption         =   "Todas as Contas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   2520
         TabIndex        =   7
         Top             =   480
         Width           =   1575
      End
      Begin VB.OptionButton OptContasSaldo 
         Caption         =   "Apenas com saldo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   4140
         TabIndex        =   6
         Top             =   480
         Width           =   1635
      End
      Begin MSAdodcLib.Adodc DatContaFim 
         Height          =   330
         Left            =   2700
         Top             =   1260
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
         Caption         =   "DatContaFim"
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
      Begin MSAdodcLib.Adodc DatContaIni 
         Height          =   330
         Left            =   2700
         Top             =   840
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
         Caption         =   "DatContaIni"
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
      Begin Threed.SSCommand CmdLimparIni 
         Height          =   330
         Left            =   5580
         TabIndex        =   13
         Top             =   840
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "FrmRelBalanco.frx":2AFA
         Picture         =   "FrmRelBalanco.frx":2F4C
      End
      Begin MSMask.MaskEdBox MskcontaIni 
         Height          =   330
         Left            =   1140
         TabIndex        =   14
         Top             =   840
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin Threed.SSCommand CmdLimparFim 
         Height          =   330
         Left            =   5580
         TabIndex        =   15
         Top             =   1260
         Width           =   345
         _Version        =   65536
         _ExtentX        =   609
         _ExtentY        =   582
         _StockProps     =   78
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "FrmRelBalanco.frx":305E
         Picture         =   "FrmRelBalanco.frx":34B0
      End
      Begin MSMask.MaskEdBox MskcontaFim 
         Height          =   330
         Left            =   1140
         TabIndex        =   16
         Top             =   1260
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   582
         _Version        =   393216
         PromptInclude   =   0   'False
         MaxLength       =   7
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo CboContasIni 
         Bindings        =   "FrmRelBalanco.frx":35C2
         Height          =   330
         Left            =   1980
         TabIndex        =   17
         Top             =   840
         Width           =   3585
         _ExtentX        =   6324
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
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
      Begin MSDataListLib.DataCombo CboContasFim 
         Bindings        =   "FrmRelBalanco.frx":35DC
         Height          =   330
         Left            =   1980
         TabIndex        =   18
         Top             =   1260
         Width           =   3585
         _ExtentX        =   6324
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "desccombo"
         BoundColumn     =   "plco_cd_codreduzido"
         Text            =   ""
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
      Begin VB.Label LblConta 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Inicial:"
         Height          =   195
         Left            =   60
         TabIndex        =   20
         Top             =   960
         Width           =   1005
      End
      Begin VB.Label LblContaPL 
         Alignment       =   1  'Right Justify
         Caption         =   "Conta Final:"
         Height          =   195
         Left            =   150
         TabIndex        =   19
         Top             =   1380
         Width           =   915
      End
      Begin VB.Label LblNivelMax 
         Alignment       =   1  'Right Justify
         Caption         =   "Nivel Maximo :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.Frame Periodo 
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
      Width           =   3135
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Top             =   300
         Width           =   1260
         _ExtentX        =   2223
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
         Format          =   24576003
         CurrentDate     =   37460
      End
      Begin VB.Label LblMA 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   300
         TabIndex        =   4
         Top             =   360
         Width           =   795
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   3480
      TabIndex        =   1
      Top             =   2940
      Width           =   1215
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4860
      TabIndex        =   0
      Top             =   2940
      Width           =   1215
   End
End
Attribute VB_Name = "FrmRelBalanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim XControle, XBanco, XAgencia, XConta As String


Private Sub CboContasFim_Change()
If CboContasFim.Text <> "" Then
    DatContaFim.Recordset.Bookmark = CboContasFim.SelectedItem
    If DatContaFim.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContasFim.BoundText = MskcontaFim.Text
      CboContasFim.SetFocus
      Exit Sub
    End If
    MskcontaFim.Text = CboContasFim.BoundText
  End If
End Sub

Private Sub CboContasIni_Change()
If CboContasIni.Text <> "" Then
    DatContaIni.Recordset.Bookmark = CboContasIni.SelectedItem
    If DatContaIni.Recordset.Fields("plco_tx_tipo") <> "A" Then
      MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
      CboContasIni.BoundText = MskcontaIni.Text
      CboContasIni.SetFocus
      Exit Sub
    End If
    MskcontaIni.Text = CboContasIni.BoundText
  End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub


Private Sub CmdImprimir_Click()
 'Verificações
  If TxtNivelMax.Text = "" Then
    MsgBox "Você deve informar o Nível Máximo", vbCritical, "Erro"
    TxtNivelMax.SetFocus
    Exit Sub
  End If
  If (CboContasIni.Enabled) And (CboContasIni.Text = "") Then
    MsgBox "Você deve Selecionar uma Conta Inicial", vbCritical, "Erro"
    CboContasIni.SetFocus
    Exit Sub
  End If
  If (CboContasFim.Enabled) And (CboContasFim.Text = "") Then
    MsgBox "Você deve Selecionar uma Conta Final", vbCritical, "Erro"
    CboContasFim.SetFocus
    Exit Sub
  End If
  
End Sub

Private Sub CmdLimparFim_Click()
 CboContasFim.BoundText = 0
  CboContasFim.Text = ""
  MskcontaFim = ""
End Sub

Private Sub CmdLimparIni_Click()
 CboContasIni.BoundText = 0
 CboContasIni.Text = ""
  MskcontaIni = ""
End Sub

Private Sub Form_Load()
    Dim Diferencial As Integer
    
    subManutencaoJanelasAtivas "I", "FrmRelBalanco"
    XControle = ""
    subConectarControleDadosNV DatContaIni, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    subConectarControleDadosNV DatContaFim, "SELECT * FROM ConsGENPCcombo where empr_cd_empresa = " & PCodEmpresa & " and plco_tx_tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    Set Formulario = FrmRelBalanco
    'Distancia entre Cbo do Centro de Custo para o Fra de Status
    'Diferencial = FraStatus.Top - CboPcr.Top
    
End Sub

Private Sub MskcontaFim_Change()
If MskcontaFim.Text <> "" Then
    CboContasFim.BoundText = MskcontaFim.Text
    If CboContasFim.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaFim.SetFocus
    End If
  End If
End Sub

Private Sub MskcontaIni_Change()
If MskcontaIni.Text <> "" Then
    CboContasIni.BoundText = MskcontaIni.Text
    If CboContasIni.Text = "" Then
      MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskcontaIni.SetFocus
    End If
  End If
End Sub


