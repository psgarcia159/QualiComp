VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form TelaLancamentos 
   Caption         =   "Lançamentos"
   ClientHeight    =   5730
   ClientLeft      =   1095
   ClientTop       =   555
   ClientWidth     =   12210
   FontTransparent =   0   'False
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   5730
   ScaleWidth      =   12210
   Visible         =   0   'False
   Begin Threed.SSPanel panGeral 
      Align           =   2  'Align Bottom
      Height          =   1980
      Left            =   0
      TabIndex        =   8
      Top             =   3750
      Width           =   12210
      _Version        =   65536
      _ExtentX        =   21537
      _ExtentY        =   3492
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
      BevelOuter      =   0
      Begin VB.CommandButton btnImpRubi 
         Caption         =   "I&mprRubi"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   8040
         TabIndex        =   41
         Top             =   960
         Width           =   975
      End
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   10080
         Top             =   840
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin Threed.SSPanel panLocalizar 
         Height          =   375
         Left            =   1140
         TabIndex        =   27
         Top             =   900
         Width           =   6855
         _Version        =   65536
         _ExtentX        =   12091
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "SSPanel1"
         BackColor       =   13160660
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.24
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Begin MSDataListLib.DataCombo cboLocalizar 
            Bindings        =   "TelaLancamentos.frx":0000
            Height          =   315
            Left            =   1620
            TabIndex        =   28
            Top             =   0
            Width           =   5160
            _ExtentX        =   9102
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "lanc_dt_data"
            BoundColumn     =   "titulo"
            Text            =   ""
         End
         Begin VB.Label lblLocalizar 
            Alignment       =   1  'Right Justify
            Caption         =   "Localizar Descrição:"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   0
            TabIndex        =   29
            Top             =   60
            Width           =   1530
         End
      End
      Begin Threed.SSPanel panValores 
         Height          =   735
         Left            =   0
         TabIndex        =   18
         Top             =   90
         Width           =   10275
         _Version        =   65536
         _ExtentX        =   18124
         _ExtentY        =   1296
         _StockProps     =   15
         BackColor       =   13160660
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Begin VB.Label lblSaldoDoc 
            Caption         =   "9.999.999,99"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   9240
            TabIndex        =   40
            Top             =   360
            Width           =   1035
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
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
            Height          =   195
            Left            =   8640
            TabIndex        =   39
            Top             =   360
            Width           =   555
         End
         Begin VB.Label lblCreditoDoc 
            Caption         =   "9.999.999,99"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7320
            TabIndex        =   38
            Top             =   360
            Width           =   1035
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            Caption         =   "Total de Créditos:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   5640
            TabIndex        =   37
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label lblDebitoDoc 
            Caption         =   "9.999.999,99"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4320
            TabIndex        =   36
            Top             =   360
            Width           =   1035
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            Caption         =   "Total de Débitos:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   2760
            TabIndex        =   35
            Top             =   360
            Width           =   1455
         End
         Begin VB.Label lblDocumento 
            Caption         =   "0000000000"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   960
            TabIndex        =   34
            Top             =   360
            Width           =   1515
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            Caption         =   "Doc. SPED:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   -120
            TabIndex        =   32
            Top             =   360
            Width           =   975
         End
         Begin VB.Label lblSaldo 
            Caption         =   "9.999.999,99"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7860
            TabIndex        =   26
            Top             =   0
            Width           =   1035
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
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
            Height          =   195
            Left            =   7200
            TabIndex        =   25
            Top             =   0
            Width           =   555
         End
         Begin VB.Label lblCredito 
            Caption         =   "9.999.999,99"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5940
            TabIndex        =   24
            Top             =   0
            Width           =   1035
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            Caption         =   "Total de Créditos:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   4320
            TabIndex        =   23
            Top             =   0
            Width           =   1515
         End
         Begin VB.Label lblDebito 
            Caption         =   "9.999.999,99"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3060
            TabIndex        =   22
            Top             =   0
            Width           =   1035
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            Caption         =   "Total de Débitos:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1500
            TabIndex        =   21
            Top             =   0
            Width           =   1455
         End
         Begin VB.Label lblLote 
            Caption         =   "01"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1020
            TabIndex        =   20
            Top             =   0
            Width           =   315
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            Caption         =   "Lote Atual:"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   19
            Top             =   0
            Width           =   915
         End
      End
      Begin Threed.SSPanel PanBotoes 
         Height          =   420
         Left            =   0
         TabIndex        =   9
         Top             =   1380
         Width           =   10500
         _Version        =   65536
         _ExtentX        =   18521
         _ExtentY        =   741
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
         BevelOuter      =   0
         Begin VB.CommandButton cmdImportarLancamentos 
            Caption         =   "I&mportar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   7920
            TabIndex        =   31
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton cmdExport 
            Height          =   330
            Left            =   10080
            Picture         =   "TelaLancamentos.frx":0015
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   60
            Width           =   375
         End
         Begin VB.CommandButton CmdAlterar 
            BackColor       =   &H00000000&
            Caption         =   "&Alterar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   2370
            TabIndex        =   17
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdExcluir 
            Caption         =   "&Excluir"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   3480
            TabIndex        =   16
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdRemoverFiltro 
            Caption         =   "Se&leções"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   4605
            TabIndex        =   15
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdOrdem 
            Caption         =   "&Ordem"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   5730
            TabIndex        =   14
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdImprimir 
            Caption         =   "Im&primir"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   6855
            TabIndex        =   13
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdSair 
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
            Height          =   330
            Left            =   9000
            TabIndex        =   12
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdInserir 
            BackColor       =   &H00000000&
            Caption         =   "&Inserir"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   1260
            TabIndex        =   11
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton CmdMapa 
            BackColor       =   &H00000000&
            Caption         =   "&Mapa"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   120
            TabIndex        =   10
            Top             =   60
            Width           =   975
         End
      End
      Begin VB.Line line1 
         X1              =   0
         X2              =   9060
         Y1              =   60
         Y2              =   60
      End
   End
   Begin Threed.SSPanel pnlDeletar 
      Height          =   1995
      Left            =   1920
      TabIndex        =   1
      Top             =   960
      Visible         =   0   'False
      Width           =   5415
      _Version        =   65536
      _ExtentX        =   9551
      _ExtentY        =   3519
      _StockProps     =   15
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   2
      BevelInner      =   1
      Begin VB.CommandButton Command2 
         Caption         =   "Confirmar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         TabIndex        =   6
         Top             =   1500
         Width           =   1215
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Cancelar"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   4020
         TabIndex        =   5
         Top             =   1500
         Width           =   1215
      End
      Begin VB.OptionButton optExcluirLanc 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir apenas o lançamento selecionado"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   300
         TabIndex        =   4
         Top             =   1140
         Value           =   -1  'True
         Width           =   4695
      End
      Begin VB.OptionButton optExcluirLote 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir todos os lançamentos do lote selecionado"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   300
         TabIndex        =   3
         Top             =   840
         Width           =   4695
      End
      Begin VB.OptionButton optExcluirData 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir todos os lançamentos da data selecionada"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   300
         TabIndex        =   2
         Top             =   540
         Width           =   4695
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Excluir Lançamento:"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   180
         TabIndex        =   7
         Top             =   180
         Width           =   2055
      End
   End
   Begin MSAdodcLib.Adodc ADODC1 
      Height          =   330
      Left            =   360
      Top             =   480
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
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
      Caption         =   "Lancamentos"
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
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Align           =   1  'Align Top
      Bindings        =   "TelaLancamentos.frx":01C4
      Height          =   3330
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12210
      _ExtentX        =   21537
      _ExtentY        =   5874
      _LayoutType     =   4
      _RowHeight      =   24
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data"
      Columns(0).DataField=   "Lanc_dt_data"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Lote"
      Columns(1).DataField=   "lanc_nr_Lote"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Lanc."
      Columns(2).DataField=   "lanc_cd_lanc"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Descrição do Lançamento"
      Columns(3).DataField=   "lanc_tx_Historico"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Valor Débito"
      Columns(4).DataField=   "ValorDebito"
      Columns(4).NumberFormat=   "Standard"
      Columns(4).EditMaskRight=   -1  'True
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Valor Crédito"
      Columns(5).DataField=   "ValorCredito"
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Conta Debito"
      Columns(6).DataField=   "CodEstContaDebito"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Descrição Conta Débito"
      Columns(7).DataField=   "DescContaDebito"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).Caption=   "C. Custo Debito"
      Columns(8).DataField=   "PcrDebito"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).Caption=   "Descrição C. de Custo Débito"
      Columns(9).DataField=   "DescPCRDebito"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "Conta Credito"
      Columns(10).DataField=   "CodEstContaCredito"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Descrição Conta Crédito"
      Columns(11).DataField=   "DescContaCredito"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "C. Custo Credito"
      Columns(12).DataField=   "PcrCredito"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Descrição C. de Custo Crédito"
      Columns(13).DataField=   "DescPCRCredito"
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).Caption=   "Origem"
      Columns(14).DataField=   "Origem"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).Caption=   "Documento"
      Columns(15).DataField=   "Documento"
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   16
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColMove=   -1  'True
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=16"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=1799"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1720"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=529"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(8)=   "Column(0)._MinWidth=1866887781"
      Splits(0)._ColumnProps(9)=   "Column(1).Width=1164"
      Splits(0)._ColumnProps(10)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(1)._WidthInPix=1085"
      Splits(0)._ColumnProps(12)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(13)=   "Column(1)._ColStyle=530"
      Splits(0)._ColumnProps(14)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(15)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(16)=   "Column(1)._MinWidth=114758156"
      Splits(0)._ColumnProps(17)=   "Column(2).Width=1085"
      Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=1005"
      Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=530"
      Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(24)=   "Column(2)._MinWidth=114758156"
      Splits(0)._ColumnProps(25)=   "Column(3).Width=4789"
      Splits(0)._ColumnProps(26)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(3)._WidthInPix=4710"
      Splits(0)._ColumnProps(28)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._ColStyle=528"
      Splits(0)._ColumnProps(30)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(31)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(32)=   "Column(3)._MinWidth=114758156"
      Splits(0)._ColumnProps(33)=   "Column(4).Width=1958"
      Splits(0)._ColumnProps(34)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(4)._WidthInPix=1879"
      Splits(0)._ColumnProps(36)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(37)=   "Column(4)._ColStyle=530"
      Splits(0)._ColumnProps(38)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(40)=   "Column(4)._MinWidth=114758156"
      Splits(0)._ColumnProps(41)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(42)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(44)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(45)=   "Column(5)._ColStyle=20"
      Splits(0)._ColumnProps(46)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(47)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(48)=   "Column(5)._MinWidth=114758156"
      Splits(0)._ColumnProps(49)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(50)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(52)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(53)=   "Column(6)._ColStyle=528"
      Splits(0)._ColumnProps(54)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(55)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(56)=   "Column(6)._MinWidth=114758156"
      Splits(0)._ColumnProps(57)=   "Column(7).Width=4260"
      Splits(0)._ColumnProps(58)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(59)=   "Column(7)._WidthInPix=4180"
      Splits(0)._ColumnProps(60)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(61)=   "Column(7)._ColStyle=20"
      Splits(0)._ColumnProps(62)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(63)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(64)=   "Column(7)._MinWidth=114758156"
      Splits(0)._ColumnProps(65)=   "Column(8).Width=2805"
      Splits(0)._ColumnProps(66)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(67)=   "Column(8)._WidthInPix=2725"
      Splits(0)._ColumnProps(68)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(69)=   "Column(8)._ColStyle=529"
      Splits(0)._ColumnProps(70)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(71)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(72)=   "Column(8)._MinWidth=114758156"
      Splits(0)._ColumnProps(73)=   "Column(9).Width=5318"
      Splits(0)._ColumnProps(74)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(75)=   "Column(9)._WidthInPix=5239"
      Splits(0)._ColumnProps(76)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(77)=   "Column(9)._ColStyle=20"
      Splits(0)._ColumnProps(78)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(79)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(80)=   "Column(9)._MinWidth=114758156"
      Splits(0)._ColumnProps(81)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(82)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(83)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(84)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(85)=   "Column(10)._ColStyle=528"
      Splits(0)._ColumnProps(86)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(87)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(88)=   "Column(10)._MinWidth=114758156"
      Splits(0)._ColumnProps(89)=   "Column(11).Width=4048"
      Splits(0)._ColumnProps(90)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(91)=   "Column(11)._WidthInPix=3969"
      Splits(0)._ColumnProps(92)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(93)=   "Column(11)._ColStyle=20"
      Splits(0)._ColumnProps(94)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(95)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(96)=   "Column(11)._MinWidth=114758156"
      Splits(0)._ColumnProps(97)=   "Column(12).Width=2831"
      Splits(0)._ColumnProps(98)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(99)=   "Column(12)._WidthInPix=2752"
      Splits(0)._ColumnProps(100)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(101)=   "Column(12)._ColStyle=529"
      Splits(0)._ColumnProps(102)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(103)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(104)=   "Column(12)._MinWidth=114758156"
      Splits(0)._ColumnProps(105)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(106)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(107)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(108)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(109)=   "Column(13)._ColStyle=20"
      Splits(0)._ColumnProps(110)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(111)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(112)=   "Column(13)._MinWidth=75646336"
      Splits(0)._ColumnProps(113)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(114)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(115)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(116)=   "Column(14)._EditAlways=0"
      Splits(0)._ColumnProps(117)=   "Column(14)._ColStyle=20"
      Splits(0)._ColumnProps(118)=   "Column(14).WrapText=1"
      Splits(0)._ColumnProps(119)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(120)=   "Column(14)._MinWidth=75646336"
      Splits(0)._ColumnProps(121)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(122)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(123)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(124)=   "Column(15)._EditAlways=0"
      Splits(0)._ColumnProps(125)=   "Column(15)._ColStyle=20"
      Splits(0)._ColumnProps(126)=   "Column(15).WrapText=1"
      Splits(0)._ColumnProps(127)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(128)=   "Column(15)._MinWidth=-1"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowDelete     =   -1  'True
      AllowUpdate     =   0   'False
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   2
      MultipleLines   =   0
      CellTipsWidth   =   0
      MultiSelect     =   2
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1,.valignment=2,.wraptext=-1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(27)  =   ":id=14,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(28)  =   ":id=14,.fontname=MS Sans Serif"
      _StyleDefs(29)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(30)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(31)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(32)  =   "Splits(0).EditorStyle:id=17,.parent=7,.wraptext=-1"
      _StyleDefs(33)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(34)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(35)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(36)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(37)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(38)  =   "Splits(0).Columns(0).Style:id=28,.parent=13,.alignment=2"
      _StyleDefs(39)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14,.alignment=2"
      _StyleDefs(40)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(41)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(42)  =   "Splits(0).Columns(1).Style:id=90,.parent=13,.alignment=1"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=87,.parent=14,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=88,.parent=15"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=89,.parent=17"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=86,.parent=13,.alignment=1"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=83,.parent=14,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=84,.parent=15"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=85,.parent=17"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=58,.parent=13,.alignment=0"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14,.alignment=2"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=62,.parent=13,.alignment=1"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=59,.parent=14,.alignment=2"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=60,.parent=15"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=61,.parent=17"
      _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=74,.parent=13"
      _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=71,.parent=14"
      _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=72,.parent=15"
      _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=73,.parent=17"
      _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=82,.parent=13,.alignment=0"
      _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=79,.parent=14,.alignment=2"
      _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=80,.parent=15"
      _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=81,.parent=17"
      _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=32,.parent=13"
      _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=29,.parent=14"
      _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=30,.parent=15"
      _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=31,.parent=17"
      _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=78,.parent=13,.alignment=2"
      _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=75,.parent=14,.alignment=2"
      _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=76,.parent=15"
      _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=77,.parent=17"
      _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=46,.parent=13"
      _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=43,.parent=14"
      _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=44,.parent=15"
      _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=45,.parent=17"
      _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=70,.parent=13,.alignment=0"
      _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=67,.parent=14,.alignment=2"
      _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=68,.parent=15"
      _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=69,.parent=17"
      _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=50,.parent=13"
      _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=47,.parent=14"
      _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=48,.parent=15"
      _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=49,.parent=17"
      _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=66,.parent=13,.alignment=2"
      _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=63,.parent=14,.alignment=2"
      _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=64,.parent=15"
      _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=65,.parent=17"
      _StyleDefs(90)  =   "Splits(0).Columns(13).Style:id=54,.parent=13"
      _StyleDefs(91)  =   "Splits(0).Columns(13).HeadingStyle:id=51,.parent=14"
      _StyleDefs(92)  =   "Splits(0).Columns(13).FooterStyle:id=52,.parent=15"
      _StyleDefs(93)  =   "Splits(0).Columns(13).EditorStyle:id=53,.parent=17"
      _StyleDefs(94)  =   "Splits(0).Columns(14).Style:id=98,.parent=13"
      _StyleDefs(95)  =   "Splits(0).Columns(14).HeadingStyle:id=95,.parent=14"
      _StyleDefs(96)  =   "Splits(0).Columns(14).FooterStyle:id=96,.parent=15"
      _StyleDefs(97)  =   "Splits(0).Columns(14).EditorStyle:id=97,.parent=17"
      _StyleDefs(98)  =   "Splits(0).Columns(15).Style:id=94,.parent=13"
      _StyleDefs(99)  =   "Splits(0).Columns(15).HeadingStyle:id=91,.parent=14"
      _StyleDefs(100) =   "Splits(0).Columns(15).FooterStyle:id=92,.parent=15"
      _StyleDefs(101) =   "Splits(0).Columns(15).EditorStyle:id=93,.parent=17"
      _StyleDefs(102) =   "Named:id=33:Normal"
      _StyleDefs(103) =   ":id=33,.parent=0"
      _StyleDefs(104) =   "Named:id=34:Heading"
      _StyleDefs(105) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(106) =   ":id=34,.wraptext=-1"
      _StyleDefs(107) =   "Named:id=35:Footing"
      _StyleDefs(108) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(109) =   "Named:id=36:Selected"
      _StyleDefs(110) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(111) =   "Named:id=37:Caption"
      _StyleDefs(112) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(113) =   "Named:id=38:HighlightRow"
      _StyleDefs(114) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(115) =   "Named:id=39:EvenRow"
      _StyleDefs(116) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(117) =   "Named:id=40:OddRow"
      _StyleDefs(118) =   ":id=40,.parent=33"
      _StyleDefs(119) =   "Named:id=41:RecordSelector"
      _StyleDefs(120) =   ":id=41,.parent=34"
      _StyleDefs(121) =   "Named:id=42:FilterBar"
      _StyleDefs(122) =   ":id=42,.parent=33"
   End
   Begin VB.Label Label5 
      Caption         =   "01"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   0
      TabIndex        =   33
      Top             =   0
      Width           =   315
   End
End
Attribute VB_Name = "TelaLancamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
    Option Explicit
'Variaveis que guardarão valores específicos de cada formulário
Dim PrimeiraVez As Boolean

Dim FRM_ContFil As Integer          'Contador que armazena o número de filtros ativos
Dim FRM_Ordem As String             ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_Campos_Obrig As String      ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TipoVar As String           ' Tipo do campo a ser filtrado
Dim FRM_FiltroOrig As String        ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FiltroAtual As String       ' Indica o filtro atual da tabela corrente
Dim FRM_filtra_especial As Integer  ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_Tem_Filtro As Boolean       ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_ConTelaOrdem As Integer     ' Indica o número de chaves utilizados para ordenação
Dim FRM_Quantid As Long             ' Quantidade de registros da tabela
Dim FRM_Filtrou As Boolean          ' Informa se Algum campo foi filtrado
Dim FRM_Ordens() As Integer         ' Vetor que mantem a ordem dos campos
Dim FRM_Filtros() As String         ' Array para armazenar os Filtros da Tabela
Dim FRM_BarraFerramentasPressionada As Boolean
Dim FRM_VariasVezes As Boolean      'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XInserir As String          'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XOrigem As String           'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLAtivo As String          'Atualizar o SQL Ativo após modificações de filtro e ordem

'*********************************************************************
' ROTINAS COMUNS A TODAS AS TELAS
'*********************************************************************


Sub subTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_ContFil = ContFil
        FRM_Ordem = Ordem
        FRM_Campos_Obrig = Campos_Obrig
        FRM_TipoVar = TipoVar
        FRM_FiltroOrig = FiltroOrig
        FRM_FiltroAtual = FiltroAtual
        FRM_filtra_especial = filtra_especial
        FRM_Tem_Filtro = Tem_Filtro
        FRM_ConTelaOrdem = ConTelaOrdem
        FRM_Quantid = Quantid
        FRM_Filtrou = Filtrou
        FRM_BarraFerramentasPressionada = BarraFerramentasPressionada
        FRM_VariasVezes = VariasVezes
        FRM_XInserir = XInserir
        FRM_XOrigem = XOrigem
        FRM_SQLAtivo = SQLAtivo
        
        ReDim FRM_Filtros(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_Ordens(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_Filtros(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_Ordens(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_ContFil
        Ordem = FRM_Ordem
        Campos_Obrig = FRM_Campos_Obrig
        TipoVar = FRM_TipoVar
        FiltroOrig = FRM_FiltroOrig
        FiltroAtual = FRM_FiltroAtual
        filtra_especial = FRM_filtra_especial
        Tem_Filtro = FRM_Tem_Filtro
        ConTelaOrdem = FRM_ConTelaOrdem
        Quantid = FRM_Quantid
        Filtrou = FRM_Filtrou
        BarraFerramentasPressionada = FRM_BarraFerramentasPressionada
        VariasVezes = FRM_VariasVezes
        XInserir = FRM_XInserir
        XOrigem = FRM_XOrigem
        SQLAtivo = FRM_SQLAtivo

        ReDim Filtros(UBound(FRM_Filtros, 1), UBound(FRM_Filtros, 2))
        ReDim Ordens(UBound(FRM_Ordens, 1))
        
        For Count = LBound(FRM_Filtros, 1) To UBound(FRM_Filtros, 1)
            For Count2 = LBound(FRM_Filtros, 2) To UBound(FRM_Filtros, 2)
                Filtros(Count, Count2) = FRM_Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_Ordens) To UBound(FRM_Ordens)
            Ordens(Count) = FRM_Ordens(Count)
        Next Count
    End If
End Sub

Private Sub subHabilitaBotoes()
    'Objetivo: Habilita os Botões da Tela
    CmdInserir.Enabled = True
    CmdAlterar.Enabled = True
    CmdExcluir.Enabled = True
    cmdSair.Enabled = True
    CmdImprimir.Enabled = True
    CmdOrdem.Enabled = True

    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       CmdRemoverFiltro.Enabled = False
    Else
       CmdRemoverFiltro.Enabled = True
    End If
End Sub

Private Sub subDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdRemoverFiltro.Enabled = False
    cmdSair.Enabled = False
    CmdImprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub

Private Sub SubAjustaTela()
  If (Me.Width >= 9180) And (Me.Height >= 5025) Then
    TDBGrid1.Height = Me.ScaleHeight - panGeral.Height
    panValores.Left = (panGeral.Width - panValores.Width) / 2
    panLocalizar.Left = (panGeral.Width - panLocalizar.Width) / 2
    PanBotoes.Left = (panGeral.Width - PanBotoes.Width) / 2
    line1.X2 = panGeral.Width
  Else
    If Me.Width < 9180 Then
      Me.Width = 9180
    Else
      Me.Height = 5025
    End If
  End If
End Sub



Private Sub SubAtualizarDados()
  Dim XLI_BOOKMARK As Integer
  
  If IsNull(TDBGrid1.Bookmark) Then
    XLI_BOOKMARK = 1
  Else
    XLI_BOOKMARK = TDBGrid1.Bookmark
  End If
  subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
  If Not Adodc1.Recordset.EOF Then
     If XLI_BOOKMARK <= Adodc1.Recordset.RecordCount Then
       TDBGrid1.Bookmark = XLI_BOOKMARK
     Else
       TDBGrid1.Bookmark = XLI_BOOKMARK - 1
     End If
   End If
'  If Not adodc1.Recordset.EOF Then XLO_BOOKMARK = adodc1.Recordset.Bookmark
'  subrecarregadadosNV adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
'  If Not XLO_BOOKMARK = Empty Then adodc1.Recordset.Bookmark = XLO_BOOKMARK
End Sub



Private Sub cboLocalizar_Click(Area As Integer)
  If Area = 2 Then
      If cboLocalizar.BoundText <> "" Then
         Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
      End If
  End If
End Sub

Private Sub cboLocalizar_KeyUp(KeyCode As Integer, Shift As Integer)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub cboLocalizar_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    If cboLocalizar.BoundText <> "" Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub

Private Sub cmdExport_Click()
    Dim sLine As String
    Dim tmpFile As String
    Dim outFile As String
    Dim i As Integer
    
    ' Sets the Dialog Title to Save File
    CommonDialog1.DialogTitle = "Salvar arquivo"

    ' Sets the File List box to Text File and All Files
    CommonDialog1.Filter = "Arquivo CSV (*.csv)|*.csv"

    ' Set the default files type to Text File
    CommonDialog1.FilterIndex = 1

    ' Sets the flags - Hide Read only, prompt to overwrite, and path must exist
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist

    ' Set dialog box so an error occurs if the dialogbox is cancelled
    CommonDialog1.CancelError = True

    ' Enables error handling to catch cancel error
    On Error Resume Next
    ' display the dialog box
    CommonDialog1.ShowSave
    If Err Then
        ' This code runs if the dialog was cancelled
        Exit Sub
    End If
    
    'Call your export function
    outFile = CommonDialog1.FileName
    tmpFile = outFile & ".tmp"
    

    TDBGrid1.ExportToDelimitedFile tmpFile, , ";"
 
    Close tmpFile
    
    'Now use this to add the Headers (to a new file)
    Open tmpFile For Input As #1
    Open outFile For Output As #2
 
    'Write Headers
    For i = 0 To TDBGrid1.Columns.Count - 1
         If i = 0 And TDBGrid1.Columns(i).Visible Then
             sLine = Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         ElseIf TDBGrid1.Columns(i).Visible Then
             sLine = sLine & ";" & Chr(34) & TDBGrid1.Columns(i).Caption & Chr(34)
         End If
    Next
 
    Print #2, sLine

     'Write contents of original file
    Do Until EOF(1)
         Line Input #1, sLine
         Print #2, sLine
    Loop
 
    Close #1
    Close #2
 
    Kill tmpFile
          
    Screen.MousePointer = vbDefault
    
    MsgBox "Total exportado: " & Adodc1.Recordset.RecordCount & " registros", vbInformation, "Informação"
    
End Sub

Private Sub cmdImportarLancamentos_Click()
On Error GoTo TrataErro

    
    Dim XLO_EXCEL As Excel.Application
    Dim XLO_WB As Excel.Workbook
    Dim XLO_WS As Excel.Worksheet
    Dim XLO_RS As ADODB.Recordset
    
    Dim XLT_CAMINHOARQUIVOEXCEL As String
    Dim XLI_LINHAARQUIVOEXCEL As Integer
    
    '### VARIAVEIS QUE SERAO UTILIZADAS PARA AS COLUNAS DEFINIDAS NO EXCEL
    Dim COLUNA_A As Integer
    Dim COLUNA_B As Integer
    Dim COLUNA_DATA As Integer
    Dim COLUNA_CR_DEBITO As Integer
    Dim COLUNA_CONTA_DEBITO As Integer
    Dim COLUNA_CR_CREDITO As Integer
    Dim COLUNA_CONTA_CREDITO As Integer
    Dim COLUNA_VALOR As Integer
    Dim COLUNA_HISTORICO As Integer
    
    
    '### VARIAVEIS QUE SERAO UTILIZADAS PARA ARMAZENAR O CODIGO DO CR E CONTA CONTABIL
    Dim XLI_CR_DEBITO As Long
    Dim XLI_CR_CREDITO As Long
    Dim XLI_CONTA_DEBITO As Long
    Dim XLI_CONTA_CREDITO As Long
    
    '### VARIAVEIS QUE SERAO UTILIZADAS PARA ARMAZENAR NUM ARRAY QUAIS LINHAS DO EXCEL FORAM IGNORADAS
    '### ELAS PODEM SER IGNORADAS PORQUE TANTO AS CONTA CONTABEIS (DEB E CRED), QUANTO OS CRs (DEB E CRED)
    '### QUE ESTAO EM SUAS RESPECTIVAS CÉLULAS, NÃO EXISTEM NO BANCO DE DADOS
    '### PODE-SE IGNORAR TAMBÉM LANÇAMENTOS QUE NÃO CONTÉM HISTÓRICO
    Dim XLV_LINHASIGNORADAS(1 To 9999, 1 To 3) As String
    Dim XLI_LINHAIGNORADA As Integer
    
    Dim COLUNA_LINHAIGNORADA As Integer
    Dim COLUNA_MENSAGEM As Integer
    Dim COLUNA_CONTEUDOLINHA As Integer
    
    Dim XLB_FLAGIMPORTAR As Boolean
    Dim XLI_REGISTROSIMPORTADOS As Integer
    
    
    XLB_FLAGIMPORTAR = True
    
    XLI_LINHAIGNORADA = 0
    
    COLUNA_LINHAIGNORADA = 1
    COLUNA_CONTEUDOLINHA = 2
    COLUNA_MENSAGEM = 3
    
    
    COLUNA_A = 1
    COLUNA_B = 2
    COLUNA_DATA = 3
    COLUNA_CR_DEBITO = 4
    COLUNA_CONTA_DEBITO = 5
    COLUNA_CR_CREDITO = 6
    COLUNA_CONTA_CREDITO = 7
    COLUNA_VALOR = 8
    COLUNA_HISTORICO = 9
    
    XLI_REGISTROSIMPORTADOS = 0
    
        
    With CommonDialog1
        .FileName = ""
        .Filter = "Arquivo Microsoft Excel (*.xls) |*.xls|" 'Sets the filter
        .ShowOpen
    End With
    
    XLT_CAMINHOARQUIVOEXCEL = CommonDialog1.FileName

    If XLT_CAMINHOARQUIVOEXCEL <> "" Then
        Set XLO_EXCEL = CreateObject("excel.application")
        Set XLO_WB = XLO_EXCEL.Workbooks.Open(XLT_CAMINHOARQUIVOEXCEL, False)
            
        If Not XLO_WB.Worksheets("LANÇAMENTOS CONTÁBEIS") Is Nothing Then
                    
            Set XLO_WS = XLO_WB.Worksheets("LANÇAMENTOS CONTÁBEIS")
                        
            XLI_LINHAARQUIVOEXCEL = 2
            
            While XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA) <> "" Or _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_DEBITO) <> "" Or _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_CREDITO) <> "" Or _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_VALOR) <> "" Or _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_HISTORICO) <> "" Or _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_B) <> ""
                
                If XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA) <> "" And _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_DEBITO) <> "" And _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_CREDITO) <> "" And _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_VALOR) <> "" And CDbl(IIf(IsNumeric(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_VALOR)), XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_VALOR), 0)) > 0 And _
                XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_HISTORICO) <> "" Then
                
                                XLB_FLAGIMPORTAR = True
                            
                                If Not FunMesAberto(CDate("01/" & Month(CDate(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA))) & "/" & Year(CDate(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA))))) Then
                                    XLB_FLAGIMPORTAR = False
                                    XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                    XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                    XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = Format(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA), "mm/yyyy")
                                    XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "O mês contábil " & Format(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA), "mm/yyyy") & " está fechado "

                                End If
                                
                                XLI_CR_DEBITO = 0
                                If XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_DEBITO) <> "" Then
                                    SubQOpenRecordset XLO_RS, "SELECT cere_cd_pcr FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & " AND cere_cd_Estruturado = '" & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_DEBITO) & "'", Estatico
                                    While Not XLO_RS.EOF
                                        If IsNull(XLO_RS!cere_cd_Pcr) Then
                                            XLB_FLAGIMPORTAR = False
                                            XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_DEBITO)
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "O CR " & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_DEBITO) & " não existe no banco de dados"
                                        Else
                                            XLI_CR_DEBITO = CLng(XLO_RS!cere_cd_Pcr)
                                        End If
                                        XLO_RS.MoveNext
                                    Wend
                                    XLO_RS.Close
                                    Set XLO_RS = Nothing
                                End If

                                XLI_CR_CREDITO = 0
                                If XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_CREDITO) <> "" Then
                                    SubQOpenRecordset XLO_RS, "SELECT cere_cd_pcr FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & " AND cere_cd_Estruturado = '" & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_CREDITO) & "'", Estatico
                                    While Not XLO_RS.EOF
                                        If IsNull(XLO_RS!cere_cd_Pcr) Then
                                            XLB_FLAGIMPORTAR = False
                                            XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_CREDITO)
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "O CR " & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CR_CREDITO) & " não existe no banco de dados"
                                        Else
                                            XLI_CR_CREDITO = CLng(XLO_RS!cere_cd_Pcr)
                                        End If
                                        XLO_RS.MoveNext
                                    Wend
                                    XLO_RS.Close
                                    Set XLO_RS = Nothing
                                End If

                                XLI_CONTA_DEBITO = 0
                                If XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_DEBITO) <> "" Then
                                    SubQOpenRecordset XLO_RS, "SELECT plco_cd_Conta FROM PlanoContas WHERE empr_cd_Empresa = " & PCodEmpresa & " AND plco_cd_codreduzido = '" & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_DEBITO) & "'", Estatico
                                    While Not XLO_RS.EOF
                                        If IsNull(XLO_RS!plco_cd_conta) Then
                                            XLB_FLAGIMPORTAR = False
                                            XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_DEBITO)
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "A conta " & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_DEBITO) & " não existe no banco de dados"
                                        Else
                                            XLI_CONTA_DEBITO = CLng(XLO_RS!plco_cd_conta)
                                        End If
                                        XLO_RS.MoveNext
                                    Wend
                                    XLO_RS.Close
                                    Set XLO_RS = Nothing
                                End If

                                XLI_CONTA_CREDITO = 0
                                If XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_CREDITO) <> "" Then
                                    SubQOpenRecordset XLO_RS, "SELECT plco_cd_Conta FROM PlanoContas WHERE empr_cd_Empresa = " & PCodEmpresa & " AND plco_cd_codreduzido = '" & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_CREDITO) & "'", Estatico
                                    While Not XLO_RS.EOF
                                        If IsNull(XLO_RS!plco_cd_conta) Then
                                            XLB_FLAGIMPORTAR = False
                                            XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_CREDITO)
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "A conta " & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA_CREDITO) & " não existe no banco de dados"
                                        Else
                                            XLI_CONTA_CREDITO = CLng(XLO_RS!plco_cd_conta)
                                        End If
                                        XLO_RS.MoveNext
                                    Wend
                                    XLO_RS.Close
                                    Set XLO_RS = Nothing
                                End If

                                If (XLB_FLAGIMPORTAR) Then
                                        Dim XLI_LOTE As Integer
                                        Dim XLI_LANC As Integer

                                        Dim XLO_RSLANC As New ADODB.Recordset


                                        XLI_LOTE = FunDefinirNumeroLote(CDate(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA)))
                                        XLI_LANC = funDefinirCodigoLanc(CDate(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA)), XLI_LOTE)

                                        SubQOpenRecordset XLO_RSLANC, "SELECT * FROM lancamentos WHERE lanc_cd_lanc = -1 AND empr_cd_empresa = " & PCodEmpresa, Dinamico
                                        
                                        XGT_SQL = ""
                                        XGT_SQL = XGT_SQL & "INSERT INTO lancamentos " & vbCrLf
                                        XGT_SQL = XGT_SQL & "(" & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_dt_data, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_nr_Lote, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_cd_Lanc, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   plco_cd_Debito, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   cere_cd_PcrDebitar, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   plco_cd_Credito, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   cere_cd_PcrCreditar, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_vl_Valor, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_tx_historico, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_tx_DescCustos, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   empr_cd_empresa, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_cd_OrigemFin" & vbCrLf
                                        XGT_SQL = XGT_SQL & ") " & vbCrLf
                                        XGT_SQL = XGT_SQL & "VALUES" & vbCrLf
                                        XGT_SQL = XGT_SQL & "( " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloData(CDate(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA)), NomeSgbd) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & XLI_LOTE & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & XLI_LANC & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CONTA_DEBITO > 0, XLI_CONTA_DEBITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CR_DEBITO > 0, XLI_CR_DEBITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CONTA_CREDITO > 0, XLI_CONTA_CREDITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CR_CREDITO > 0, XLI_CR_CREDITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(CDbl(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_VALOR))) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & "'" & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_HISTORICO) & "', " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & "'" & XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_HISTORICO) & "', " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & PCodEmpresa & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & Format(CDate(XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA)), "ddmmyy") & CStr(XLI_LOTE) & CStr(XLI_LANC) & vbCrLf
                                        XGT_SQL = XGT_SQL & ")"

                                        Conexao.Execute XGT_SQL
                                        
                                        XLI_REGISTROSIMPORTADOS = XLI_REGISTROSIMPORTADOS + 1
                                End If


                    XLI_LINHAARQUIVOEXCEL = XLI_LINHAARQUIVOEXCEL + 1
                Else
                    XLI_LINHAARQUIVOEXCEL = XLI_LINHAARQUIVOEXCEL + 1
                End If
           Wend

            If XLI_REGISTROSIMPORTADOS > 0 Then
                MsgBox "Importação efetuada com sucesso", vbInformation, "Informação"
            Else
                MsgBox "Nenhum registro foi importado! Verifique se mês está aberto ou se a planilha está no padrão.", vbInformation, "Informação"
            End If
        Else
            MsgBox "A planilha LANÇAMENTOS CONTÁBEIS não existe no arquivo selecionado", vbExclamation, "Aviso"
            XLO_WB.Close False
            Set XLO_WB = Nothing
        End If
        
    
    End If
    
    If Not XLO_WB Is Nothing Then
        XLO_WB.Close False
    End If
    
    If Not XLO_EXCEL Is Nothing Then
        Set XLO_EXCEL = Nothing
    End If
    
Exit Sub
TrataErro:
    If Not XLO_WB Is Nothing Then
        XLO_WB.Close False
    End If
    
    If Not XLO_EXCEL Is Nothing Then
        Set XLO_EXCEL = Nothing
    End If
    funTrataErros (ComMensagem)

End Sub


Private Sub btnImpRubi_Click()
On Error GoTo TrataErro

    
    Dim XLO_EXCEL As Excel.Application
    Dim XLO_WB As Excel.Workbook
    Dim XLO_WS As Excel.Worksheet
    Dim XLO_RS As ADODB.Recordset
    
    Dim XLT_CAMINHOARQUIVOEXCEL As String
    Dim XLI_LINHAARQUIVOEXCEL As Integer
    
    '### VARIAVEIS QUE SERAO UTILIZADAS PARA AS COLUNAS DEFINIDAS NO EXCEL
    Dim COLUNA_A As Integer
    Dim COLUNA_B As Integer
    Dim COLUNA_DATA As Integer
    Dim COLUNA_CR_DEBITO As Integer
    Dim COLUNA_CONTA_DEBITO As Integer
    Dim COLUNA_CR_CREDITO As Integer
    Dim COLUNA_CONTA_CREDITO As Integer
    Dim COLUNA_VALOR As Integer
    Dim COLUNA_HISTORICO As Integer
    Dim COLUNA_CONTA As Integer
    Dim COLUNA_STATUS_LANCAMENTO As Integer
        
    
    
    '### VARIAVEIS QUE SERAO UTILIZADAS PARA ARMAZENAR O CODIGO DO CR E CONTA CONTABIL
    Dim XLI_CR_DEBITO As Long
    Dim XLI_CR_CREDITO As Long
    Dim XLI_CONTA_DEBITO As Long
    Dim XLI_CONTA_CREDITO As Long
    Dim XLI_DATA_LANC As String
    Dim XLI_CENTRO_CUSTO_LANC As String
    
    Dim XLI_CONTA As String
    Dim XLI_STATUS As String
    Dim XLI_VALOR As String
    
    
    '### VARIAVEIS QUE SERAO UTILIZADAS PARA ARMAZENAR NUM ARRAY QUAIS LINHAS DO EXCEL FORAM IGNORADAS
    '### ELAS PODEM SER IGNORADAS PORQUE TANTO AS CONTA CONTABEIS (DEB E CRED), QUANTO OS CRs (DEB E CRED)
    '### QUE ESTAO EM SUAS RESPECTIVAS CÉLULAS, NÃO EXISTEM NO BANCO DE DADOS
    '### PODE-SE IGNORAR TAMBÉM LANÇAMENTOS QUE NÃO CONTÉM HISTÓRICO
    Dim XLV_LINHASIGNORADAS(1 To 9999, 1 To 3) As String
    Dim XLI_LINHAIGNORADA As Integer
    
    Dim COLUNA_LINHAIGNORADA As Integer
    Dim COLUNA_MENSAGEM As Integer
    Dim COLUNA_CONTEUDOLINHA As Integer
    
    Dim XLB_FLAGIMPORTAR As Boolean
    Dim XLI_REGISTROSIMPORTADOS As Integer
    
    Dim XLI_LINHA_DETALHE As Integer
    Dim XLI_LINHA_HEADER As Integer
    Dim XLI_HISTORICO As String
    
    
    XLB_FLAGIMPORTAR = True
    
    XLI_LINHAIGNORADA = 0
    
    COLUNA_LINHAIGNORADA = 1
    COLUNA_CONTEUDOLINHA = 2
    COLUNA_MENSAGEM = 3
    
    
    COLUNA_A = 8
    'COLUNA_B = 2
    'COLUNA_DATA = 3
    COLUNA_DATA = 4
    COLUNA_CR_DEBITO = 4
    'COLUNA_CONTA_DEBITO = 5
    'COLUNA_CR_CREDITO = 6
    'COLUNA_CONTA_CREDITO = 7
    COLUNA_CONTA = 1
    COLUNA_VALOR = 9
    COLUNA_HISTORICO = 12
    COLUNA_STATUS_LANCAMENTO = 11
    
    
    
    XLI_REGISTROSIMPORTADOS = 0
    
        
    With CommonDialog1
        .FileName = ""
        .Filter = "Arquivo Microsoft Excel (*.xls) |*.xls|" 'Sets the filter
        .ShowOpen
    End With
    
    XLT_CAMINHOARQUIVOEXCEL = CommonDialog1.FileName

    If XLT_CAMINHOARQUIVOEXCEL <> "" Then
        Set XLO_EXCEL = CreateObject("excel.application")
        Set XLO_WB = XLO_EXCEL.Workbooks.Open(XLT_CAMINHOARQUIVOEXCEL, False)
            
        If Not XLO_WB.Worksheets("BASE") Is Nothing Then
                    
            Set XLO_WS = XLO_WB.Worksheets("BASE")
                        
            XLI_LINHAARQUIVOEXCEL = 3
            XLI_LINHA_HEADER = 0
            XLI_LINHA_DETALHE = 4
            
            XLI_DATA_LANC = ""
            XLI_CENTRO_CUSTO_LANC = ""
            XLI_CONTA = ""
            XLI_STATUS = ""
            XLI_VALOR = ""
            XLI_HISTORICO = ""
            
            Dim XLI_DETALHE As String
            
              XLI_DATA_LANC = XLO_WS.Cells(3, COLUNA_DATA)
              XLI_CENTRO_CUSTO_LANC = XLO_WS.Cells(4, COLUNA_CR_DEBITO)
            
            While XLI_DATA_LANC <> "" Or _
                  XLI_CENTRO_CUSTO_LANC <> ""
                
                   If XLI_CONTA = "" And _
                      XLI_STATUS = "" Then
                      XLI_LINHAARQUIVOEXCEL = XLI_LINHAARQUIVOEXCEL + 4
                      XLI_CONTA = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA)
                      XLI_STATUS = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_STATUS_LANCAMENTO)
                      XLI_VALOR = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_VALOR)
                      If XLI_HISTORICO = "" Then
                          XLI_HISTORICO = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_HISTORICO)
                      End If
                   Else
                     
                      XLI_CONTA = ""
                      XLI_STATUS = ""
                      XLI_VALOR = ""
                      
                      
                      
                      'XLI_DATA_LANC = XLO_WS.Cells(3, COLUNA_DATA)
                      'XLI_CENTRO_CUSTO_LANC = XLO_WS.Cells(4, COLUNA_CR_DEBITO)
                      XLI_CONTA = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_CONTA)
                      XLI_STATUS = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_STATUS_LANCAMENTO)
                      XLI_VALOR = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_VALOR)
 _
                      
                      XLI_DETALHE = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_A)
                      
                      XLI_LINHA_DETALHE = XLI_LINHA_DETALHE + 1
                      
                      XLI_LINHA_HEADER = XLI_LINHA_HEADER + 1
                       
                  
                   End If
                
                If XLI_CONTA <> "" And _
                    XLI_VALOR <> "" And CDbl(IIf(IsNumeric(XLI_VALOR), XLI_VALOR, 0)) > 0 And _
                    XLI_STATUS <> "" And _
                    XLO_WS.Cells(XLI_LINHA_DETALHE, COLUNA_A) = "" Then
                
                                XLB_FLAGIMPORTAR = True
                            
                                If Not FunMesAberto(CDate("01/" & Month(CDate(XLI_DATA_LANC)) & "/" & Year(CDate(XLI_DATA_LANC)))) Then
                                    XLB_FLAGIMPORTAR = False
                                    XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                    XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                    XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = Format(XLI_DATA_LANC, "mm/yyyy")
                                    XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "O mês contábil " & Format(XLI_DATA_LANC, "mm/yyyy") & " está fechado "
                                End If
                                
                                XLI_CR_DEBITO = 0
                                XLI_CONTA_DEBITO = 0
                                If XLI_STATUS = "D" Then
                                    SubQOpenRecordset XLO_RS, "SELECT cere_cd_pcr FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & " AND cere_cd_Estruturado = '" & XLI_CENTRO_CUSTO_LANC & "'", Estatico
                                    While Not XLO_RS.EOF
                                        If IsNull(XLO_RS!cere_cd_Pcr) Then
                                            XLB_FLAGIMPORTAR = False
                                            XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLI_CENTRO_CUSTO_LANC
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "O CR " & XLI_CENTRO_CUSTO_LANC & " não existe no banco de dados"
                                        Else
                                            XLI_CR_DEBITO = CLng(XLO_RS!cere_cd_Pcr)
                                        End If
                                        XLO_RS.MoveNext
                                    Wend
                                    XLO_RS.Close
                                    Set XLO_RS = Nothing
                                    
                                    
                                   
                                  
                                        SubQOpenRecordset XLO_RS, "SELECT plco_cd_Conta FROM PlanoContas WHERE empr_cd_Empresa = " & PCodEmpresa & " AND plco_cd_Estruturado = '" & XLI_CONTA & "'", Estatico
                                        While Not XLO_RS.EOF
                                            If IsNull(XLO_RS!plco_cd_conta) Then
                                                XLB_FLAGIMPORTAR = False
                                                XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                                XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                                XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLI_CONTA
                                                XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "A conta " & XLI_CONTA & " não existe no banco de dados"
                                            Else
                                                XLI_CONTA_DEBITO = CLng(XLO_RS!plco_cd_conta)
                                            End If
                                            XLO_RS.MoveNext
                                        Wend
                                        XLO_RS.Close
                                        Set XLO_RS = Nothing
                                  
                                End If

                                XLI_CR_CREDITO = 0
                                XLI_CONTA_CREDITO = 0
                                If XLI_STATUS = "C" Then
                                    SubQOpenRecordset XLO_RS, "SELECT cere_cd_pcr FROM CentroResultados WHERE empr_cd_Empresa = " & PCodEmpresa & " AND cere_cd_Estruturado = '" & XLI_CENTRO_CUSTO_LANC & "'", Estatico
                                    While Not XLO_RS.EOF
                                        If IsNull(XLO_RS!cere_cd_Pcr) Then
                                            XLB_FLAGIMPORTAR = False
                                            XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLI_CENTRO_CUSTO_LANC
                                            XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "O CR " & XLI_CENTRO_CUSTO_LANC & " não existe no banco de dados"
                                        Else
                                            XLI_CR_CREDITO = CLng(XLO_RS!cere_cd_Pcr)
                                        End If
                                        XLO_RS.MoveNext
                                    Wend
                                    XLO_RS.Close
                                    Set XLO_RS = Nothing
                                        SubQOpenRecordset XLO_RS, "SELECT plco_cd_Conta FROM PlanoContas WHERE empr_cd_Empresa = " & PCodEmpresa & " AND plco_cd_Estruturado = '" & XLI_CONTA & "'", Estatico
                                        While Not XLO_RS.EOF
                                            If IsNull(XLO_RS!plco_cd_conta) Then
                                                XLB_FLAGIMPORTAR = False
                                                XLI_LINHAIGNORADA = XLI_LINHAIGNORADA + 1
                                                XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_LINHAIGNORADA) = XLI_LINHAARQUIVOEXCEL
                                                XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_CONTEUDOLINHA) = XLI_CONTA
                                                XLV_LINHASIGNORADAS(XLI_LINHAIGNORADA, COLUNA_MENSAGEM) = "A conta " & XLI_CONTA & " não existe no banco de dados"
                                            Else
                                                XLI_CONTA_CREDITO = CLng(XLO_RS!plco_cd_conta)
                                            End If
                                            XLO_RS.MoveNext
                                        Wend
                                        XLO_RS.Close
                                        Set XLO_RS = Nothing
                                    
                                End If

                                If (XLB_FLAGIMPORTAR) Then
                                        Dim XLI_LOTE As Integer
                                        Dim XLI_LANC As Integer

                                        Dim XLO_RSLANC As New ADODB.Recordset


                                        XLI_LOTE = FunDefinirNumeroLote(CDate(XLI_DATA_LANC))
                                        XLI_LANC = funDefinirCodigoLanc(CDate(XLI_DATA_LANC), XLI_LOTE)

                                        SubQOpenRecordset XLO_RSLANC, "SELECT * FROM lancamentos WHERE lanc_cd_lanc = -1 AND empr_cd_empresa = " & PCodEmpresa, Dinamico
                                        
                                       XGT_SQL = ""
                                        XGT_SQL = XGT_SQL & "INSERT INTO lancamentos " & vbCrLf
                                        XGT_SQL = XGT_SQL & "(" & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_dt_data, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_nr_Lote, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_cd_Lanc, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   plco_cd_Debito, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   cere_cd_PcrDebitar, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   plco_cd_Credito, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   cere_cd_PcrCreditar, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_vl_Valor, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_tx_historico, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_tx_DescCustos, " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   empr_cd_empresa, " & vbCrLf
                                        'XGT_SQL = XGT_SQL & "   empr_cd_empresa " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   lanc_cd_OrigemFin" & vbCrLf
                                        XGT_SQL = XGT_SQL & ") " & vbCrLf
                                        XGT_SQL = XGT_SQL & "VALUES" & vbCrLf
                                        XGT_SQL = XGT_SQL & "( " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloData(CDate(XLI_DATA_LANC), NomeSgbd) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & XLI_LOTE & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & XLI_LANC & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CONTA_DEBITO > 0, XLI_CONTA_DEBITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CR_DEBITO > 0, XLI_CR_DEBITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CONTA_CREDITO > 0, XLI_CONTA_CREDITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(IIf(XLI_CR_CREDITO > 0, XLI_CR_CREDITO, Null)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & FunNuloBancoVal(CDbl(XLI_VALOR)) & ", " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & "'" & XLI_HISTORICO & "', " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & "'" & XLI_HISTORICO & "', " & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & PCodEmpresa & ", " & vbCrLf
                                        'XGT_SQL = XGT_SQL & "   " & PCodEmpresa & vbCrLf
                                        XGT_SQL = XGT_SQL & "   " & Format(CDate(XLI_DATA_LANC), "ddmmyy") & CStr(XLI_LOTE) & CStr(XLI_LANC) & vbCrLf
                                        XGT_SQL = XGT_SQL & ")"

                                        Conexao.Execute XGT_SQL
                                        
                                        XLI_REGISTROSIMPORTADOS = XLI_REGISTROSIMPORTADOS + 1
                                        
                                End If


                    XLI_LINHAARQUIVOEXCEL = XLI_LINHAARQUIVOEXCEL + 1
                   
                  
                Else
                   If XLI_DETALHE = "Débitos:" Then
                     XLI_LINHAARQUIVOEXCEL = XLI_LINHAARQUIVOEXCEL + 4
                     XLI_DATA_LANC = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL, COLUNA_DATA)
                     XLI_CENTRO_CUSTO_LANC = XLO_WS.Cells(XLI_LINHAARQUIVOEXCEL + 1, COLUNA_CR_DEBITO)
                    Else
                      XLI_LINHAARQUIVOEXCEL = XLI_LINHAARQUIVOEXCEL + 1
                   End If
                End If
                
           Wend

            If XLI_REGISTROSIMPORTADOS > 0 Then
                MsgBox "Importação efetuada com sucesso", vbInformation, "Informação"
            Else
                MsgBox "Nenhum registro foi importado! Verifique se mês está aberto ou se a planilha está no padrão.", vbInformation, "Informação"
            End If
        Else
            MsgBox "A planilha LANÇAMENTOS CONTÁBEIS não existe no arquivo selecionado", vbExclamation, "Aviso"
            XLO_WB.Close False
            Set XLO_WB = Nothing
        End If
        
    
    End If
    
    If Not XLO_WB Is Nothing Then
        XLO_WB.Close False
    End If
    
    If Not XLO_EXCEL Is Nothing Then
        Set XLO_EXCEL = Nothing
    End If
    
Exit Sub
TrataErro:
    If Not XLO_WB Is Nothing Then
        XLO_WB.Close False
    End If
    
    If Not XLO_EXCEL Is Nothing Then
        Set XLO_EXCEL = Nothing
    End If
    funTrataErros (ComMensagem)

End Sub


Private Sub CmdImprimir_Click()
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Lançamentos Contábeis")
End Sub

Private Sub CmdMapa_Click()
  XGD_MESMAPA = XGD_MESATUAL
  TelaMapaFechamento.Show
End Sub

Private Sub CmdRemoverFiltro_Click()
  Dim XLI_FIL As Integer
  subDesabilitaBotoes
  Set Formulario = Me
  subTelaValoresGlobais "P"
  TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
  subTelaValoresGlobais "G"
  If Filtrou = True Then
     XLI_FIL = ContFil
     subContaReg Adodc1
     'Adodc1.Refresh
     subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
     ContFil = XLI_FIL
  End If
  subHabilitaBotoes
  If FunTabelaVazia(Adodc1) Then
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdOrdem.Enabled = False
    CmdImprimir.Enabled = False
  End If
  TDBGrid1.SetFocus
End Sub

Private Sub CmdRemoverFiltro_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Mostra os filtros ativos da tabela"
End Sub

Private Sub CmdImprimir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Imprime os dados da tabela"
End Sub

Private Sub CmdSair_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Retorna à tela principal"
End Sub

Private Sub CmdOrdem_Click()
  subDesabilitaBotoes
  Set Formulario = Me
  subTelaValoresGlobais "P"
  TelaOrdem.Show 1
  subTelaValoresGlobais "G"
  subHabilitaBotoes
  
  lblLocalizar.Caption = "Localizar " & xLocalDescricao & ": "
  cboLocalizar.ListField = xLocalCampo
  cboLocalizar.Text = ""
  
  TDBGrid1.Enabled = True
  TDBGrid1.SetFocus
End Sub

Private Sub CmdOrdem_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MdiPrincipal.BarraStatus.Panels(1).Text = "Ordena os registros atuais da tabela"
End Sub

Private Sub CmdExcluir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If CmdInserir.Caption = "&Gravar" Then
       MdiPrincipal.BarraStatus.Panels(1).Text = "Cancela as novas informações"
    Else
       MdiPrincipal.BarraStatus.Panels(1).Text = "Remove da tabela o registro selecionado"
    End If
End Sub

Private Sub CmdInserir_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  MdiPrincipal.BarraStatus.Panels(1).Text = "Insere um novo registro na tabela"
End Sub
  
Private Sub Adodc1_Error(ByVal Number As Long, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)
  Select Case funTrataErros(ComMensagem)
      Case ErrChaveDuplicada
          CancelDisplay = False
      Case ErrRegistroExcluido
          CancelDisplay = False
          Adodc1.Refresh
          CmdInserir.Caption = "&Inserir"
          CmdExcluir.Caption = "&Excluir"
          subHabilitaBotoes
      Case ErrExclusaoRelacionamento
          CancelDisplay = False
  End Select
End Sub

Private Sub Form_Resize()
  SubAjustaTela
End Sub



Private Sub Form_Unload(Cancel As Integer)
  subManutencaoJanelasAtivas "R", "TelaLancamentos"
End Sub

'*********************************************************************
' ROTINAS ESPECÍFICAS DA TELA DE LANÇAMENTOS
'*********************************************************************

Private Sub CmdAlterar_Click()
  Dim XLO_RSLANC As New ADODB.Recordset
  If FunMesAberto(XGD_MESATUAL) Then
    'Concatenando a chave
    Chave = Adodc1.Recordset.Fields("lanc_dt_data").Value & Chr(10) & _
      Adodc1.Recordset.Fields("lanc_nr_Lote").Value & Chr(10) & _
      Adodc1.Recordset.Fields("lanc_cd_Lanc").Value
    XInserir = "A"
    
    FrmCadLanc.Show 1
    SubAtualizarDados
'    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    cboLocalizar.BoundText = Chave
    If Not IsNull(cboLocalizar.SelectedItem) Then
      Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
  Else
    MsgBox "O mês atual está fechado. Não é possível alterar lançamentos", _
      vbInformation, "Mês Fechado"
  End If
End Sub

Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    Unload Me
End Sub

Private Sub CmdExcluir_Click()
  If FunMesAberto(XGD_MESATUAL) Then
    pnlDeletar.Left = (Me.Width / 2) - (pnlDeletar.Width / 2)
    pnlDeletar.Top = (Me.Height / 2) - (pnlDeletar.Height / 2)
    pnlDeletar.Visible = True
    
    TDBGrid1.Enabled = False
    PanBotoes.Enabled = False
    cboLocalizar.Enabled = False
  Else
    MsgBox "O mês atual está fechado. Não é possível cadastrar lançamentos", _
      vbInformation, "Mês Fechado"
  End If
End Sub

Private Sub CmdInserir_Click()
  If FunMesAberto(XGD_MESATUAL) Then
    XInserir = "I"
    subDesabilitaBotoes
    FrmCadLanc.Show 1
    SubAtualizarDados
'    subrecarregadadosNV Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
    subHabilitaBotoes
  Else
    MsgBox "O mês atual está fechado. Não é possível cadastrar lançamentos", _
      vbInformation, "Mês Fechado"
  End If
End Sub

Private Sub Form_Activate()
  Set Formulario = Me
  If Not PrimeiraVez Then
    subTelaValoresGlobais "P"
  End If
  PrimeiraVez = False
End Sub

Private Sub Form_Load()
  Dim XLO_RsFech As ADODB.Recordset
  
  Set Formulario = Me
  Me.Left = 0
  Me.Top = 0
  Me.Width = MdiPrincipal.ScaleWidth
  Me.Height = MdiPrincipal.ScaleHeight
  SubAjustaTela
  
  subManutencaoJanelasAtivas "I", "TelaLancamentos"
             
  'Carrega o adodc com a consulta de lançamentos
  subCarregaDadosNV Adodc1, "", "lanc_dt_data, lanc_nr_Lote, lanc_cd_lanc", "", _
    "SELECT * FROM consCONLanc " & _
    "WHERE lanc_dt_data >= " & FunNuloData(XGD_MESATUAL, NomeSgbd) & " AND " & _
    "lanc_dt_data <= " & FunNuloData(DateAdd("m", 1, XGD_MESATUAL), NomeSgbd) & " AND " & _
    " empr_cd_empresa = " & PCodEmpresa

  subHabilitaBotoes
  filtra_especial = True
  subTelaValoresGlobais "G"
  PrimeiraVez = True
  If FunTabelaVazia(Adodc1) Then
     CmdAlterar.Enabled = False
     CmdExcluir.Enabled = False
     CmdImprimir.Enabled = False
     CmdOrdem.Enabled = False
  End If
  
  'Desabilita botões caso o mês atual esteja fechado
'  SubQOpenRecordset XLO_RsFech, _
'      "SELECT * From fechamento " & _
'      "WHERE fech_dt_Mes = " & FunNuloData(XGD_MESATUAL, NomeSgbd) & " AND " & _
'      " empr_cd_empresa = " & PCodEmpresa, Estatico
'  If XLO_RsFech("fech_tx_Status").Value = "F" Then
'    CmdAlterar.Enabled = False
'    CmdExcluir.Enabled = False
'    CmdInserir.Enabled = False
'  Else
'    CmdAlterar.Enabled = True
'    CmdExcluir.Enabled = True
'    CmdInserir.Enabled = True
'  End If
End Sub

Private Sub Command2_Click()
  Dim XLT_data As Date
  Dim XLI_NrLote As Integer
  Dim XLI_CodLanc As Integer

  If MsgBox("Confirma Remoção do Registro ?", vbQuestion + vbYesNo, "Removendo Registro") = vbYes Then
    
    If optExcluirData.Value = True Then
          If MsgBox("Você Realmente Confirma Remoção de todos os registros com a data selecionada?", vbQuestion + vbYesNo, "Removendo Registro") = vbNo Then Exit Sub
    End If
    
    If optExcluirLote.Value = True Then
        If MsgBox("Você Realmente Confirma Remoção de todos os registros com o lote selecionado?", vbQuestion + vbYesNo, "Removendo Registro") = vbNo Then Exit Sub
    End If
    
    'Carrega as variaveis com os valores do ADODC1
    XLT_data = Adodc1.Recordset.Fields("lanc_dt_data").Value
    XLI_NrLote = Adodc1.Recordset.Fields("lanc_nr_Lote").Value
    XLI_CodLanc = Adodc1.Recordset.Fields("lanc_cd_Lanc").Value

    'exclusao do Lancamento da Tabela de Lancamentos
    If optExcluirLanc.Value = True Then
      Conexao.Execute "DELETE Lancamentos WHERE " & _
        "Lanc_dt_data = '" & Format(XLT_data, "mm/dd/yyyy") & "' AND " & _
        "lanc_nr_Lote = " & XLI_NrLote & " AND  " & _
        "lanc_cd_Lanc = " & XLI_CodLanc & " AND " & _
        "empr_cd_empresa = " & PCodEmpresa
    ElseIf optExcluirLote.Value = True Then
      Conexao.Execute "DELETE Lancamentos WHERE " & _
        "Lanc_dt_data = '" & Format(XLT_data, "mm/dd/yyyy") & "' AND " & _
        "lanc_nr_Lote = " & XLI_NrLote & " AND " & _
        "empr_cd_empresa = " & PCodEmpresa
    ElseIf optExcluirData.Value = True Then
      Conexao.Execute "DELETE Lancamentos WHERE " & _
        "Lanc_dt_data = '" & Format(XLT_data, "mm/dd/yyyy") & "' AND " & _
        "empr_cd_empresa = " & PCodEmpresa
    End If
    'Fechando o painel de exclusão
    pnlDeletar.Visible = False
    TDBGrid1.Enabled = True
    PanBotoes.Enabled = True
    cboLocalizar.Enabled = True
    
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
    Adodc1.Refresh
    TDBGrid1.Col = 0
  End If
End Sub

Private Sub Command1_Click()
  pnlDeletar.Visible = False
  TDBGrid1.Enabled = True
  PanBotoes.Enabled = True
  cboLocalizar.Enabled = True
End Sub



Private Sub TDBGrid1_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid70.StyleDisp)
    If TDBGrid1.Columns("A Pagar").CellText(Bookmark) <> "" Then
        RowStyle.ForeColor = &HFF&
    ElseIf TDBGrid1.Columns("A Receber").CellText(Bookmark) <> "" Then
        RowStyle.ForeColor = &H0&
    End If
End Sub

Private Sub TDBGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim XLF_CREDITO As Double, XLF_DEBITO As Double, XLF_Saldo As Double, XLF_CREDITODOC As Double, XLF_DEBITODOC As Double, XLF_SaldoDOC As Double
  
  If Adodc1.Recordset.EOF <> True Then
    subSumDebCred Adodc1.Recordset("lanc_dt_data").Value, _
      Adodc1.Recordset("lanc_nr_lote").Value, XLF_CREDITO, XLF_DEBITO, XLF_Saldo
    
    lblLote.Caption = Adodc1.Recordset("lanc_nr_lote").Value
    lblCredito.Caption = Format(XLF_CREDITO, "Standard")
    lblDebito.Caption = Format(XLF_DEBITO, "Standard")
    lblSaldo.Caption = Format(XLF_Saldo, "Standard")
    
    'subSumDebCredDoc Adodc1.Recordset("Documento").Value, XLF_CREDITODOC, XLF_DEBITODOC, XLF_SaldoDOC

    If Not IsNull(Adodc1.Recordset("Documento").Value) Then
       lblDocumento.Caption = Adodc1.Recordset("Documento").Value
    End If
    lblCreditoDoc.Caption = Format(XLF_CREDITODOC, "Standard")
    lblDebitoDoc.Caption = Format(XLF_DEBITODOC, "Standard")
    lblSaldoDoc.Caption = Format(XLF_SaldoDOC, "Standard")
    
    If XLF_Saldo <> 0 Then
      lblSaldo.ForeColor = vbRed
      lblSaldoDoc.ForeColor = vbRed
    Else
      lblSaldo.ForeColor = vbBlue
      lblSaldoDoc.ForeColor = vbBlue
    End If
  Else
    lblLote.Caption = "0"
    lblDebito.Caption = "0,00"
    lblCredito.Caption = "0,00"
    lblSaldo.Caption = "0,00"
    lblSaldo.ForeColor = vbBlue
    
    lblDocumento.Caption = "0"
    lblDebitoDoc.Caption = "0,00"
    lblCreditoDoc.Caption = "0,00"
    lblSaldoDoc.Caption = "0,00"
    lblSaldoDoc.ForeColor = vbBlue
  End If

End Sub


Private Sub TDBGrid1_SelChange(Cancel As Integer)
    Dim XLD_TOTALSELECAO As Double
    Dim i As Integer

    i = 0
    
    XLD_TOTALSELECAO = 0
       
    If TDBGrid1.SelRange Then
        If TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And TDBGrid1.SelEndCol = 4 Then
        
            For i = 0 To TDBGrid1.SelBookmarks.Count - 1 Step 1
                If (TDBGrid1.Columns(4).CellValue(TDBGrid1.SelBookmarks(i)) <> "") Then
                    XLD_TOTALSELECAO = XLD_TOTALSELECAO + CDbl(CStr(TDBGrid1.Columns(4).CellValue(TDBGrid1.SelBookmarks(i))))
                End If
            Next
            
            MsgBox "Total selecionado: R$ " & Format(CStr(XLD_TOTALSELECAO), "0.00"), vbInformation, "Seleção"
        ElseIf TDBGrid1.SelStartCol = TDBGrid1.SelEndCol And TDBGrid1.SelEndCol = 5 Then
        
            For i = 0 To TDBGrid1.SelBookmarks.Count - 1 Step 1
                If (TDBGrid1.Columns(5).CellValue(TDBGrid1.SelBookmarks(i)) <> "") Then
                    XLD_TOTALSELECAO = XLD_TOTALSELECAO + CDbl(CStr(TDBGrid1.Columns(5).CellValue(TDBGrid1.SelBookmarks(i))))
                End If
            Next
            
            MsgBox "Total selecionado: R$ " & Format(CStr(XLD_TOTALSELECAO), "0.00"), vbInformation, "Seleção"
        End If
        
        
        
    End If
    
    
End Sub

Private Sub TDBGrid1_DblClick()
  If Adodc1.Recordset.RecordCount <> 0 Then
      CmdAlterar_Click
  End If
End Sub

Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  If Button = 2 Then  'Verifica se o botão da direita foi pressionado
    Set Formulario = Me
    subTelaValoresGlobais "P"
    FunExecutaFiltro Adodc1, Formulario, x
    subTelaValoresGlobais "G"
  End If
  
  subHabilitaBotoes
  
  If FunTabelaVazia(Adodc1) = True Then
     CmdAlterar.Enabled = False
     CmdExcluir.Enabled = False
     CmdImprimir.Enabled = False
     CmdOrdem.Enabled = False
  End If
End Sub

