VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmSolicitacoes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Solicitação de Materiais"
   ClientHeight    =   5535
   ClientLeft      =   1125
   ClientTop       =   1950
   ClientWidth     =   9480
   Icon            =   "FrmSolicitacoes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   9480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel PanCadItem 
      Height          =   3315
      Left            =   600
      TabIndex        =   32
      Top             =   840
      Visible         =   0   'False
      Width           =   7995
      _Version        =   65536
      _ExtentX        =   14102
      _ExtentY        =   5847
      _StockProps     =   15
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.TextBox TxtObservacao 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   1320
         MaxLength       =   250
         MultiLine       =   -1  'True
         TabIndex        =   50
         Top             =   2300
         Width           =   4815
      End
      Begin VB.Frame FraOrcamento 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Previsto no Orçamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   4440
         TabIndex        =   43
         Top             =   1100
         Width           =   3435
         Begin VB.TextBox TxtQtdPrevista 
            Alignment       =   1  'Right Justify
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   45
            Top             =   300
            Width           =   1485
         End
         Begin VB.TextBox TxtPrecoPrev 
            Alignment       =   1  'Right Justify
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   1560
            MaxLength       =   10
            TabIndex        =   47
            Top             =   680
            Width           =   1485
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E0E0E0&
            Caption         =   "Quantidade:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   120
            TabIndex        =   44
            Top             =   360
            Width           =   1065
         End
         Begin VB.Label Label1 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Preço Unitário:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   120
            TabIndex        =   46
            Top             =   720
            Width           =   1455
         End
      End
      Begin VB.TextBox TxtQuantidade 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1320
         MaxLength       =   10
         TabIndex        =   42
         Top             =   1680
         Width           =   2070
      End
      Begin VB.CommandButton CmdSairItem 
         BackColor       =   &H00000000&
         Caption         =   "&Retornar"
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
         Left            =   6540
         TabIndex        =   49
         Top             =   2760
         Width           =   1260
      End
      Begin VB.CommandButton CmdConfirmarItem 
         BackColor       =   &H00000000&
         Caption         =   "&Confirmar"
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
         Left            =   6540
         TabIndex        =   48
         Top             =   2340
         Width           =   1260
      End
      Begin MSAdodcLib.Adodc DatCboUnidade 
         Height          =   330
         Left            =   2580
         Top             =   720
         Visible         =   0   'False
         Width           =   2490
         _ExtentX        =   4392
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
         Caption         =   "DatCboUnidade"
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
      Begin MSAdodcLib.Adodc DatCboMaterial 
         Height          =   330
         Left            =   1440
         Top             =   720
         Visible         =   0   'False
         Width           =   2505
         _ExtentX        =   4419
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
         Caption         =   "DatCboMaterial"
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
      Begin MSDataListLib.DataCombo CboMaterial 
         Bindings        =   "FrmSolicitacoes.frx":000C
         Height          =   330
         Left            =   1320
         TabIndex        =   38
         Top             =   690
         Width           =   6570
         _ExtentX        =   11589
         _ExtentY        =   582
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "mate_tx_NomeBase"
         BoundColumn     =   "mate_cd_Reduzido"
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
      Begin MSDataListLib.DataCombo CboUnidade 
         Bindings        =   "FrmSolicitacoes.frx":0029
         Height          =   330
         Left            =   1320
         TabIndex        =   40
         Top             =   1155
         Width           =   2070
         _ExtentX        =   3651
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "unfo_cd_UnidadeFornecimento"
         BoundColumn     =   "unfo_cd_UnidadeFornecimento"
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
      Begin MSAdodcLib.Adodc DatCboCategoria 
         Height          =   330
         Left            =   4560
         Top             =   240
         Visible         =   0   'False
         Width           =   2505
         _ExtentX        =   4419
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
         Caption         =   "DatCboCategoria"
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
      Begin MSDataListLib.DataCombo CboCategoria 
         Bindings        =   "FrmSolicitacoes.frx":0045
         Height          =   330
         Left            =   2550
         TabIndex        =   35
         Top             =   240
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "DescCombo"
         BoundColumn     =   "cate_cd_estruturado"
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
      Begin Threed.SSCommand CmdLimparCategoria 
         Height          =   300
         Left            =   7480
         TabIndex        =   36
         Top             =   240
         Width           =   390
         _Version        =   65536
         _ExtentX        =   688
         _ExtentY        =   529
         _StockProps     =   78
         MouseIcon       =   "FrmSolicitacoes.frx":0063
         Picture         =   "FrmSolicitacoes.frx":04B5
      End
      Begin MSMask.MaskEdBox MskCategoria 
         Height          =   330
         Left            =   1320
         TabIndex        =   34
         Top             =   240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   12
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "999.99.99.99"
         PromptChar      =   " "
      End
      Begin VB.Label LblObservacao 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Observação:"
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
         TabIndex        =   51
         Top             =   2520
         Width           =   1095
      End
      Begin VB.Label LblSelecao 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Categoria:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   33
         Top             =   300
         Width           =   975
      End
      Begin VB.Label LblQuantidade 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Quantidade:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   41
         Top             =   1720
         Width           =   1095
      End
      Begin VB.Label LblMaterial 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Material:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   37
         Top             =   780
         Width           =   825
      End
      Begin VB.Label LblUnidade 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         Caption         =   "Unidade:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   120
         TabIndex        =   39
         Top             =   1260
         Width           =   825
      End
   End
   Begin TabDlg.SSTab TabSolicitacoes 
      Height          =   4920
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   8678
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Solicitação"
      TabPicture(0)   =   "FrmSolicitacoes.frx":05C7
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "PanSolicitacao"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Itens"
      TabPicture(1)   =   "FrmSolicitacoes.frx":05E3
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "PanItens"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin Threed.SSPanel PanSolicitacao 
         Height          =   4410
         Left            =   105
         TabIndex        =   1
         Top             =   420
         Width           =   9165
         _Version        =   65536
         _ExtentX        =   16166
         _ExtentY        =   7779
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
         Begin Threed.SSPanel PanAutorizacao 
            Height          =   1590
            Left            =   225
            TabIndex        =   13
            Top             =   2220
            Width           =   8775
            _Version        =   65536
            _ExtentX        =   15478
            _ExtentY        =   2805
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
            Begin VB.TextBox TxtJustificativaNAprov 
               Enabled         =   0   'False
               Height          =   600
               Left            =   120
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   21
               Top             =   900
               Width           =   8520
            End
            Begin VB.TextBox TxtAutorizador 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   315
               Left            =   2370
               TabIndex        =   17
               Top             =   225
               Width           =   4500
            End
            Begin VB.TextBox TxtDtAutorizacao 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   315
               Left            =   7380
               TabIndex        =   19
               Top             =   225
               Width           =   1230
            End
            Begin VB.CheckBox ChkNaoAutorizado 
               Caption         =   "Não Autorizado"
               ForeColor       =   &H8000000D&
               Height          =   255
               Left            =   135
               TabIndex        =   15
               Top             =   390
               Width           =   1485
            End
            Begin VB.CheckBox ChkAutorizado 
               Caption         =   "Autorizado"
               ForeColor       =   &H8000000D&
               Height          =   255
               Left            =   135
               TabIndex        =   14
               Top             =   75
               Width           =   1335
            End
            Begin VB.Label LblJustificativaNAprov 
               Caption         =   "Justificativa da Não Aprovação:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   195
               Left            =   120
               TabIndex        =   20
               Top             =   690
               Width           =   3465
            End
            Begin VB.Label LblAutorizador 
               Alignment       =   1  'Right Justify
               Caption         =   "Por:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   1935
               TabIndex        =   16
               Top             =   240
               Width           =   360
            End
            Begin VB.Label LblDtAutorizacao 
               Alignment       =   1  'Right Justify
               Caption         =   "Em:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   6795
               TabIndex        =   18
               Top             =   270
               Width           =   495
            End
         End
         Begin VB.TextBox TxtJustificativa 
            Height          =   765
            Left            =   1725
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   12
            Top             =   1365
            Width           =   7200
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   315
            Left            =   1740
            MaxLength       =   100
            TabIndex        =   10
            Top             =   960
            Width           =   7200
         End
         Begin MSAdodcLib.Adodc DatCboStatus 
            Height          =   330
            Left            =   2760
            Top             =   3960
            Visible         =   0   'False
            Width           =   2505
            _ExtentX        =   4419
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
            Caption         =   "DatCboStatus"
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
         Begin MSDataListLib.DataCombo CboStatus 
            Bindings        =   "FrmSolicitacoes.frx":05FF
            Height          =   330
            Left            =   2160
            TabIndex        =   23
            Top             =   3960
            Width           =   6825
            _ExtentX        =   12039
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            Style           =   2
            BackColor       =   14737632
            ListField       =   "cost_tx_Descricao"
            BoundColumn     =   "cost_cd_Codigo"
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
         Begin MSMask.MaskEdBox mskCC 
            Height          =   330
            Left            =   1740
            TabIndex        =   7
            Top             =   570
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSComCtl2.DTPicker DtpDtSolicitacao 
            Height          =   330
            Left            =   7380
            TabIndex        =   5
            Top             =   180
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   582
            _Version        =   393216
            Format          =   88735745
            CurrentDate     =   37391.7370601852
         End
         Begin VB.TextBox TxtSolicitante 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   1725
            TabIndex        =   3
            Top             =   180
            Width           =   3630
         End
         Begin MSDataListLib.DataCombo cboCC 
            Bindings        =   "FrmSolicitacoes.frx":061A
            Height          =   330
            Left            =   2790
            TabIndex        =   8
            Top             =   570
            Width           =   6135
            _ExtentX        =   10821
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "desccombo"
            BoundColumn     =   "cere_cd_estruturado"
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
         Begin VB.Label LblStatus 
            Alignment       =   1  'Right Justify
            Caption         =   "Status da Solicitação:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   150
            TabIndex        =   22
            Top             =   4035
            Width           =   1965
         End
         Begin VB.Label LblPCR 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro de Custo:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   180
            TabIndex        =   6
            Top             =   670
            Width           =   1470
         End
         Begin VB.Label lblDescricao 
            Alignment       =   1  'Right Justify
            Caption         =   "Descrição:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   495
            TabIndex        =   9
            Top             =   1080
            Width           =   1155
         End
         Begin VB.Label LblJustificativa 
            Alignment       =   1  'Right Justify
            Caption         =   "Justificativa:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   420
            TabIndex        =   11
            Top             =   1440
            Width           =   1230
         End
         Begin VB.Label LblDtSolicitacao 
            Alignment       =   1  'Right Justify
            Caption         =   "Data da Solicitação:"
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
            Left            =   5520
            TabIndex        =   4
            Top             =   240
            Width           =   1785
         End
         Begin VB.Label lblSolicitante 
            Alignment       =   1  'Right Justify
            Caption         =   "Solicitante:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   570
            TabIndex        =   2
            Top             =   240
            Width           =   1080
         End
      End
      Begin Threed.SSPanel PanItens 
         Height          =   4455
         Left            =   -74880
         TabIndex        =   24
         Top             =   360
         Width           =   9135
         _Version        =   65536
         _ExtentX        =   16113
         _ExtentY        =   7858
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
         Begin VB.CommandButton CmdExcluirItem 
            Caption         =   "&Excluir"
            Height          =   300
            Left            =   7965
            TabIndex        =   27
            Top             =   960
            Width           =   1110
         End
         Begin VB.CommandButton CmdAlterarItem 
            Caption         =   "&Alterar"
            Height          =   300
            Left            =   7965
            TabIndex        =   26
            Top             =   562
            Width           =   1110
         End
         Begin VB.CommandButton CmdInserirItem 
            Caption         =   "&Inserir"
            Height          =   300
            Left            =   7965
            TabIndex        =   25
            Top             =   165
            Width           =   1110
         End
         Begin TrueDBGrid70.TDBGrid TDBGrid1 
            Height          =   4155
            Left            =   120
            TabIndex        =   28
            Top             =   120
            Width           =   7725
            _ExtentX        =   13626
            _ExtentY        =   7329
            _LayoutType     =   4
            _RowHeight      =   20
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Material"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Unidade"
            Columns(1).DataField=   ""
            Columns(1).NumberFormat=   "General Number"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   80
            Columns(2)._MaxComboItems=   5
            Columns(2).ValueItems(0)._DefaultItem=   0
            Columns(2).ValueItems(0).Value=   "S"
            Columns(2).ValueItems(0).Value.vt=   8
            Columns(2).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(2).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(2).ValueItems(0).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(2).ValueItems(0).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(2).ValueItems(0).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
            Columns(2).ValueItems(0).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
            Columns(2).ValueItems(0).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
            Columns(2).ValueItems(0).DisplayValue(7)=   "vQAAAAAAAL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
            Columns(2).ValueItems(0).DisplayValue(8)=   "vr3///+9vr0AAAAAAAAAAAC9vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
            Columns(2).ValueItems(0).DisplayValue(9)=   "vb69vb69vb69////vb69AAAAAAAAAAAAAAAAvb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
            Columns(2).ValueItems(0).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vQAAAAAAAL2+vQAAAAAAAL2+vb2+vb2+vb2+vb2+vXt5e72+"
            Columns(2).ValueItems(0).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr0AAAAAAAC9vr29vr0AAAAAAAC9vr29vr29vr29"
            Columns(2).ValueItems(0).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69AAAAvb69vb69vb69AAAAAAAA"
            Columns(2).ValueItems(0).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
            Columns(2).ValueItems(0).DisplayValue(14)=   "vb2+vQAAAAAAAL2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
            Columns(2).ValueItems(0).DisplayValue(15)=   "vr29vr29vr29vr29vr0AAAAAAAC9vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
            Columns(2).ValueItems(0).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
            Columns(2).ValueItems(0).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
            Columns(2).ValueItems(0).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
            Columns(2).ValueItems(0).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(2).ValueItems(0).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(2).ValueItems(0).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(2).ValueItems(0).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(2).ValueItems(0).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
            Columns(2).ValueItems(0).DisplayValue.vt=   9
            Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(2).ValueItems(1)._DefaultItem=   0
            Columns(2).ValueItems(1).Value=   "N"
            Columns(2).ValueItems(1).Value.vt=   8
            Columns(2).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(2).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(2).ValueItems(1).DisplayValue(1)=   "AAAAAAC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(2).ValueItems(1).DisplayValue(2)=   "vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(2).ValueItems(1).DisplayValue(3)=   "vb69vb69vb69vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(2).ValueItems(1).DisplayValue(4)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr17eXt7eXt7eXt7eXt7eXt7"
            Columns(2).ValueItems(1).DisplayValue(5)=   "eXt7eXt7eXt7eXt7eXt7eXt7eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69"
            Columns(2).ValueItems(1).DisplayValue(6)=   "vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+"
            Columns(2).ValueItems(1).DisplayValue(7)=   "vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29"
            Columns(2).ValueItems(1).DisplayValue(8)=   "vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69"
            Columns(2).ValueItems(1).DisplayValue(9)=   "vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69"
            Columns(2).ValueItems(1).DisplayValue(10)=   "vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+"
            Columns(2).ValueItems(1).DisplayValue(11)=   "vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(2).ValueItems(1).DisplayValue(12)=   "vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(2).ValueItems(1).DisplayValue(13)=   "vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+vf///72+vb2+vb2+vb2+vb2+vb2+"
            Columns(2).ValueItems(1).DisplayValue(14)=   "vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29vr29vr29vr3///+9vr29vr29vr29"
            Columns(2).ValueItems(1).DisplayValue(15)=   "vr29vr29vr29vr29vr29vr29vr29vr17eXu9vr29vr29vr29vr0Avb69vb69vb69vb69////vb69"
            Columns(2).ValueItems(1).DisplayValue(16)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69e3l7vb69vb69vb69vb69AL2+vb2+vb2+vb2+"
            Columns(2).ValueItems(1).DisplayValue(17)=   "vf///72+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vXt5e72+vb2+vb2+vb2+vQC9vr29"
            Columns(2).ValueItems(1).DisplayValue(18)=   "vr29vr29vr3///////////////////////////////////////////////+9vr29vr29vr29vr29"
            Columns(2).ValueItems(1).DisplayValue(19)=   "vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(2).ValueItems(1).DisplayValue(20)=   "vb69vb69vb69AL2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+vb2+"
            Columns(2).ValueItems(1).DisplayValue(21)=   "vb2+vb2+vb2+vb2+vb2+vQC9vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29vr29"
            Columns(2).ValueItems(1).DisplayValue(22)=   "vr29vr29vr29vr29vr29vr29vr29vr0Avb69vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69"
            Columns(2).ValueItems(1).DisplayValue(23)=   "vb69vb69vb69vb69vb69vb69vb69vb69vb69vb69AA=="
            Columns(2).ValueItems(1).DisplayValue.vt=   9
            Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
            Columns(2).ValueItems.Count=   2
            Columns(2).Caption=   "Quantidade"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Situacao"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Pedido"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   0
            Columns(5)._MaxComboItems=   5
            Columns(5).Caption=   "AF"
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "CodReduzido"
            Columns(6).DataField=   ""
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "CodCategoria"
            Columns(7).DataField=   ""
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "CodEstruturado"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "UltNivel"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(10)._VlistStyle=   0
            Columns(10)._MaxComboItems=   5
            Columns(10).Caption=   "Status"
            Columns(10).DataField=   "cost_tx_Descricao"
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(11)._VlistStyle=   0
            Columns(11)._MaxComboItems=   5
            Columns(11).Caption=   "QuantidadePrev"
            Columns(11).DataField=   ""
            Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(12)._VlistStyle=   0
            Columns(12)._MaxComboItems=   5
            Columns(12).Caption=   "PrecoPrev"
            Columns(12).DataField=   ""
            Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(13)._VlistStyle=   0
            Columns(13)._MaxComboItems=   5
            Columns(13).Caption=   "Observação"
            Columns(13).DataField=   ""
            Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   14
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=14"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=7832"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=7752"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
            Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=1455"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1376"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66065"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(18)=   "Column(2).Width=1879"
            Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=1799"
            Splits(0)._ColumnProps(21)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(22)=   "Column(2).AllowSizing=0"
            Splits(0)._ColumnProps(23)=   "Column(2)._ColStyle=74258"
            Splits(0)._ColumnProps(24)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(25)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(26)=   "Column(2).AllowFocus=0"
            Splits(0)._ColumnProps(27)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(28)=   "Column(3).Width=106"
            Splits(0)._ColumnProps(29)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(30)=   "Column(3)._WidthInPix=26"
            Splits(0)._ColumnProps(31)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._ColStyle=66064"
            Splits(0)._ColumnProps(33)=   "Column(3).Visible=0"
            Splits(0)._ColumnProps(34)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(35)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(36)=   "Column(4).Width=1535"
            Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=1455"
            Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66066"
            Splits(0)._ColumnProps(41)=   "Column(4).Visible=0"
            Splits(0)._ColumnProps(42)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(44)=   "Column(5).Width=1561"
            Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=1482"
            Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=66066"
            Splits(0)._ColumnProps(49)=   "Column(5).Visible=0"
            Splits(0)._ColumnProps(50)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(52)=   "Column(6).Width=529"
            Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=450"
            Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(56)=   "Column(6)._ColStyle=66064"
            Splits(0)._ColumnProps(57)=   "Column(6).Visible=0"
            Splits(0)._ColumnProps(58)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(59)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(60)=   "Column(7).Width=2725"
            Splits(0)._ColumnProps(61)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(62)=   "Column(7)._WidthInPix=2646"
            Splits(0)._ColumnProps(63)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(64)=   "Column(7)._ColStyle=66064"
            Splits(0)._ColumnProps(65)=   "Column(7).Visible=0"
            Splits(0)._ColumnProps(66)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(67)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(68)=   "Column(8).Width=2725"
            Splits(0)._ColumnProps(69)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(70)=   "Column(8)._WidthInPix=2646"
            Splits(0)._ColumnProps(71)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(72)=   "Column(8)._ColStyle=66064"
            Splits(0)._ColumnProps(73)=   "Column(8).Visible=0"
            Splits(0)._ColumnProps(74)=   "Column(8).WrapText=1"
            Splits(0)._ColumnProps(75)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(76)=   "Column(9).Width=2725"
            Splits(0)._ColumnProps(77)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(78)=   "Column(9)._WidthInPix=2646"
            Splits(0)._ColumnProps(79)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(80)=   "Column(9)._ColStyle=66064"
            Splits(0)._ColumnProps(81)=   "Column(9).Visible=0"
            Splits(0)._ColumnProps(82)=   "Column(9).WrapText=1"
            Splits(0)._ColumnProps(83)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(84)=   "Column(10).Width=3704"
            Splits(0)._ColumnProps(85)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(86)=   "Column(10)._WidthInPix=3625"
            Splits(0)._ColumnProps(87)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(88)=   "Column(10)._ColStyle=66064"
            Splits(0)._ColumnProps(89)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(90)=   "Column(10).WrapText=1"
            Splits(0)._ColumnProps(91)=   "Column(10).Order=11"
            Splits(0)._ColumnProps(92)=   "Column(11).Width=2725"
            Splits(0)._ColumnProps(93)=   "Column(11).DividerColor=0"
            Splits(0)._ColumnProps(94)=   "Column(11)._WidthInPix=2646"
            Splits(0)._ColumnProps(95)=   "Column(11)._EditAlways=0"
            Splits(0)._ColumnProps(96)=   "Column(11)._ColStyle=66064"
            Splits(0)._ColumnProps(97)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(98)=   "Column(11).WrapText=1"
            Splits(0)._ColumnProps(99)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(100)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(101)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(102)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(103)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(104)=   "Column(12)._ColStyle=66064"
            Splits(0)._ColumnProps(105)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(106)=   "Column(12).WrapText=1"
            Splits(0)._ColumnProps(107)=   "Column(12).Order=13"
            Splits(0)._ColumnProps(108)=   "Column(13).Width=2725"
            Splits(0)._ColumnProps(109)=   "Column(13).DividerColor=0"
            Splits(0)._ColumnProps(110)=   "Column(13)._WidthInPix=2646"
            Splits(0)._ColumnProps(111)=   "Column(13)._EditAlways=0"
            Splits(0)._ColumnProps(112)=   "Column(13)._ColStyle=131600"
            Splits(0)._ColumnProps(113)=   "Column(13).Visible=0"
            Splits(0)._ColumnProps(114)=   "Column(13).WrapText=1"
            Splits(0)._ColumnProps(115)=   "Column(13).Order=14"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   2
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   12632256
            RowDividerColor =   12632256
            RowSubDividerColor=   12632256
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&,.bold=0,.fontsize=825"
            _StyleDefs(7)   =   ":id=1,.italic=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
            _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37,.alignment=2"
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=-1,.fontsize=825"
            _StyleDefs(11)  =   ":id=2,.italic=0,.underline=0,.strikethrough=0,.charset=0"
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
            _StyleDefs(24)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
            _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
            _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
            _StyleDefs(27)  =   "Splits(0).FooterStyle:id=45,.parent=3"
            _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
            _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
            _StyleDefs(30)  =   "Splits(0).EditorStyle:id=47,.parent=7"
            _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
            _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
            _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
            _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
            _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
            _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=66,.parent=43,.alignment=0,.valignment=2"
            _StyleDefs(37)  =   ":id=66,.wraptext=-1,.locked=-1"
            _StyleDefs(38)  =   "Splits(0).Columns(0).HeadingStyle:id=63,.parent=44,.alignment=2"
            _StyleDefs(39)  =   "Splits(0).Columns(0).FooterStyle:id=64,.parent=45"
            _StyleDefs(40)  =   "Splits(0).Columns(0).EditorStyle:id=65,.parent=47"
            _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=2"
            _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44"
            _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
            _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
            _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=70,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(46)  =   ":id=70,.wraptext=-1,.locked=-1"
            _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=45"
            _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=47"
            _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=24,.parent=43"
            _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
            _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
            _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
            _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=78,.parent=43,.alignment=1"
            _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=75,.parent=44"
            _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=76,.parent=45"
            _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=77,.parent=47"
            _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=74,.parent=43,.alignment=1"
            _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=71,.parent=44"
            _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=72,.parent=45"
            _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=73,.parent=47"
            _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=20,.parent=43"
            _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=17,.parent=44"
            _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=18,.parent=45"
            _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=19,.parent=47"
            _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=28,.parent=43"
            _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=25,.parent=44"
            _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=26,.parent=45"
            _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=27,.parent=47"
            _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=32,.parent=43"
            _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=29,.parent=44"
            _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=30,.parent=45"
            _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=31,.parent=47"
            _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=58,.parent=43"
            _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=44"
            _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=45"
            _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=47"
            _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=62,.parent=43"
            _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=59,.parent=44"
            _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=60,.parent=45"
            _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=61,.parent=47"
            _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=82,.parent=43"
            _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=44"
            _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=45"
            _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=47"
            _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=86,.parent=43"
            _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=44"
            _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=45"
            _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=47"
            _StyleDefs(90)  =   "Splits(0).Columns(13).Style:id=90,.parent=43"
            _StyleDefs(91)  =   "Splits(0).Columns(13).HeadingStyle:id=87,.parent=44"
            _StyleDefs(92)  =   "Splits(0).Columns(13).FooterStyle:id=88,.parent=45,.namedParent=37"
            _StyleDefs(93)  =   "Splits(0).Columns(13).EditorStyle:id=89,.parent=47"
            _StyleDefs(94)  =   "Named:id=33:Normal"
            _StyleDefs(95)  =   ":id=33,.parent=0"
            _StyleDefs(96)  =   "Named:id=34:Heading"
            _StyleDefs(97)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(98)  =   ":id=34,.wraptext=-1"
            _StyleDefs(99)  =   "Named:id=35:Footing"
            _StyleDefs(100) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(101) =   "Named:id=36:Selected"
            _StyleDefs(102) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(103) =   "Named:id=37:Caption"
            _StyleDefs(104) =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(105) =   "Named:id=38:HighlightRow"
            _StyleDefs(106) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(107) =   "Named:id=39:EvenRow"
            _StyleDefs(108) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(109) =   "Named:id=40:OddRow"
            _StyleDefs(110) =   ":id=40,.parent=33"
            _StyleDefs(111) =   "Named:id=41:RecordSelector"
            _StyleDefs(112) =   ":id=41,.parent=34"
            _StyleDefs(113) =   "Named:id=42:FilterBar"
            _StyleDefs(114) =   ":id=42,.parent=33"
         End
      End
   End
   Begin MSAdodcLib.Adodc datCC 
      Height          =   330
      Left            =   8700
      Top             =   1020
      Visible         =   0   'False
      Width           =   2505
      _ExtentX        =   4419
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
      Caption         =   "DatCC"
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
   Begin VB.CheckBox ChkProcesso 
      Caption         =   "Gravar Processo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   255
      Left            =   120
      TabIndex        =   29
      Top             =   5100
      Width           =   1905
   End
   Begin VB.CommandButton CmdDesistir 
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
      Left            =   5250
      TabIndex        =   31
      Top             =   5085
      Width           =   1365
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
      Height          =   330
      Left            =   2775
      TabIndex        =   30
      Top             =   5085
      Width           =   1365
   End
End
Attribute VB_Name = "FrmSolicitacoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFL_CODSOLICITACAO As Long     'Armazena a chave
'Variáveis para viabilizar utilização dos grids unbound
Dim VFV_ITENS As New XArray        'Vetor do grid de itens de uma solicitação
Dim XFT_UNIDADE As String          'I-Inserir, A-Alterar, E-Excluir
Dim XFL_SOLICITANTE As Long        'cOdigo do Solicitante para alteração
'Dim XFL_PCR As Long                'Codigo do CR para alteração
Dim XGB_COMBOMATERIAL As Boolean
Sub subEnviarEmailSolicitacao() '(XLT_STATUS As String)

  'Exit Sub
  
  Dim XLT_ARQUIVO As String
  Dim XLO_RECORDSET As New ADODB.Recordset
  Dim XLT_MOTIVO As String
  Dim XLT_SERVIDOR As String
  Dim XLT_PORTA As String
  Dim XLO_PADRAO As New ADODB.Recordset
  Dim XLT_SQL As String
  Dim XLT_EMAIL As String
  Dim XLT_REMETENTE As String
  Dim xOperador As Integer
  Dim XLT_MENSAGEM As String 'Mensagem que será enviada no email - Larissa Moura 19/05/08

  
  Me.MousePointer = vbHourglass
  
  'Pegando E-mail do Destinatáro
'  XLT_SQL = "SELECT  func_tx_Email, func_tx_nome FROM Funcionarios " & _
'                " WHERE func_cd_Operador IN " & "(SELECT  func_cd_Operador " & _
'                " FROM FuncionarioCR WHERE cere_cd_Pcr = " & datCC.Recordset("cere_cd_pcr").Value & " and func_cd_Operador <> 15)"
  
  XLT_SQL = "SELECT Gestor.func_tx_Email func_tx_EmailGestor, Gestor.func_tx_Nome func_tx_NomeGestor, Diretor.func_tx_Email func_tx_EmailDiretor, Diretor.func_tx_Nome func_tx_NomeDiretor FROM CentroResultados " & _
          "LEFT JOIN Funcionarios Gestor ON CentroResultados.func_cd_gestor = Gestor.func_cd_Operador " & _
          "LEFT JOIN Funcionarios Diretor ON CentroResultados.func_cd_diretor = Diretor.func_cd_Operador " & _
          "Where CentroResultados.cere_cd_Pcr = " & datCC.Recordset("cere_cd_pcr").Value
  
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  'Verificando se existe gestor Vínculado ao CR
  If XLO_RECORDSET.EOF Then
      MsgBox " Não existe gestor vinculado a este CR." + Chr(13) + "O e-mail não pôde ser enviado. Favor cadastrar e depois alterar a solicitação!", vbCritical, "ATENÇÃO"
      Me.MousePointer = vbDefault
      XLO_RECORDSET.Close
      Exit Sub
  End If
  
  'Verificando se existe e-mail cadastrado
  If IsNull(XLO_RECORDSET!func_tx_EmailGestor) Or XLO_RECORDSET!func_tx_EmailGestor = "" Then
        'MsgBox "O seu gestor (" & XLO_RECORDSET!func_tx_nome & ") não possui email cadastrado." + Chr(13) + "Favor Cadastrar e depois alterar a solicitação!", vbCritical, "ATENÇÃO"
        MsgBox "O gestor do CR " & datCC.Recordset("cere_tx_descricao") + Chr(13) & " não possui email cadastrado." + Chr(13) + "Favor Cadastrar e depois alterar a solicitação!", vbCritical, "ATENÇÃO"
        Me.MousePointer = vbDefault
        XLO_RECORDSET.Close
        Exit Sub
  End If
  
  While Not XLO_RECORDSET.EOF
  
    If Not IsNull(XLO_RECORDSET!func_tx_EmailDiretor) Then
       XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_EmailGestor + ";" + XLO_RECORDSET!func_tx_EmailDiretor + ";"
    Else
         XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_EmailGestor + ";"
    End If
    
    XLO_RECORDSET.MoveNext
     
  Wend
  XLT_EMAIL = Left(XLT_EMAIL, Len(XLT_EMAIL) - 1)
  
  XLO_RECORDSET.Close
  
  'Pegando o Email do Remetente
  XLT_SQL = "SELECT  func_tx_Email FROM Funcionarios WHERE func_tx_Nome LIKE '" & TxtSolicitante.Text & "'"
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  If Not XLO_RECORDSET.EOF Then
    XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
  Else
      MsgBox "Seu e-mail não está cadastrado. Favor cadastrar!", vbCritical, "ATENÇÃO"
      Me.MousePointer = vbDefault
      XLO_RECORDSET.Close
      Exit Sub
  End If
  
  
  
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas")
  Set XLO_RECORDSET = Conexao.Execute("SELECT * FROM ConsCOMFrmSolicitacoes WHERE Soli_cd_codigo = " & Chave)
  
  'XLO_RECORDSET.MoveFirst
  
  
  XLT_ARQUIVO = App.Path & "\Relatorios\Solicitacao" & Chave & ".rtf"
     
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\FrmSolicitacaoCompra.rpt")
    
  With XGR_RELATORIO
      .Database.SetDataSource XLO_RECORDSET, 3, 1
      .FormulaFields.GetItemByName("Codigo").Text = PCodEmpresa
      .ExportOptions.FormatType = crEFTExactRichText
      .ExportOptions.DestinationType = crEDTDiskFile
      .ExportOptions.DiskFileName = XLT_ARQUIVO
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  
  
  'Esse formulário ajusta as margens antes de exportar
  XGR_RELATORIO.Export False
  
  Set XGR_RELATORIO = Nothing
  Set XGR_APLICACAO = Nothing
  
  'Quando dá o verify database dentro do FrmVisRelatorio o recordset vai para eof
  'XLO_RECORDSET.MoveFirst
  
  'Inclusão da justificativa da solicitação no corpo da mensagem - Larissa Moura 19/05/08
  XLT_MENSAGEM = "Favor acessar o Qualicomp para aprovar a Solicitação de Compras nº " & Chave & " relacionada ao CR " & datCC.Recordset("cere_tx_descricao") + Chr(13) + " Justificativa: " + TxtJustificativa.Text

  
  With FrmEnviarEmail
    .Servidor = XLT_SERVIDOR
    .Porta = XLT_PORTA
    .Assunto = "SOLICITAÇÃO DE COMPRAS nº" & Chave
    .Mensagem = XLT_MENSAGEM
    .Remetente = XLT_REMETENTE
    .Destinatario = XLT_EMAIL
    .Anexos = XLT_ARQUIVO
    .Show vbModal
  End With

  XLO_RECORDSET.Close
  Set XLO_RECORDSET = Nothing
  'XLO_RECORDSET.Close
  
  DeleteFile (XLT_ARQUIVO)  'Deleta o arquivo criado
  
  Me.MousePointer = vbDefault

End Sub

Sub subEnviarEmailAprovacao() '(XLT_STATUS As String)

  'Exit Sub
  
  Dim XLT_ARQUIVO As String
  Dim XLO_RECORDSET As New ADODB.Recordset
  Dim XLT_MOTIVO As String
  Dim XLT_SERVIDOR As String
  Dim XLT_PORTA As String
  Dim XLO_PADRAO As New ADODB.Recordset
  Dim XLT_SQL As String
  Dim XLT_EMAIL As String
  Dim XLT_REMETENTE As String
  Dim xOperador As Integer

  
  Me.MousePointer = vbHourglass
  
  'Cássio 29/08/2013
  'Se o usuário não tiver permissão para autorizar solicitações de compras
  If Not FunVerifica_Permissao_SemMsg("FrmSolicitacoes", 4) Then
        'Verificando se o usuário ativo é gestor do CR
         XLT_SQL = "SELECT func_tx_nome, func_tx_email FROM centroresultados " & _
                  "INNER JOIN funcionarios ON funcionarios.func_cd_operador = centroresultados.func_cd_gestor " & _
                  "OR funcionarios.func_cd_operador = centroresultados.func_cd_diretor " & _
                  "WHERE " & _
                  "centroresultados.cere_cd_Pcr = " & datCC.Recordset("cere_cd_pcr").Value & " AND funcionarios. func_tx_nome = '" & XGT_USUARIO & "'"
                  
        SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
        
         'Verificando se existe gestor Vínculado ao CR
        If XLO_RECORDSET.EOF Then
            MsgBox " Não existe gestor ou diretor vinculado a este CR." + Chr(13) + "O e-mail não pôde ser enviado. Favor cadastrar e depois alterar a solicitação!", vbCritical, "ATENÇÃO"
            Me.MousePointer = vbDefault
            XLO_RECORDSET.Close
            Exit Sub
        End If
        
        'Verificando se existe e-mail cadastrado
        If IsNull(XLO_RECORDSET!func_tx_Email) Or XLO_RECORDSET!func_tx_Email = "" Then
              MsgBox "O seu gestor ou diretor(" & XLO_RECORDSET!func_tx_nome & ") não possui email cadastrado." + Chr(13) + "Favor Cadastrar e depois alterar a solicitação!", vbCritical, "ATENÇÃO"
              Me.MousePointer = vbDefault
              XLO_RECORDSET.Close
              Exit Sub
        End If
        
        'Setando o e-mail do remetente se ele for gestor do CR
        XLT_REMETENTE = ""
        
        While Not XLO_RECORDSET.EOF
           If XGT_USUARIO = XLO_RECORDSET!func_tx_nome Then
              XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
           End If
           XLO_RECORDSET.MoveNext
        Wend
        
        'Se não for gestor do CR
        If XLT_REMETENTE = "" Then
              MsgBox "Você não é gestor ou diretor desse CR portanto o e-mail não pôde ser enviado!", vbCritical, "ATENÇÃO"
              Me.MousePointer = vbDefault
              XLO_RECORDSET.Close
              Exit Sub
        End If
  Else
        XLT_SQL = "SELECT  func_tx_Email FROM Funcionarios WHERE func_cd_Operador =" & func_cd_operador
        SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
        
        While Not XLO_RECORDSET.EOF
              XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
           XLO_RECORDSET.MoveNext
        Wend
        
  End If
  
  XLO_RECORDSET.Close
  
  'Pegando o Email do Destinatário
  XLT_SQL = "SELECT  func_tx_Nome, func_tx_Email FROM Funcionarios WHERE func_tx_Nome LIKE '" & TxtSolicitante.Text & "'"
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  If Not XLO_RECORDSET.EOF Then
    XLT_EMAIL = XLO_RECORDSET!func_tx_Email
    XLO_RECORDSET.Close
  Else
      MsgBox "Seu e-mail não está cadastrado. Favor cadastrar!", vbCritical, "ATENÇÃO"
      Me.MousePointer = vbDefault
      XLO_RECORDSET.Close
      Exit Sub
  End If
 
  If PFantasia = "QUALIDADOS" Or PFantasia = "QUALINFO INFORMATICA" Then
    XLT_SQL = "SELECT Funcionarios.func_tx_Nome, Funcionarios.func_tx_Email FROM Funcionarios " & _
              " INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Funcionarios.cere_cd_Pcr " & _
              " INNER JOIN Habilitacoes  ON Habilitacoes.func_cd_Operador = Funcionarios.func_cd_Operador " & _
              " WHERE Habilitacoes.habi_bl_Habilitado = 'S' AND Habilitacoes.roti_tx_Ordem = 1 AND Habilitacoes.roti_tx_Programa = 'FrmPedidos'" & _
              " AND CentroResultados.empr_cd_Empresa = " & PCodEmpresa & " AND Funcionarios.func_tx_Nome <> '" & TxtSolicitante.Text & "'"
    SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
    
    XLT_EMAIL = XLT_EMAIL & ";"
    
    While Not XLO_RECORDSET.EOF

        If Not IsNull(XLO_RECORDSET!func_tx_Email) Then
            XLT_EMAIL = XLT_EMAIL & XLO_RECORDSET!func_tx_Email & ";"
        End If
        XLO_RECORDSET.MoveNext
    Wend
    XLO_RECORDSET.Close
  End If
   
   XLT_EMAIL = Left(XLT_EMAIL, Len(XLT_EMAIL) - 1)
  
  With FrmEnviarEmail
    .Servidor = XLT_SERVIDOR
    .Porta = XLT_PORTA
    .Assunto = "SOLICITAÇÃO DE COMPRAS nº" & Chave
    .Mensagem = CboStatus.Text
    .Remetente = XLT_REMETENTE
    .Destinatario = XLT_EMAIL
    .Anexos = XLT_ARQUIVO
    .Show vbModal
  End With

  Me.MousePointer = vbDefault

End Sub
'alimenta o grid de unidades
Sub subAlimentaGrid(XLV_CODIGO As Variant)
    Dim XLT_SQL As String
'    XLT_SQL = "SELECT ItensSolicitacoes.*, Materiais.mate_tx_NomeBase, Categorias.cate_cd_Categoria, Categorias.cate_cd_Estruturado, Categorias.cate_cd_UltNivel FROM (Categorias INNER JOIN Materiais ON (Categorias.cate_cd_Categoria = Materiais.cate_cd_Categoria) AND (Categorias.cate_cd_Categoria = Materiais.cate_cd_Categoria)) INNER JOIN ItensSolicitacoes ON Materiais.mate_cd_Reduzido = ItensSolicitacoes.mate_cd_Reduzido WHERE soli_cd_codigo = " & XLV_CODIGO
    XLT_SQL = "SELECT * FROM ConsCOMitensSolicitacoes WHERE soli_cd_codigo = " & XLV_CODIGO
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "unfo_cd_UnidadeFornecimento", _
                                  "itso_nr_Quantidade", "", "pedi_cd_Pedido", _
                                  "aufo_cd_Codigo", "mate_cd_reduzido", _
                                  "cate_cd_Categoria", "cate_cd_Estruturado", _
                                  "cate_cd_UltNivel", "cost_tx_Descricao", _
                                  "itso_nr_QuantidadePrev", "itso_vl_PrecoPrev", "itso_tx_observacao"), _
                    VFV_ITENS, FrmSolicitacoes.TDBGrid1  'alteracao realizada 08/01/2009 - Lucas Santiago
End Sub

Sub subChecaStatus()
    Dim XLT_STATUS As String
    
    'Só considera estes Status porque a alteração
    'só poderá ser feita até o status=S03
    XLT_STATUS = "S01"
    If ChkAutorizado.Value = 1 Then
        'Status 02 - Solicitação Aprovada pelo gerente da área
        XLT_STATUS = "S03"
    ElseIf ChkNaoAutorizado.Value = 1 Then
        'Status 03 - Solicitação NÃO Aprovada pelo gerente da área
        XLT_STATUS = "S02"
    End If
    CboStatus.BoundText = XLT_STATUS
End Sub

Private Sub CboCategoria_Change()
  If CboCategoria.Text <> "" Then
    DatCboCategoria.Recordset.Bookmark = CboCategoria.SelectedItem
    MskCategoria.PromptInclude = False
    MskCategoria.Text = DatCboCategoria.Recordset.Fields("cate_cd_Estruturado").Value
    MskCategoria.PromptInclude = True
    
    If XGB_COMBOMATERIAL = False Then
    'Se não veio através da mudança do combo de material
      subConectarControleDadosNV DatCboMaterial, _
        "SELECT * FROM ConsCOMMateriaisCombo " & _
        "WHERE cate_cd_Estruturado LIKE '" & funTiraMascara(DatCboCategoria.Recordset.Fields("cate_cd_Estruturado").Value) & "%' " & _
        "ORDER BY mate_tx_NomeBase", Estatico
        
      CboMaterial.BoundText = ""
    End If
  Else
    CboMaterial.BoundText = ""
    
    subConectarControleDadosNV DatCboMaterial, _
        "SELECT * FROM ConsCOMMateriaisCombo " & _
        "ORDER BY mate_tx_NomeBase", Estatico
  End If
End Sub

Private Sub cboCC_Change()

  Dim XLT_SQL As String
  Dim XLO_RECORDSET As Object
    
  XLT_SQL = ""
  
  If Not IsNull(cboCC.SelectedItem) Then
        datCC.Recordset.Bookmark = cboCC.SelectedItem
        
    If datCC.Recordset.Fields("cere_tx_tipo") = "A" Then
        mskCC.Text = cboCC.BoundText
    Else
        Me.cboCC.Text = ""
        Me.mskCC.PromptInclude = False
        Me.mskCC.Text = ""
        MsgBox "Escolha um centro de resultado analítico!", vbInformation, "Centro de Resultado"
    End If
    
    
    XLT_SQL = "SELECT func_tx_nome, func_tx_email FROM centroresultados " & _
            "INNER JOIN funcionarios ON funcionarios.func_cd_operador = centroresultados.func_cd_gestor " & _
            "OR funcionarios.func_cd_operador = centroresultados.func_cd_diretor " & _
            "WHERE " & _
            "centroresultados.cere_cd_Pcr = " & datCC.Recordset("cere_cd_pcr").Value & " AND funcionarios. func_tx_nome = '" & XGT_USUARIO & "'"
            
    SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
    
    PanAutorizacao.Enabled = False
    
    'Se o usuário for o gestor/diretor do CR ou ter permissão para autorizar solicitações, o painel Autorização de Solicitações é habilitado
    If Not XLO_RECORDSET.EOF Or FunVerifica_Permissao_SemMsg("FrmSolicitacoes", 4) Then
        PanAutorizacao.Enabled = True
    Else
        If ChkAutorizado.Value = 1 And TxtAutorizador.Text = XGT_USUARIO Then
            ChkAutorizado.Value = Unchecked
        End If
    End If
    XLO_RECORDSET.Close
  End If
End Sub

Private Sub cboMaterial_Change()
  
  XGB_COMBOMATERIAL = False
  If (CboMaterial.Text <> "") And (Not IsNull(CboMaterial.SelectedItem)) Then
    DatCboMaterial.Recordset.Bookmark = CboMaterial.SelectedItem
    subConectarControleDadosNV DatCboUnidade, _
      "SELECT * FROM UnidadesFornecimento " & _
      "WHERE mate_cd_Reduzido = " & DatCboMaterial.Recordset("mate_cd_Reduzido").Value, _
      Estatico
    DatCboUnidade.Recordset.Find "unfo_bl_UnidadeFornecimento='S'"
    If Not DatCboUnidade.Recordset.EOF Then
      CboUnidade.BoundText = DatCboUnidade.Recordset.Fields("unfo_cd_UnidadeFornecimento")
    End If
    
    'Mostra a categoria do material escolhido no combo de categoria
    '(apenas se a categoria não foi previamente escolhida)
      XGB_COMBOMATERIAL = True
      CboCategoria.BoundText = DatCboMaterial.Recordset("cate_cd_estruturado").Value
  End If
  XGB_COMBOMATERIAL = False
End Sub

Private Sub cboMaterial_DblClick(Area As Integer)
    
    If Not FunVerifica_Permissao("TelaMateriais", "2") Then Exit Sub
    
    FrmMateriais.Show 1
    Set Formulario = FrmMateriais
    Formulario.Top = 1000
    Formulario.Left = 0
    
    Me.DatCboMaterial.Refresh
    Me.CboMaterial.BoundText = XGV_MATERIAIS
    
End Sub

Private Sub ChkAutorizado_Click()
    If ChkAutorizado.Value = 1 Then
        If ChkNaoAutorizado.Value = 1 Then
            ChkNaoAutorizado.Value = 0
        End If
        TxtAutorizador.Text = XGT_USUARIO
        TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
    Else
        TxtAutorizador.Text = ""
        TxtDtAutorizacao.Text = ""
    End If
    Call subChecaStatus
End Sub

Private Sub ChkNaoAutorizado_Click()
    If ChkNaoAutorizado.Value = 1 Then
        If ChkAutorizado.Value = 1 Then
            ChkAutorizado.Value = 0
        End If
        TxtAutorizador.Text = XGT_USUARIO
        TxtDtAutorizacao.Text = Format(Now, "dd/mm/yyyy")
        TxtJustificativaNAprov.Enabled = True
    Else
        TxtAutorizador.Text = ""
        TxtDtAutorizacao.Text = ""
        TxtJustificativaNAprov.Enabled = False
    End If
    Call subChecaStatus
End Sub

'altera unidade
Private Sub CmdAlterarItem_Click()
    If Len(Trim(TDBGrid1.Columns("Unidade").Text)) <> 0 Then
        XFT_UNIDADE = "A"
        subDesabilitaBotoes
        TDBGrid1.Enabled = False
        
        subConectarControleDadosNV DatCboMaterial, _
          "SELECT * FROM ConsCOMMateriaisCombo ORDER BY mate_tx_NomeBase", Estatico
        subConectarControleDadosNV DatCboCategoria, _
          "SELECT * FROM ConsGENCatCombo WHERE cate_cd_UltNivel > 1 order by cate_tx_Descricao", Estatico
        
        PanCadItem.Visible = True
        PanCadItem.Enabled = True
        CboCategoria.BoundText = TDBGrid1.Columns("CodCategoria").Text
        CboMaterial.BoundText = TDBGrid1.Columns("CodReduzido").Text
        CboUnidade.BoundText = TDBGrid1.Columns("Unidade").Text
        TxtQuantidade.Text = TDBGrid1.Columns("Quantidade").Text
        TxtQtdPrevista.Text = TDBGrid1.Columns("QuantidadePrev").Text
        TxtPrecoPrev.Text = Format(TDBGrid1.Columns("PrecoPrev").Text, "standard")
        TxtObservacao.Text = TDBGrid1.Columns("Observação").Text  ' inserido 08/01/2009 - Lucas Santiago
        CboCategoria.Enabled = False
        CboMaterial.Enabled = False
        TxtQuantidade.SetFocus
'  Call subAjustaPainelCategoria(TDBGrid1.Columns("CodEstruturado").Text, TDBGrid1.Columns("UltNivel").Text)
    End If
End Sub

Private Sub CmdConfirmarItem_Click()

  Dim XLT_PRECOPREVISTO As String
  'verifica informações
  If FunObrigatorioCBO(CboMaterial, "A seleção do material é Obrigatório") Then Exit Sub
  If FunObrigatorioCBO(CboUnidade, "A seleção da unidade de fornecimento é Obrigatório") Then Exit Sub
  If FunObrigatorioTXT(TxtQuantidade, "A quantidade é Obrigatória") Then Exit Sub
  
  If CSng(TxtQuantidade.Text) = 0 Then
     MsgBox "A quantidade deve ser maior que zero.", vbCritical, "ATENÇÃO"
     Exit Sub
  End If
  
  
  
  If XFT_UNIDADE = "I" Then
    subInsereRegistroVetor Array( _
      CboMaterial.Text, _
      CboUnidade.Text, _
      TxtQuantidade.Text, _
      "I", _
      "", _
      "", _
      CboMaterial.BoundText, _
      CboCategoria.BoundText, _
      DatCboMaterial.Recordset.Fields("cate_cd_Estruturado"), _
      DatCboMaterial.Recordset.Fields("cate_cd_UltNivel"), "", _
      TxtQtdPrevista.Text, _
      FunNuloVal(TxtPrecoPrev.Text), _
      TxtObservacao.Text), _
      VFV_ITENS, TDBGrid1   ' alteracao realizada 08/01/2009 - Lucas Santiago
  ElseIf XFT_UNIDADE = "A" Then
    With TDBGrid1
      .Columns("Material").Text = CboMaterial.Text
      .Columns("Unidade").Text = CboUnidade.Text
      .Columns("Quantidade").Text = TxtQuantidade.Text
      .Columns("Situacao").Text = "A"
      .Columns("CodReduzido").Text = CboMaterial.BoundText
      .Columns("CodCategoria").Text = CboCategoria.BoundText
      .Columns("CodEstruturado").Text = DatCboMaterial.Recordset.Fields("cate_cd_Estruturado")
      .Columns("UltNivel").Text = DatCboMaterial.Recordset.Fields("cate_cd_UltNivel")
      .Columns("QuantidadePrev") = TxtQtdPrevista.Text
      .Columns("PrecoPrev") = FunNuloVal(TxtPrecoPrev.Text)
      .Columns("Observação") = FunNuloVal(TxtObservacao.Text)
      .Update
    End With
  End If
  PanCadItem.Visible = False
  subHabilitaBotoes
  TDBGrid1.Enabled = True
End Sub

Private Sub CmdDesistir_Click()
  XGB_RESPOSTA = False
  Unload Me
End Sub

Private Sub CmdExcluirItem_Click()
  'exclui unidade
  Dim XLO_ITENS As Object
  
  If Len(Trim(TDBGrid1.Columns("Material").Text)) <> 0 Then
    'Verifica se tem Pedido vinculado a este item
    SubQOpenRecordset XLO_ITENS, "SELECT * FROM itensSolicitacoes WHERE soli_cd_Codigo = " & _
    XFL_CODSOLICITACAO & " AND mate_cd_reduzido = " & TDBGrid1.Columns("CodReduzido").Text & " AND pedi_cd_Pedido is not null", Estatico
    If Not XLO_ITENS.EOF Then
        MsgBox "Já existe um Pedido cadastrado para este Item da Solicitação, logo o mesmo não poderá ser excluído.", vbCritical, "ATENÇÃO"
        XLO_ITENS.Close
        Exit Sub
    End If
    XLO_ITENS.Close
    
    subDesabilitaBotoes
    TDBGrid1.Enabled = False
    If TDBGrid1.Columns("Situacao").Text <> "E" Then
        If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
            TDBGrid1.Columns("Situacao").Text = "E"
        End If
    Else
        If MsgBox("Cancela Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
            TDBGrid1.Columns("Situacao").Text = ""
        End If
    End If
    TDBGrid1.Enabled = True
    TDBGrid1.Update
    subHabilitaBotoes
  End If
  Exit Sub

ErroExcluir:
  funTrataErros (ComMensagem)
  Resume Next
End Sub

Sub subHabilitaBotoes()
  'habilita botoes de Itens
  TabSolicitacoes.Enabled = True
End Sub

Sub subDesabilitaBotoes()
'desabilita botoes de unidades
  TabSolicitacoes.Enabled = False
'  CmdInserirItem.Enabled = False
'  CmdAlterarItem.Enabled = False
'  CmdExcluirItem.Enabled = False
End Sub

Private Sub CmdInserirItem_Click()
  XFT_UNIDADE = "I"
  subDesabilitaBotoes
'  TDBGrid1.Enabled = False
  
  subConectarControleDadosNV DatCboMaterial, _
    "SELECT * FROM ConsCOMMateriaisCombo ORDER BY mate_tx_NomeBase", Estatico
  subConectarControleDadosNV DatCboCategoria, _
    "SELECT * FROM ConsGENCatCombo WHERE cate_cd_UltNivel > 1 order by cate_tx_Descricao", Estatico

  MskCategoria.PromptInclude = False
  MskCategoria.Text = ""
  MskCategoria.PromptInclude = True
  CboCategoria.BoundText = ""
  CboMaterial.BoundText = ""
  CboUnidade.BoundText = ""
  TxtQuantidade.Text = ""
  TxtQtdPrevista.Text = ""
  TxtPrecoPrev.Text = ""
  TxtObservacao.Text = ""   ' inserido 08/01/2009 - Lucas Santiago
  PanCadItem.Visible = True
  MskCategoria.SetFocus
  CboCategoria.Enabled = True
  CboMaterial.Enabled = True
End Sub

Private Sub CmdLimparCategoria_Click()
    CboCategoria.BoundText = ""
    MskCategoria.PromptInclude = False
    MskCategoria.Text = ""
    MskCategoria.PromptInclude = True
    
'    Call subAjustaPainelCategoria("", 0)
    subConectarControleDadosNV DatCboMaterial, "SELECT * FROM ConsESTMateriasCombo ORDER BY mate_tx_NomeBase", Estatico
End Sub

Private Sub CmdSairItem_Click()
'sair da inclusão de unidades
  PanCadItem.Visible = False
  subHabilitaBotoes
  CboCategoria.Enabled = True
  CboMaterial.Enabled = True
  TDBGrid1.Enabled = True
'  TDBGrid1.SetFocus
  Exit Sub
End Sub

Private Sub Form_Load()

  Set Formulario = Me
  
  'Carrega o status
  subConectarControleDadosNV DatCboStatus, "SELECT * FROM ControleStatus", Estatico
  'Carrega CCs
  If FunVerifica_Permissao_SemMsg("FrmSolicitacoes", 1) Then
      subConectarControleDadosNV datCC, _
        "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & _
        " ORDER BY desccombo", Estatico
  Else
  'Filtra os centros de custo onde o operador está envolvido
      subConectarControleDadosNV datCC, _
        "SELECT * FROM ConsGENCentroResultadoCombo WHERE empr_cd_empresa = " & PCodEmpresa & " AND func_cd_operador = " & func_cd_operador & _
        " ORDER BY desccombo", Estatico
  End If
    
  'Máscara do CC
  mskCC.Mask = pPCRmascara
  'Máscara de cat. de material
  MskCategoria.Mask = pCategoriaMascara
  
  'Verificar habilitação do usuário para alterar CC.
'Mauríco pediu para tirar
'  If Not FunVerifica_Permissao_SemMsg("FrmSolicitacoes", 5) Then
'    mskCC.Enabled = False
'    cboCC.Enabled = False
'  End If
  
  'Verificar habilitação do usuário para desabilitar painel de aprovação ou não
  If Not FunVerifica_Permissao_SemMsg("FrmSolicitacoes", 4) Then
    PanAutorizacao.Enabled = False
  End If
  
  If XInserir = "I" Then
    ChkProcesso.Enabled = True
    XFL_CODSOLICITACAO = Chave
    subPrepararInsercao
    subHabilitaBotoes
  ElseIf XInserir = "A" Or XInserir = "C" Or XInserir = "V" Then
    ChkProcesso.Enabled = False
    XFL_CODSOLICITACAO = Chave
    subPreencheCampos
    subHabilitaBotoes
'    'Verificar habilitação do usuário para desabilitar painel de aprovação ou não
'    If Not FunVerifica_Permissao("FrmSolicitacoes", 4) Then
'      PanAutorizacao.Enabled = False
'    End If
    If XInserir = "C" Then
      PanSolicitacao.Enabled = False
      TDBGrid1.Width = 7725             'alterado 09.01.2009 - Lucas Santiago
      TDBGrid1.Splits(0).Columns("Material").Width = 3540
      TDBGrid1.Columns("Status").Visible = True
      TDBGrid1.Columns("Pedido").Visible = True
      TDBGrid1.Columns("AF").Visible = True
      CmdGravar.Visible = False
    End If
  End If
End Sub

' Prepara para inclusão
Sub subPrepararInsercao()
    XFL_SOLICITANTE = func_cd_operador
'    XFL_PCR = XGL_CODPCR
    TxtSolicitante.Text = XGT_USUARIO
    
    'Centro de custo do funcionario (usuário)
    mskCC.PromptInclude = False
    mskCC.Text = XGL_CODPCR
    mskCC.PromptInclude = True
    mskCC_LostFocus
    
    DtpDtSolicitacao.Value = Format(Now(), "dd/mm/yyyy")
    TxtDescricao.Text = ""
    TxtJustificativa.Text = ""
    ChkAutorizado.Value = 0
    ChkNaoAutorizado.Value = 0
    TxtAutorizador.Text = ""
    TxtDtAutorizacao.Text = ""
    TxtJustificativaNAprov.Text = ""
    CboStatus.BoundText = "S01"
    
    subAlimentaGrid 0
End Sub

'preenche campos
Sub subPreencheCampos()
    Dim XLT_STATUS As String
    Dim XLO_SOLICITACAO As Object
    
    SubQOpenRecordset XLO_SOLICITACAO, "SELECT * FROM ConsCOMsolicitacoes WHERE soli_cd_Codigo = " & CStr(Chave), "Estatico"
    
    'preenchimento dos campos
    XFL_SOLICITANTE = XLO_SOLICITACAO!func_cd_Solicitante
'    XFL_PCR = FunNulo(XLO_SOLICITACAO!cere_cd_pcr)
    TxtSolicitante.Text = FunNulo(XLO_SOLICITACAO!Solicitante)
    
    'Centro de custo do funcionario (usuário)
    mskCC.PromptInclude = False
    mskCC.Text = FunNulo(XLO_SOLICITACAO!cere_cd_estruturado)
    mskCC.PromptInclude = True
    mskCC_LostFocus
    
    DtpDtSolicitacao.Value = Format(FunNulo(XLO_SOLICITACAO!soli_dt_Solicitacao), "dd/mm/yyyy")
    TxtDescricao.Text = FunNulo(XLO_SOLICITACAO!soli_tx_Descricao)
    TxtJustificativa.Text = FunNulo(XLO_SOLICITACAO!soli_me_Justificativa)
    ChkAutorizado.Value = 0
    ChkNaoAutorizado.Value = 0
    XLT_STATUS = FunNulo(XLO_SOLICITACAO!soli_tx_Status)
    If XLT_STATUS = "S02" Then   'Solicitação NÃO Autorizada
      ChkNaoAutorizado.Value = 1
      TxtDtAutorizacao.Text = Format(FunNulo(XLO_SOLICITACAO!soli_dt_Retorno), "dd/mm/yyyy")
    ElseIf Val(Right(XLT_STATUS, 2)) > 2 Then  'Solicitação Autorizada
      ChkAutorizado.Value = 1
      TxtDtAutorizacao.Text = Format(FunNulo(XLO_SOLICITACAO!soli_dt_autorizacao), "dd/mm/yyyy")
    End If
    TxtAutorizador.Text = FunNulo(XLO_SOLICITACAO!Autorizador)
    TxtJustificativaNAprov.Text = FunNulo(XLO_SOLICITACAO!soli_me_DescNAprov)
    CboStatus.BoundText = XLT_STATUS
    
    subAlimentaGrid Chave
End Sub

' gravação de registro
Private Sub CmdGravar_Click()
  Dim XLT_SQL As String
  Dim XLO_SOLICITACOES As Object
  Dim XLO_PEDIDOS As Object
  Dim XLV_CHAVEANT As Variant
  Dim XLS_INSERIRANT As String
  Dim XFL_CODPEDIDO As Long
  Dim XFB_PROCESSO As Boolean
  Dim XLO_RECORDSET As Object
  
  If cboCC.Text = "" Then
    MsgBox "Você deve definir o centro de custo da solicitação.", _
      vbCritical, "Centro de Custo Inválido"
    Exit Sub
  End If
  If FunObrigatorioTXT(TxtDescricao, "A Descrição da Solicitação é Obrigatória") Then Exit Sub
  If ChkProcesso.Value = 1 Then
    XFB_PROCESSO = True
    If ChkAutorizado.Value <> 1 Then
      MsgBox "Para gravação do Processo a Solicitação deve estar pré-autorizada. Autorize-a para continuar ou desmarque a opção de gravar processo.", vbCritical + vbOKOnly, "ATENÇÃO"
      Exit Sub
    End If
  Else
    XFB_PROCESSO = False
  End If
  
  If VFV_ITENS(0, 0) = Empty Then
       MsgBox "A solicitação não possui itens a serem gravados!", vbCritical, "ATENÇÃO"
       Me.MousePointer = vbDefault
       CmdGravar.Enabled = True
       Exit Sub
    End If
  
  '*******************
  
  If XGB_EMAIL Then
      
      'Início - Inclusão feita por Larissa Moura em 19/05/08
      'Verifica se o usuário informou uma justificativa para a solicitação
      If IsNull(TxtJustificativa.Text) Or (TxtJustificativa.Text = "") Then
          MsgBox "É preciso justificar a solicitação de material.", vbCritical, "ATENÇÃO"
          Exit Sub
      End If
      'Fim - Inclusão
      
      'If ChkAutorizado.Value <> ChkNaoAutorizado.Value And XGT_USUARIO <> TxtSolicitante Then
      If ChkAutorizado.Value <> ChkNaoAutorizado.Value Then
            If Not FunVerifica_Permissao_SemMsg("FrmSolicitacoes", 4) Then
                'Verificando se CR possui gestor ou diretor
                XLT_SQL = "SELECT func_tx_nome, func_tx_email FROM centroresultados " & _
                "INNER JOIN funcionarios ON funcionarios.func_cd_operador = centroresultados.func_cd_gestor " & _
                "OR funcionarios.func_cd_operador = centroresultados.func_cd_diretor " & _
                "WHERE centroresultados.cere_cd_Pcr = " & datCC.Recordset("cere_cd_pcr").Value & ""
                
                SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
                
                 'Verificando se existe gestor Vínculado ao CR ou Diretor
                If XLO_RECORDSET.EOF Then
                    MsgBox "Não existe gestor ou diretor vinculado a este CR." + Chr(13) + "Favor vincular e depois aprovar a solicitação!", vbCritical, "ATENÇÃO"
                    Me.MousePointer = vbDefault
                    XLO_RECORDSET.Close
                    Exit Sub
                End If
                
               'Verificando se o usuário ativo é gestor do CR ou Diretor
                XLT_SQL = "SELECT func_tx_nome, func_tx_email FROM centroresultados " & _
                "INNER JOIN funcionarios ON funcionarios.func_cd_operador = centroresultados.func_cd_gestor " & _
                "OR funcionarios.func_cd_operador = centroresultados.func_cd_diretor " & _
                "WHERE centroresultados.cere_cd_Pcr = " & datCC.Recordset("cere_cd_pcr").Value & " AND funcionarios. func_tx_nome = '" & XGT_USUARIO & "'"
                
                SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
                
                If XLO_RECORDSET.EOF Then
                    MsgBox "Você não é gestor ou diretor desse CR portanto não pode autorizar esta solicitação!", vbCritical, "ATENÇÃO"
                    Me.MousePointer = vbDefault
                    XLO_RECORDSET.Close
                    Exit Sub
                End If
                
                'Setando o e-mail do remetente se ele for gestor do CR
                Dim XLT_REMETENTE  As String
                XLT_REMETENTE = ""
                
                While Not XLO_RECORDSET.EOF
                   If XGT_USUARIO = XLO_RECORDSET!func_tx_nome Then
                      XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
                   End If
                   XLO_RECORDSET.MoveNext
                Wend
                
    '            'Se não for gestor do CR
    '            If XLT_REMETENTE = "" Then
    '                  MsgBox "Você não é gestor ou diretor desse CR portanto não pode autorizar esta solicitação!", vbCritical, "ATENÇÃO"
    '                  Me.MousePointer = vbDefault
    '                  XLO_RECORDSET.Close
    '                  Unload Me
    '                  Exit Sub
    '            End If
                
                XLO_RECORDSET.Close
            End If
      End If
  End If
  
  '*******************
  On Error GoTo TrataErro
  Conexao.BeginTrans
  
  'Gravação do Pedido para o Processo
  If XFB_PROCESSO Then
      'Abre o banco de Dados
      SubQOpenRecordset XLO_PEDIDOS, "SELECT * FROM Pedidos WHERE pedi_cd_Pedido = -1", Dinamico
      XLO_PEDIDOS.AddNew
      XLO_PEDIDOS!func_cd_Comprador = XFL_SOLICITANTE
      XLO_PEDIDOS!pedi_dt_Elaboracao = Format(DtpDtSolicitacao.Value, "dd/mm/yyyy")
      XLO_PEDIDOS!empr_cd_empresa = PCodEmpresa
      XLO_PEDIDOS!pedi_tx_Status = "S05"
      XLO_PEDIDOS.Update
      XFL_CODPEDIDO = XLO_PEDIDOS!pedi_cd_Pedido
      XLO_PEDIDOS.Close
  End If
  
  If XInserir = "I" Then
      'Abre o banco de Dados
      SubQOpenRecordset XLO_SOLICITACOES, "SELECT * FROM Solicitacoes WHERE soli_cd_codigo = -1", Dinamico
      XLO_SOLICITACOES.AddNew
      'Os campos que só serão gravados uma vez podem ser colocados aqui
  Else    'Alteração
      SubQOpenRecordset XLO_SOLICITACOES, "SELECT * FROM Solicitacoes WHERE soli_cd_codigo = " & XFL_CODSOLICITACAO, Dinamico
  End If
  XLO_SOLICITACOES!cere_cd_Pcr = datCC.Recordset("cere_cd_pcr").Value 'XFL_PCR
  XLO_SOLICITACOES!func_cd_Solicitante = XFL_SOLICITANTE
  XLO_SOLICITACOES!soli_dt_Solicitacao = Format(DtpDtSolicitacao.Value, "dd/mm/yyyy")
  XLO_SOLICITACOES!soli_tx_Descricao = FunNulo(TxtDescricao.Text)
  XLO_SOLICITACOES!soli_me_Justificativa = FunNulo(TxtJustificativa.Text)
  
  If ChkAutorizado.Value = 1 Then
    XLO_SOLICITACOES!func_cd_Autorizador = func_cd_operador
    XLO_SOLICITACOES!soli_dt_autorizacao = Format(TxtDtAutorizacao.Text, "dd/mm/yyyy")
  ElseIf ChkNaoAutorizado.Value = 1 Then
    XLO_SOLICITACOES!func_cd_Autorizador = func_cd_operador
    XLO_SOLICITACOES!soli_dt_Retorno = Format(TxtDtAutorizacao.Text, "dd/mm/yyyy")
    XLO_SOLICITACOES!soli_me_DescNAprov = FunNulo(TxtJustificativaNAprov.Text)
  End If
  
  If XFB_PROCESSO Then
      XLO_SOLICITACOES!soli_tx_Status = "S05"
  Else
      Call subChecaStatus
      XLO_SOLICITACOES!soli_tx_Status = CboStatus.BoundText
  End If
  
  XLO_SOLICITACOES.Update

  'Colocar esta condição se precisar setar o registro criado
  'por alguma razão. Ex.: Pegar a chave quando for auto numeração
  If XInserir = "I" Then
      XFL_CODSOLICITACAO = XLO_SOLICITACOES!soli_cd_Codigo
      Chave = XLO_SOLICITACOES!soli_cd_Codigo
'        XLO_SOLICITACOES.Update
  End If

  XLO_SOLICITACOES.Close

  'Gravar dados dos Itens
  subGravaManutencaoVetor "ItensSolicitacoes", Array("mate_cd_Reduzido", "unfo_cd_UnidadeFornecimento", "itso_nr_Quantidade", "itso_nr_QuantidadePrev", "itso_vl_Precoprev", "itso_tx_observacao", "soli_cd_Codigo"), Array("N", "T", "N", "T", "N", "T", "N"), 7, Array(6, 1, 2, 11, 12, 13), Str(Chave), VFV_ITENS, TDBGrid1, 3, Array(0, 6)  ' alteracao realizada 08/01/2009 - Lucas Santiago
  'Gravar o Status nos itens
  If ChkProcesso.Value = 1 Then
      XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = 'S05', pedi_cd_Pedido = " & CStr(XFL_CODPEDIDO) & " WHERE soli_cd_Codigo = " & Str(Chave)
  Else
      XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = '" & CboStatus.BoundText & "' WHERE soli_cd_Codigo = " & Str(Chave)
  End If
  Conexao.Execute XLT_SQL
  
  Conexao.CommitTrans
  
  XGB_RESPOSTA = True
  
  'If XGB_EMAIL Then
   '     If XGT_USUARIO = TxtSolicitante.Text Then
    '        Call subEnviarEmailSolicitacao
        'ElseIf (XGT_USUARIO <> TxtSolicitante.Text) And (ChkAutorizado.Value = 1 Or ChkNaoAutorizado.Value = 1) Then
        'Cássio 30/08/2013
     '   ElseIf ChkAutorizado.Value = 1 Or ChkNaoAutorizado.Value = 1 Then
      '      Call subEnviarEmailAprovacao
       ' End If
  'End If
  
  Unload Formulario
  
  'Chamada do Pedido para continuação do Processo
  If XFB_PROCESSO Then
    XLV_CHAVEANT = Chave
    XLS_INSERIRANT = XInserir
    Chave = XFL_CODPEDIDO
    XInserir = "A"
    
    FrmPedidos.Show 1
    
    Chave = XLV_CHAVEANT
    XInserir = XLS_INSERIRANT
  End If

 Exit Sub

TrataErro:
  Conexao.RollbackTrans
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "Erro na gravação"
End Sub

Private Sub Form_Activate()
  Set Formulario = Me
End Sub


Private Sub MskCategoria_GotFocus()
  subSelecionaMSK MskCategoria
End Sub

Private Sub MskCategoria_LostFocus()
  MskCategoria.PromptInclude = False
  If MskCategoria.Text <> "" Then
    MskCategoria.PromptInclude = True
    CboCategoria.BoundText = MskCategoria.Text
    If CboCategoria.Text = "" Then
      MsgBox "Não existe item de Categoria com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
      MskCategoria.SetFocus
    End If
  Else
    CboCategoria.Text = ""
  End If
  MskCategoria.PromptInclude = True
End Sub

Private Sub mskCC_GotFocus()
  subSelecionaMSK mskCC
End Sub

Private Sub mskCC_LostFocus()
  mskCC.PromptInclude = False
  If mskCC.Text = "" Then
    cboCC.Text = ""
  Else
    mskCC.Text = funFormataCCusto(mskCC.Text)
    mskCC.PromptInclude = True
    cboCC.BoundText = mskCC.Text
    If cboCC.Text = "" Then
        mskCC.PromptInclude = False
        mskCC.Text = ""
        mskCC.Enabled = True
        cboCC.Enabled = True
        'MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        'mskCC.SetFocus
    Else
      datCC.Recordset.Bookmark = cboCC.SelectedItem
    End If
  End If
  mskCC.PromptInclude = True
End Sub

Private Sub TDBGrid1_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
  If TDBGrid1.Columns("Situacao").CellValue(Bookmark) = "E" Then
    CellStyle.ForeColor = vbRed
  End If
End Sub

Private Sub TDBGrid1_GotFocus()
    TabSolicitacoes.Tab = 1
End Sub

Private Sub TxtPrecoPrev_KeyPress(KeyAscii As Integer)

  If KeyAscii = 46 Then KeyAscii = 44
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If

End Sub

Private Sub TxtPrecoPrev_LostFocus()
   
  If IsNumeric(TxtPrecoPrev.Text) Then
    TxtPrecoPrev.Text = Format(TxtPrecoPrev.Text, "standard")
  Else
    TxtPrecoPrev.Text = ""
  End If
  
End Sub

Private Sub TxtQuantidade_KeyPress(KeyAscii As Integer)
  If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 44 And KeyAscii <> 8 Then
      KeyAscii = 0
  End If
End Sub

Private Sub TxtQuantidade_LostFocus()
    If Not IsNumeric(TxtQuantidade.Text) Then
      TxtQuantidade.Text = ""
    End If
End Sub
