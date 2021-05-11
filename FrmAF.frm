VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmAF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Autorização de Fornecimento de Materiais"
   ClientHeight    =   6045
   ClientLeft      =   1230
   ClientTop       =   2130
   ClientWidth     =   9390
   Icon            =   "FrmAF.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6045
   ScaleWidth      =   9390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel PanAltItem 
      Height          =   3600
      Left            =   1560
      TabIndex        =   49
      Top             =   480
      Visible         =   0   'False
      Width           =   6180
      _Version        =   65536
      _ExtentX        =   10901
      _ExtentY        =   6350
      _StockProps     =   15
      Caption         =   "  Alteração de Item"
      ForeColor       =   8388608
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   2
      BevelInner      =   1
      Font3D          =   1
      Alignment       =   0
      Begin VB.TextBox txtAlteracaoDescricaoItem 
         Height          =   615
         Left            =   1440
         MaxLength       =   250
         MultiLine       =   -1  'True
         TabIndex        =   92
         Top             =   2520
         Width           =   4455
      End
      Begin VB.TextBox TxtValorUnitario 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1440
         TabIndex        =   53
         Top             =   1395
         Width           =   1710
      End
      Begin VB.TextBox TxtIPI 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1440
         TabIndex        =   52
         Top             =   1755
         Width           =   1380
      End
      Begin VB.CommandButton CmdDesisteAltItem 
         Caption         =   "&Desistir"
         Height          =   300
         Left            =   4770
         TabIndex        =   51
         Top             =   3240
         Width           =   1230
      End
      Begin VB.CommandButton CmdGravaAltItem 
         Caption         =   "&Confirmar"
         Height          =   300
         Left            =   3480
         TabIndex        =   50
         Top             =   3240
         Width           =   1230
      End
      Begin MSDataListLib.DataCombo CboFabricante 
         Bindings        =   "FrmAF.frx":000C
         Height          =   315
         Left            =   1440
         TabIndex        =   54
         Top             =   2115
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "fabr_tx_RazaoSocial"
         BoundColumn     =   "fabr_cd_Codigo"
         Text            =   ""
      End
      Begin VB.Label Label5 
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
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   195
         TabIndex        =   91
         Top             =   2520
         Width           =   1095
      End
      Begin VB.Label LblMaterial 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Material:"
         ForeColor       =   &H00800000&
         Height          =   405
         Left            =   195
         TabIndex        =   62
         Top             =   390
         Width           =   5835
      End
      Begin VB.Label LblPedido 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Pedido:"
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   195
         TabIndex        =   61
         Top             =   810
         Width           =   2070
      End
      Begin VB.Label LblUnidade 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Unidade:"
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   2340
         TabIndex        =   60
         Top             =   810
         Width           =   1395
      End
      Begin VB.Label LblQuantidade 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Quantidade:"
         ForeColor       =   &H00800000&
         Height          =   285
         Left            =   3960
         TabIndex        =   59
         Top             =   810
         Width           =   2115
      End
      Begin VB.Label LblVunitario 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Valor Unitário:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   195
         TabIndex        =   58
         Top             =   1425
         Width           =   1290
      End
      Begin VB.Label LblIPI 
         BackColor       =   &H00E0E0E0&
         Caption         =   "IPI:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   195
         TabIndex        =   57
         Top             =   1785
         Width           =   855
      End
      Begin VB.Label LblFabricante 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Fabricante:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   195
         TabIndex        =   56
         Top             =   2145
         Width           =   1095
      End
      Begin VB.Line Line1 
         BorderColor     =   &H00808080&
         BorderWidth     =   2
         X1              =   45
         X2              =   6105
         Y1              =   1245
         Y2              =   1245
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   2865
         TabIndex        =   55
         Top             =   1800
         Width           =   210
      End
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
      TabIndex        =   13
      Top             =   5565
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
      Left            =   2760
      TabIndex        =   12
      Top             =   5550
      Width           =   1365
   End
   Begin TabDlg.SSTab TabAFs 
      Height          =   5400
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   9525
      _Version        =   393216
      TabHeight       =   520
      TabCaption(0)   =   "&Autorização de Fornecimento"
      TabPicture(0)   =   "FrmAF.frx":002B
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "panAutorizacao"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "&Itens"
      TabPicture(1)   =   "FrmAF.frx":0047
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "PanItens"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "&Condições de Pagamento"
      TabPicture(2)   =   "FrmAF.frx":0063
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "PanValores"
      Tab(2).Control(1)=   "PanCondPag"
      Tab(2).ControlCount=   2
      Begin Threed.SSPanel panAutorizacao 
         Height          =   4995
         Left            =   60
         TabIndex        =   77
         Top             =   360
         Width           =   9255
         _Version        =   65536
         _ExtentX        =   16325
         _ExtentY        =   8811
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
         Begin VB.TextBox TxtObservacao 
            Height          =   1050
            Left            =   240
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   11
            Top             =   3840
            Width           =   8880
         End
         Begin VB.TextBox TxtDtEmissao 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   7875
            TabIndex        =   4
            Top             =   900
            Width           =   1230
         End
         Begin VB.TextBox TxtEmitente 
            BackColor       =   &H00E0E0E0&
            Enabled         =   0   'False
            Height          =   315
            Left            =   1410
            TabIndex        =   3
            Top             =   900
            Width           =   4830
         End
         Begin VB.TextBox TxtPrazoForn 
            Height          =   315
            Left            =   4530
            MaxLength       =   15
            TabIndex        =   9
            Top             =   3105
            Width           =   1770
         End
         Begin VB.TextBox TxtCondPag 
            Height          =   315
            Left            =   1200
            MaxLength       =   15
            TabIndex        =   8
            Top             =   3105
            Width           =   1785
         End
         Begin Threed.SSPanel PanEnderecos 
            Height          =   1560
            Left            =   60
            TabIndex        =   78
            Top             =   1320
            Width           =   9165
            _Version        =   65536
            _ExtentX        =   16166
            _ExtentY        =   2752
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
            Begin VB.TextBox TxtLocalEntrega 
               Height          =   315
               Left            =   1245
               MaxLength       =   150
               TabIndex        =   7
               Top             =   1080
               Width           =   7800
            End
            Begin VB.TextBox TxtEndFatura 
               Height          =   315
               Left            =   1245
               MaxLength       =   150
               TabIndex        =   5
               Top             =   360
               Width           =   7800
            End
            Begin VB.TextBox txtEndCobranca 
               Height          =   315
               Left            =   1245
               MaxLength       =   150
               TabIndex        =   6
               Top             =   720
               Width           =   7800
            End
            Begin VB.Label LblEndFatura 
               Caption         =   "Endereços:"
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
               Left            =   105
               TabIndex        =   82
               Top             =   120
               Width           =   1215
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               Caption         =   "Faturamento:"
               Height          =   195
               Left            =   180
               TabIndex        =   81
               Top             =   480
               Width           =   1000
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               Caption         =   "Cobrança:"
               Height          =   195
               Left            =   180
               TabIndex        =   80
               Top             =   840
               Width           =   1000
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               Caption         =   "Entrega:"
               Height          =   195
               Left            =   180
               TabIndex        =   79
               Top             =   1200
               Width           =   1000
            End
         End
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "FrmAF.frx":007F
            Height          =   315
            Left            =   1410
            TabIndex        =   1
            Top             =   120
            Width           =   7695
            _ExtentX        =   13573
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "focl_tx_RazaoSocial"
            BoundColumn     =   "focl_cd_FornCli"
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo CboCCusto 
            Bindings        =   "FrmAF.frx":009E
            Height          =   315
            Left            =   1410
            TabIndex        =   2
            Top             =   480
            Width           =   7695
            _ExtentX        =   13573
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "cere_tx_Descricao"
            BoundColumn     =   "cere_cd_PCR"
            Text            =   ""
         End
         Begin MSComCtl2.DTPicker DTPDtEntrega 
            Height          =   330
            Left            =   7800
            TabIndex        =   10
            Top             =   3060
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   582
            _Version        =   393216
            Format          =   114884609
            CurrentDate     =   37447.7370601852
         End
         Begin VB.Label LblObs 
            Caption         =   "Observações:"
            ForeColor       =   &H00800000&
            Height          =   195
            Left            =   90
            TabIndex        =   90
            Top             =   3600
            Width           =   1350
         End
         Begin VB.Label LblCCusto 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro de Custo:"
            Height          =   195
            Left            =   150
            TabIndex        =   89
            Top             =   540
            Width           =   1185
         End
         Begin VB.Label LblSelecao 
            Alignment       =   1  'Right Justify
            Caption         =   "Fornecedor:"
            ForeColor       =   &H00000080&
            Height          =   240
            Left            =   195
            TabIndex        =   88
            Top             =   180
            Width           =   1140
         End
         Begin VB.Label LblDtemissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Data de Emissão:"
            Height          =   195
            Left            =   6450
            TabIndex        =   87
            Top             =   960
            Width           =   1305
         End
         Begin VB.Label lblEmitente 
            Alignment       =   1  'Right Justify
            Caption         =   "Emitente:"
            Height          =   195
            Left            =   255
            TabIndex        =   86
            Top             =   960
            Width           =   1080
         End
         Begin VB.Label LblPrevisao 
            Alignment       =   1  'Right Justify
            Caption         =   "Previsão de Entrega:"
            Height          =   405
            Left            =   6690
            TabIndex        =   85
            Top             =   3000
            Width           =   1005
         End
         Begin VB.Label LblPrazo 
            Alignment       =   1  'Right Justify
            Caption         =   "Prazo de Fornecimento:"
            Height          =   405
            Left            =   3450
            TabIndex        =   84
            Top             =   3015
            Width           =   990
         End
         Begin VB.Label LblCondPag 
            Alignment       =   1  'Right Justify
            Caption         =   "Condição de Pagamento:"
            Height          =   420
            Left            =   150
            TabIndex        =   83
            Top             =   3000
            Width           =   975
         End
      End
      Begin Threed.SSPanel PanValores 
         Height          =   4905
         Left            =   -74910
         TabIndex        =   34
         Top             =   405
         Width           =   4020
         _Version        =   65536
         _ExtentX        =   7091
         _ExtentY        =   8652
         _StockProps     =   15
         Caption         =   "  Resumo de Valores:"
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Alignment       =   0
         Begin VB.TextBox TxtPercSeguro 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1365
            TabIndex        =   25
            Text            =   "0"
            Top             =   2400
            Width           =   555
         End
         Begin VB.OptionButton OptFOB 
            Caption         =   "FOB"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1365
            TabIndex        =   23
            Top             =   2100
            Width           =   705
         End
         Begin VB.OptionButton OptCIF 
            Caption         =   "CIF"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   705
            TabIndex        =   22
            Top             =   2100
            Value           =   -1  'True
            Width           =   675
         End
         Begin VB.TextBox TxtSubTotal 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   2130
            TabIndex        =   32
            Text            =   "0,00"
            Top             =   1365
            Width           =   1710
         End
         Begin VB.TextBox TxtTotalIPI 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   2130
            TabIndex        =   19
            Text            =   "0,00"
            Top             =   960
            Width           =   1710
         End
         Begin VB.TextBox TxtValorMercadoria 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   2130
            TabIndex        =   18
            Text            =   "0,00"
            Top             =   630
            Width           =   1710
         End
         Begin VB.TextBox TxtValDesconto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2130
            TabIndex        =   21
            Text            =   "0,00"
            Top             =   1710
            Width           =   1710
         End
         Begin VB.TextBox TxtFrete 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2130
            TabIndex        =   24
            Text            =   "0,00"
            Top             =   2055
            Width           =   1710
         End
         Begin VB.TextBox TxtSeguros 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2130
            TabIndex        =   26
            Text            =   "0,00"
            Top             =   2400
            Width           =   1710
         End
         Begin VB.TextBox TxtOutros 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   2130
            TabIndex        =   27
            Text            =   "0,00"
            Top             =   2745
            Width           =   1710
         End
         Begin VB.TextBox TxtTotal 
            Alignment       =   1  'Right Justify
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   315
            Left            =   2130
            TabIndex        =   28
            Text            =   "0,00"
            Top             =   3210
            Width           =   1710
         End
         Begin VB.TextBox TxtPercDesconto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   1365
            TabIndex        =   20
            Text            =   "0"
            Top             =   1710
            Width           =   555
         End
         Begin VB.Line Line3 
            BorderColor     =   &H00000080&
            BorderWidth     =   2
            X1              =   2145
            X2              =   3825
            Y1              =   3135
            Y2              =   3135
         End
         Begin VB.Label LblSeguros 
            Alignment       =   1  'Right Justify
            Caption         =   "Seguros:            %"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   105
            TabIndex        =   40
            Top             =   2445
            Width           =   1995
         End
         Begin VB.Label LblSubTotal 
            Alignment       =   1  'Right Justify
            Caption         =   "SUB-TOTAL:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   180
            Left            =   135
            TabIndex        =   37
            Top             =   1440
            Width           =   1875
         End
         Begin VB.Line Line2 
            BorderColor     =   &H00800000&
            BorderWidth     =   2
            X1              =   2145
            X2              =   3825
            Y1              =   1320
            Y2              =   1320
         End
         Begin VB.Label LblTotIPI 
            Alignment       =   1  'Right Justify
            Caption         =   "Total de IPI:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   135
            TabIndex        =   36
            Top             =   1035
            Width           =   1875
         End
         Begin VB.Label LblValorMercadoria 
            Alignment       =   1  'Right Justify
            Caption         =   "Valor da Mercadoria:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   135
            TabIndex        =   35
            Top             =   697
            Width           =   1875
         End
         Begin VB.Label LblDesconto 
            Alignment       =   1  'Right Justify
            Caption         =   "Desconto:            %"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   105
            TabIndex        =   38
            Top             =   1755
            Width           =   1995
         End
         Begin VB.Label LblFrete 
            Alignment       =   1  'Right Justify
            Caption         =   "Frete:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   90
            TabIndex        =   39
            Top             =   2130
            Width           =   570
         End
         Begin VB.Label LblOutros 
            Alignment       =   1  'Right Justify
            Caption         =   "Outros:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   105
            TabIndex        =   41
            Top             =   2760
            Width           =   1995
         End
         Begin VB.Label LblTotal 
            Alignment       =   1  'Right Justify
            Caption         =   "VALOR TOTAL:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   240
            Left            =   105
            TabIndex        =   42
            Top             =   3285
            Width           =   1995
         End
      End
      Begin Threed.SSPanel PanCondPag 
         Height          =   4905
         Left            =   -70860
         TabIndex        =   43
         Top             =   405
         Width           =   5160
         _Version        =   65536
         _ExtentX        =   9102
         _ExtentY        =   8652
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
         Begin VB.CommandButton CmdInsereParcela 
            Caption         =   "I&nserir"
            Height          =   330
            Left            =   1500
            TabIndex        =   29
            Top             =   3600
            Width           =   1080
         End
         Begin VB.CommandButton CmdExcluiParcela 
            Caption         =   "E&xcluir"
            Height          =   330
            Left            =   3900
            TabIndex        =   31
            Top             =   3600
            Width           =   1080
         End
         Begin VB.CommandButton CmdAlteraParcela 
            Caption         =   "A&lterar"
            Height          =   330
            Left            =   2700
            TabIndex        =   30
            Top             =   3600
            Width           =   1080
         End
         Begin TrueDBGrid70.TDBGrid GrdCPagamento 
            Height          =   3390
            Left            =   90
            TabIndex        =   44
            Top             =   90
            Width           =   4950
            _ExtentX        =   8731
            _ExtentY        =   5980
            _LayoutType     =   4
            _RowHeight      =   15
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).ValueItems(0)._DefaultItem=   0
            Columns(0).ValueItems(0).Value=   ""
            Columns(0).ValueItems(0).Value.vt=   8
            Columns(0).ValueItems(0).DisplayValue=   ""
            Columns(0).ValueItems(0).DisplayValue.vt=   8
            Columns(0).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(0).ValueItems.Count=   1
            Columns(0).Caption=   "Parcela"
            Columns(0).DataField=   ""
            Columns(0).NumberFormat=   "00"
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Vencimento"
            Columns(1).DataField=   ""
            Columns(1).NumberFormat=   "dd/mm/yy"
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Valor"
            Columns(2).DataField=   ""
            Columns(2).NumberFormat=   "Standard"
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Situacao"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "ParcelaORI"
            Columns(4).DataField=   ""
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   5
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColMove=   -1  'True
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=5"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=1349"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=1270"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=66064"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
            Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(10)=   "Column(0)._MinWidth=88"
            Splits(0)._ColumnProps(11)=   "Column(1).Width=2143"
            Splits(0)._ColumnProps(12)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(13)=   "Column(1)._WidthInPix=2064"
            Splits(0)._ColumnProps(14)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(15)=   "Column(1)._ColStyle=66065"
            Splits(0)._ColumnProps(16)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(17)=   "Column(1).FetchStyle=1"
            Splits(0)._ColumnProps(18)=   "Column(1).AllowFocus=0"
            Splits(0)._ColumnProps(19)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(20)=   "Column(2).Width=2223"
            Splits(0)._ColumnProps(21)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(22)=   "Column(2)._WidthInPix=2143"
            Splits(0)._ColumnProps(23)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=66322"
            Splits(0)._ColumnProps(25)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(26)=   "Column(2).FetchStyle=1"
            Splits(0)._ColumnProps(27)=   "Column(2).AllowFocus=0"
            Splits(0)._ColumnProps(28)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(29)=   "Column(2)._MinWidth=87777292"
            Splits(0)._ColumnProps(30)=   "Column(3).Width=2725"
            Splits(0)._ColumnProps(31)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(32)=   "Column(3)._WidthInPix=2646"
            Splits(0)._ColumnProps(33)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(34)=   "Column(3)._ColStyle=65808"
            Splits(0)._ColumnProps(35)=   "Column(3).Visible=0"
            Splits(0)._ColumnProps(36)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(37)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(38)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(39)=   "Column(4).Width=2725"
            Splits(0)._ColumnProps(40)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(41)=   "Column(4)._WidthInPix=2646"
            Splits(0)._ColumnProps(42)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(43)=   "Column(4)._ColStyle=65808"
            Splits(0)._ColumnProps(44)=   "Column(4).Visible=0"
            Splits(0)._ColumnProps(45)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(46)=   "Column(4).Order=5"
            Splits.Count    =   1
            PrintInfos(0)._StateFlags=   3
            PrintInfos(0).Name=   "piInternal 0"
            PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
            PrintInfos(0).PageHeaderHeight=   0
            PrintInfos(0).PageFooterHeight=   0
            PrintInfos.Count=   1
            AllowUpdate     =   0   'False
            DataMode        =   4
            DefColWidth     =   0
            HeadLines       =   2
            FootLines       =   1
            MultipleLines   =   0
            CellTipsWidth   =   0
            DeadAreaBackColor=   -2147483633
            RowDividerColor =   12632256
            RowSubDividerColor=   12632256
            DirectionAfterEnter=   1
            MaxRows         =   250000
            _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
            _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=0,.valignment=0,.bgcolor=&H80000005&"
            _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
            _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
            _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=192,.bold=0,.fontsize=825,.italic=0"
            _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
            _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
            _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bgcolor=&H8000000E&"
            _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
            _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
            _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=35"
            _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
            _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
            _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
            _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
            _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
            _StyleDefs(16)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
            _StyleDefs(17)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
            _StyleDefs(18)  =   "Splits(0).Style:id=43,.parent=1,.valignment=2,.wraptext=-1"
            _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=52,.parent=4"
            _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=44,.parent=2"
            _StyleDefs(21)  =   "Splits(0).FooterStyle:id=45,.parent=3"
            _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=46,.parent=5"
            _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=48,.parent=6"
            _StyleDefs(24)  =   "Splits(0).EditorStyle:id=47,.parent=7"
            _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=49,.parent=8"
            _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=50,.parent=9"
            _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=51,.parent=10"
            _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=53,.parent=11"
            _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=54,.parent=12"
            _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=43,.alignment=0,.valignment=2,.locked=0"
            _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=44,.alignment=2"
            _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=45"
            _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=47"
            _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=43,.alignment=2,.valignment=2"
            _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=44,.alignment=2"
            _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=45"
            _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=47"
            _StyleDefs(38)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(39)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44,.alignment=1"
            _StyleDefs(40)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
            _StyleDefs(41)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
            _StyleDefs(42)  =   "Splits(0).Columns(3).Style:id=16,.parent=43"
            _StyleDefs(43)  =   "Splits(0).Columns(3).HeadingStyle:id=13,.parent=44"
            _StyleDefs(44)  =   "Splits(0).Columns(3).FooterStyle:id=14,.parent=45"
            _StyleDefs(45)  =   "Splits(0).Columns(3).EditorStyle:id=15,.parent=47"
            _StyleDefs(46)  =   "Splits(0).Columns(4).Style:id=20,.parent=43"
            _StyleDefs(47)  =   "Splits(0).Columns(4).HeadingStyle:id=17,.parent=44"
            _StyleDefs(48)  =   "Splits(0).Columns(4).FooterStyle:id=18,.parent=45"
            _StyleDefs(49)  =   "Splits(0).Columns(4).EditorStyle:id=19,.parent=47"
            _StyleDefs(50)  =   "Named:id=33:Normal"
            _StyleDefs(51)  =   ":id=33,.parent=0"
            _StyleDefs(52)  =   "Named:id=34:Heading"
            _StyleDefs(53)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(54)  =   ":id=34,.wraptext=-1"
            _StyleDefs(55)  =   "Named:id=35:Footing"
            _StyleDefs(56)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(57)  =   "Named:id=36:Selected"
            _StyleDefs(58)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(59)  =   "Named:id=37:Caption"
            _StyleDefs(60)  =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(61)  =   "Named:id=38:HighlightRow"
            _StyleDefs(62)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(63)  =   "Named:id=39:EvenRow"
            _StyleDefs(64)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(65)  =   "Named:id=40:OddRow"
            _StyleDefs(66)  =   ":id=40,.parent=33"
            _StyleDefs(67)  =   "Named:id=41:RecordSelector"
            _StyleDefs(68)  =   ":id=41,.parent=34"
            _StyleDefs(69)  =   "Named:id=42:FilterBar"
            _StyleDefs(70)  =   ":id=42,.parent=33"
         End
         Begin VB.Label LblTotAF 
            Alignment       =   1  'Right Justify
            Caption         =   "Label6"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   270
            Left            =   2205
            TabIndex        =   48
            Top             =   4515
            Width           =   1785
         End
         Begin VB.Label LblTAF 
            Caption         =   "Total da AF:"
            Height          =   315
            Left            =   735
            TabIndex        =   47
            Top             =   4500
            Width           =   1410
         End
         Begin VB.Label LblTotParcelas 
            Alignment       =   1  'Right Justify
            Caption         =   "Label6"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   270
            Left            =   2205
            TabIndex        =   46
            Top             =   4170
            Width           =   1785
         End
         Begin VB.Label LblTParcelas 
            Caption         =   "Total das Parcelas:"
            Height          =   315
            Left            =   735
            TabIndex        =   45
            Top             =   4155
            Width           =   1410
         End
      End
      Begin Threed.SSPanel PanItens 
         Height          =   5055
         Left            =   -74940
         TabIndex        =   33
         Top             =   360
         Width           =   9270
         _Version        =   65536
         _ExtentX        =   16351
         _ExtentY        =   8916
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
         Alignment       =   0
         Begin VB.CommandButton CmdAlterarItem 
            Caption         =   "&Alterar"
            Height          =   300
            Left            =   6630
            TabIndex        =   16
            Top             =   4560
            Width           =   1230
         End
         Begin VB.CommandButton CmdExcluirItem 
            Caption         =   "&Excluir"
            Height          =   300
            Left            =   7920
            TabIndex        =   17
            Top             =   4560
            Width           =   1230
         End
         Begin VB.CommandButton CmdInserirItem 
            Caption         =   "&Inserir"
            Height          =   300
            Left            =   5355
            TabIndex        =   15
            Top             =   4560
            Width           =   1230
         End
         Begin TrueDBGrid70.TDBGrid GrdItens 
            Height          =   4350
            Left            =   45
            TabIndex        =   14
            Top             =   90
            Width           =   9180
            _ExtentX        =   16193
            _ExtentY        =   7673
            _LayoutType     =   4
            _RowHeight      =   35
            _WasPersistedAsPixels=   0
            Columns(0)._VlistStyle=   0
            Columns(0)._MaxComboItems=   5
            Columns(0).Caption=   "Material"
            Columns(0).DataField=   ""
            Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(1)._VlistStyle=   0
            Columns(1)._MaxComboItems=   5
            Columns(1).Caption=   "Solicitação"
            Columns(1).DataField=   ""
            Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(2)._VlistStyle=   0
            Columns(2)._MaxComboItems=   5
            Columns(2).Caption=   "Centro de Custo"
            Columns(2).DataField=   ""
            Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(3)._VlistStyle=   0
            Columns(3)._MaxComboItems=   5
            Columns(3).Caption=   "Pedido"
            Columns(3).DataField=   ""
            Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(4)._VlistStyle=   0
            Columns(4)._MaxComboItems=   5
            Columns(4).Caption=   "Un."
            Columns(4).DataField=   ""
            Columns(4).NumberFormat=   "General Number"
            Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(5)._VlistStyle=   80
            Columns(5)._MaxComboItems=   5
            Columns(5).ValueItems(0)._DefaultItem=   0
            Columns(5).ValueItems(0).Value=   "S"
            Columns(5).ValueItems(0).Value.vt=   8
            Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
            Columns(5).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
            Columns(5).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
            Columns(5).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
            Columns(5).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
            Columns(5).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
            Columns(5).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
            Columns(5).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
            Columns(5).ValueItems(0).DisplayValue.vt=   9
            Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
            Columns(5).ValueItems(1)._DefaultItem=   0
            Columns(5).ValueItems(1).Value=   "N"
            Columns(5).ValueItems(1).Value.vt=   8
            Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
            Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
            Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
            Columns(5).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
            Columns(5).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
            Columns(5).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
            Columns(5).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
            Columns(5).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
            Columns(5).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
            Columns(5).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
            Columns(5).ValueItems(1).DisplayValue.vt=   9
            Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
            Columns(5).ValueItems.Count=   2
            Columns(5).Caption=   "Qtd."
            Columns(5).DataField=   ""
            Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(6)._VlistStyle=   0
            Columns(6)._MaxComboItems=   5
            Columns(6).Caption=   "Valor"
            Columns(6).DataField=   ""
            Columns(6).NumberFormat=   "Standard"
            Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(7)._VlistStyle=   0
            Columns(7)._MaxComboItems=   5
            Columns(7).Caption=   "IPI"
            Columns(7).DataField=   ""
            Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(8)._VlistStyle=   0
            Columns(8)._MaxComboItems=   5
            Columns(8).Caption=   "Fabricante"
            Columns(8).DataField=   ""
            Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(9)._VlistStyle=   0
            Columns(9)._MaxComboItems=   5
            Columns(9).Caption=   "Situacao"
            Columns(9).DataField=   ""
            Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(10)._VlistStyle=   0
            Columns(10)._MaxComboItems=   5
            Columns(10).Caption=   "CodReduzido"
            Columns(10).DataField=   ""
            Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(11)._VlistStyle=   0
            Columns(11)._MaxComboItems=   5
            Columns(11).Caption=   "CodFabricante"
            Columns(11).DataField=   ""
            Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns(12)._VlistStyle=   0
            Columns(12)._MaxComboItems=   5
            Columns(12).Caption=   "DescricaoItem"
            Columns(12).DataField=   ""
            Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
            Columns.Count   =   13
            Splits(0)._UserFlags=   0
            Splits(0).ExtendRightColumn=   -1  'True
            Splits(0).Locked=   -1  'True
            Splits(0).MarqueeStyle=   3
            Splits(0).RecordSelectorWidth=   503
            Splits(0).AllowColSelect=   0   'False
            Splits(0).DividerColor=   12632256
            Splits(0).SpringMode=   0   'False
            Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
            Splits(0)._ColumnProps(0)=   "Columns.Count=13"
            Splits(0)._ColumnProps(1)=   "Column(0).Width=5609"
            Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
            Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=5530"
            Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
            Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
            Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
            Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
            Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
            Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
            Splits(0)._ColumnProps(10)=   "Column(1).Width=1958"
            Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
            Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1879"
            Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
            Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
            Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
            Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
            Splits(0)._ColumnProps(17)=   "Column(2).Width=2725"
            Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
            Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=2646"
            Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
            Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=66064"
            Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
            Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
            Splits(0)._ColumnProps(24)=   "Column(3).Width=1931"
            Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
            Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=1852"
            Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
            Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=66066"
            Splits(0)._ColumnProps(29)=   "Column(3).WrapText=1"
            Splits(0)._ColumnProps(30)=   "Column(3).FetchStyle=1"
            Splits(0)._ColumnProps(31)=   "Column(3).Order=4"
            Splits(0)._ColumnProps(32)=   "Column(4).Width=1005"
            Splits(0)._ColumnProps(33)=   "Column(4).DividerColor=0"
            Splits(0)._ColumnProps(34)=   "Column(4)._WidthInPix=926"
            Splits(0)._ColumnProps(35)=   "Column(4)._EditAlways=0"
            Splits(0)._ColumnProps(36)=   "Column(4)._ColStyle=66065"
            Splits(0)._ColumnProps(37)=   "Column(4).WrapText=1"
            Splits(0)._ColumnProps(38)=   "Column(4).FetchStyle=1"
            Splits(0)._ColumnProps(39)=   "Column(4).Order=5"
            Splits(0)._ColumnProps(40)=   "Column(5).Width=1455"
            Splits(0)._ColumnProps(41)=   "Column(5).DividerColor=0"
            Splits(0)._ColumnProps(42)=   "Column(5)._WidthInPix=1376"
            Splits(0)._ColumnProps(43)=   "Column(5)._EditAlways=0"
            Splits(0)._ColumnProps(44)=   "Column(5).AllowSizing=0"
            Splits(0)._ColumnProps(45)=   "Column(5)._ColStyle=74258"
            Splits(0)._ColumnProps(46)=   "Column(5).WrapText=1"
            Splits(0)._ColumnProps(47)=   "Column(5).FetchStyle=1"
            Splits(0)._ColumnProps(48)=   "Column(5).AllowFocus=0"
            Splits(0)._ColumnProps(49)=   "Column(5).Order=6"
            Splits(0)._ColumnProps(50)=   "Column(6).Width=1852"
            Splits(0)._ColumnProps(51)=   "Column(6).DividerColor=0"
            Splits(0)._ColumnProps(52)=   "Column(6)._WidthInPix=1773"
            Splits(0)._ColumnProps(53)=   "Column(6)._EditAlways=0"
            Splits(0)._ColumnProps(54)=   "Column(6)._ColStyle=66066"
            Splits(0)._ColumnProps(55)=   "Column(6).WrapText=1"
            Splits(0)._ColumnProps(56)=   "Column(6).FetchStyle=1"
            Splits(0)._ColumnProps(57)=   "Column(6).Order=7"
            Splits(0)._ColumnProps(58)=   "Column(7).Width=1296"
            Splits(0)._ColumnProps(59)=   "Column(7).DividerColor=0"
            Splits(0)._ColumnProps(60)=   "Column(7)._WidthInPix=1217"
            Splits(0)._ColumnProps(61)=   "Column(7)._EditAlways=0"
            Splits(0)._ColumnProps(62)=   "Column(7)._ColStyle=66066"
            Splits(0)._ColumnProps(63)=   "Column(7).WrapText=1"
            Splits(0)._ColumnProps(64)=   "Column(7).FetchStyle=1"
            Splits(0)._ColumnProps(65)=   "Column(7).Order=8"
            Splits(0)._ColumnProps(66)=   "Column(8).Width=3307"
            Splits(0)._ColumnProps(67)=   "Column(8).DividerColor=0"
            Splits(0)._ColumnProps(68)=   "Column(8)._WidthInPix=3228"
            Splits(0)._ColumnProps(69)=   "Column(8)._EditAlways=0"
            Splits(0)._ColumnProps(70)=   "Column(8)._ColStyle=66064"
            Splits(0)._ColumnProps(71)=   "Column(8).WrapText=1"
            Splits(0)._ColumnProps(72)=   "Column(8).FetchStyle=1"
            Splits(0)._ColumnProps(73)=   "Column(8).Order=9"
            Splits(0)._ColumnProps(74)=   "Column(9).Width=318"
            Splits(0)._ColumnProps(75)=   "Column(9).DividerColor=0"
            Splits(0)._ColumnProps(76)=   "Column(9)._WidthInPix=238"
            Splits(0)._ColumnProps(77)=   "Column(9)._EditAlways=0"
            Splits(0)._ColumnProps(78)=   "Column(9)._ColStyle=66064"
            Splits(0)._ColumnProps(79)=   "Column(9).Visible=0"
            Splits(0)._ColumnProps(80)=   "Column(9).WrapText=1"
            Splits(0)._ColumnProps(81)=   "Column(9).Order=10"
            Splits(0)._ColumnProps(82)=   "Column(10).Width=2725"
            Splits(0)._ColumnProps(83)=   "Column(10).DividerColor=0"
            Splits(0)._ColumnProps(84)=   "Column(10)._WidthInPix=2646"
            Splits(0)._ColumnProps(85)=   "Column(10)._EditAlways=0"
            Splits(0)._ColumnProps(86)=   "Column(10)._ColStyle=66064"
            Splits(0)._ColumnProps(87)=   "Column(10).Visible=0"
            Splits(0)._ColumnProps(88)=   "Column(10).WrapText=1"
            Splits(0)._ColumnProps(89)=   "Column(10).Order=11"
            Splits(0)._ColumnProps(90)=   "Column(11).Width=2725"
            Splits(0)._ColumnProps(91)=   "Column(11).DividerColor=0"
            Splits(0)._ColumnProps(92)=   "Column(11)._WidthInPix=2646"
            Splits(0)._ColumnProps(93)=   "Column(11)._EditAlways=0"
            Splits(0)._ColumnProps(94)=   "Column(11)._ColStyle=66064"
            Splits(0)._ColumnProps(95)=   "Column(11).Visible=0"
            Splits(0)._ColumnProps(96)=   "Column(11).WrapText=1"
            Splits(0)._ColumnProps(97)=   "Column(11).Order=12"
            Splits(0)._ColumnProps(98)=   "Column(12).Width=2725"
            Splits(0)._ColumnProps(99)=   "Column(12).DividerColor=0"
            Splits(0)._ColumnProps(100)=   "Column(12)._WidthInPix=2646"
            Splits(0)._ColumnProps(101)=   "Column(12)._EditAlways=0"
            Splits(0)._ColumnProps(102)=   "Column(12)._ColStyle=66064"
            Splits(0)._ColumnProps(103)=   "Column(12).Visible=0"
            Splits(0)._ColumnProps(104)=   "Column(12).WrapText=1"
            Splits(0)._ColumnProps(105)=   "Column(12).Order=13"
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
            DeadAreaBackColor=   -2147483633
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
            _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.alignment=2,.bold=0,.fontsize=825"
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
            _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=82,.parent=43"
            _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=79,.parent=44"
            _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=80,.parent=45"
            _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=81,.parent=47"
            _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=78,.parent=43"
            _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=75,.parent=44"
            _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=76,.parent=45"
            _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=77,.parent=47"
            _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=62,.parent=43,.alignment=1"
            _StyleDefs(50)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=44"
            _StyleDefs(51)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=45"
            _StyleDefs(52)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=47"
            _StyleDefs(53)  =   "Splits(0).Columns(4).Style:id=16,.parent=43,.alignment=2"
            _StyleDefs(54)  =   "Splits(0).Columns(4).HeadingStyle:id=13,.parent=44"
            _StyleDefs(55)  =   "Splits(0).Columns(4).FooterStyle:id=14,.parent=45"
            _StyleDefs(56)  =   "Splits(0).Columns(4).EditorStyle:id=15,.parent=47"
            _StyleDefs(57)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=1,.valignment=2"
            _StyleDefs(58)  =   ":id=70,.wraptext=-1,.locked=-1"
            _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
            _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
            _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
            _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=28,.parent=43,.alignment=1"
            _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
            _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45,.alignment=0"
            _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47,.alignment=1"
            _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=58,.parent=43,.alignment=1"
            _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=55,.parent=44"
            _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=56,.parent=45"
            _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=57,.parent=47"
            _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=32,.parent=43"
            _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=29,.parent=44"
            _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=30,.parent=45"
            _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=31,.parent=47"
            _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=24,.parent=43"
            _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=21,.parent=44"
            _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=22,.parent=45"
            _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=23,.parent=47"
            _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=20,.parent=43"
            _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=17,.parent=44"
            _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=18,.parent=45"
            _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=19,.parent=47"
            _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=74,.parent=43"
            _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=71,.parent=44"
            _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=72,.parent=45"
            _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=73,.parent=47"
            _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=86,.parent=43"
            _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=44"
            _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=45"
            _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=47"
            _StyleDefs(90)  =   "Named:id=33:Normal"
            _StyleDefs(91)  =   ":id=33,.parent=0"
            _StyleDefs(92)  =   "Named:id=34:Heading"
            _StyleDefs(93)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(94)  =   ":id=34,.wraptext=-1"
            _StyleDefs(95)  =   "Named:id=35:Footing"
            _StyleDefs(96)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
            _StyleDefs(97)  =   "Named:id=36:Selected"
            _StyleDefs(98)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
            _StyleDefs(99)  =   "Named:id=37:Caption"
            _StyleDefs(100) =   ":id=37,.parent=34,.alignment=2"
            _StyleDefs(101) =   "Named:id=38:HighlightRow"
            _StyleDefs(102) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
            _StyleDefs(103) =   "Named:id=39:EvenRow"
            _StyleDefs(104) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
            _StyleDefs(105) =   "Named:id=40:OddRow"
            _StyleDefs(106) =   ":id=40,.parent=33"
            _StyleDefs(107) =   "Named:id=41:RecordSelector"
            _StyleDefs(108) =   ":id=41,.parent=34"
            _StyleDefs(109) =   "Named:id=42:FilterBar"
            _StyleDefs(110) =   ":id=42,.parent=33"
         End
      End
   End
   Begin MSAdodcLib.Adodc DatFabricantes 
      Height          =   375
      Left            =   60
      Top             =   5880
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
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
      Caption         =   "DatFabricantes"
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
   Begin MSAdodcLib.Adodc DatCboFornecedor 
      Height          =   330
      Left            =   60
      Top             =   5520
      Visible         =   0   'False
      Width           =   2670
      _ExtentX        =   4710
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
      Caption         =   "DatCboFornecedor"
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
   Begin MSAdodcLib.Adodc DatCboCCusto 
      Height          =   330
      Left            =   60
      Top             =   6660
      Visible         =   0   'False
      Width           =   2370
      _ExtentX        =   4180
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
      Caption         =   "DatCboCCusto"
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
   Begin MSAdodcLib.Adodc DatCboFabricante 
      Height          =   330
      Left            =   60
      Top             =   6300
      Visible         =   0   'False
      Width           =   2370
      _ExtentX        =   4180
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
      Caption         =   "DatCboFabricante"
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
   Begin Threed.SSPanel panParcela 
      Height          =   1365
      Left            =   0
      TabIndex        =   63
      Top             =   0
      Visible         =   0   'False
      Width           =   4965
      _Version        =   65536
      _ExtentX        =   8758
      _ExtentY        =   2408
      _StockProps     =   15
      Caption         =   "  Parcela: "
      ForeColor       =   16711680
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdConfirmaParcela 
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
         Left            =   2460
         TabIndex        =   66
         Top             =   870
         Width           =   1140
      End
      Begin VB.CommandButton CmdSairParcela 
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
         Left            =   3705
         TabIndex        =   65
         Top             =   870
         Width           =   1140
      End
      Begin VB.TextBox TxtValorParcela 
         Height          =   315
         Left            =   3420
         TabIndex        =   64
         Top             =   390
         Width           =   1425
      End
      Begin MSComCtl2.DTPicker DtpDtVencimento 
         Height          =   330
         Left            =   1230
         TabIndex        =   67
         Top             =   375
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         Format          =   114884609
         CurrentDate     =   37391.7370601852
      End
      Begin VB.Label LblVlDesc 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Valor:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   2205
         TabIndex        =   70
         Top             =   420
         Width           =   1125
      End
      Begin VB.Label LblVencimento3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   75
         TabIndex        =   69
         Top             =   405
         Width           =   1125
      End
      Begin VB.Label LblParcela 
         BackColor       =   &H00E0E0E0&
         Caption         =   "01"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   270
         Left            =   900
         TabIndex        =   68
         Top             =   60
         Width           =   450
      End
   End
   Begin Threed.SSPanel PanSolicitacoes 
      Height          =   4545
      Left            =   120
      TabIndex        =   71
      Top             =   600
      Visible         =   0   'False
      Width           =   9240
      _Version        =   65536
      _ExtentX        =   16298
      _ExtentY        =   8017
      _StockProps     =   15
      Caption         =   " Selecione os itens a serem incluídos na AF:"
      ForeColor       =   8388608
      BackColor       =   14737632
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BorderWidth     =   1
      BevelInner      =   1
      Alignment       =   0
      Begin VB.CommandButton CmdInserirPendentes 
         Caption         =   "&Inserir"
         Height          =   300
         Left            =   6840
         TabIndex        =   75
         Top             =   4035
         Width           =   1110
      End
      Begin VB.CommandButton CmdDesistirPendentes 
         Caption         =   "&Desistir"
         Height          =   300
         Left            =   7995
         TabIndex        =   74
         Top             =   4035
         Width           =   1110
      End
      Begin VB.CommandButton CmdDesmarcar 
         Caption         =   "&Desmarcar Todos"
         Height          =   300
         Left            =   5280
         TabIndex        =   73
         Top             =   4035
         Width           =   1530
      End
      Begin VB.CommandButton CmdMarcar 
         Caption         =   "&Marcar Todos"
         Height          =   300
         Left            =   3720
         TabIndex        =   72
         Top             =   4035
         Width           =   1530
      End
      Begin TrueDBGrid70.TDBGrid GrdPendentes 
         Height          =   3675
         Left            =   135
         TabIndex        =   76
         Top             =   300
         Width           =   8985
         _ExtentX        =   15849
         _ExtentY        =   6482
         _LayoutType     =   4
         _RowHeight      =   34
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).Caption=   "Material"
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).Caption=   "Solicitação"
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).Caption=   "Centro de Custo"
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).Caption=   "Pedido"
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).Caption=   "Un."
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "General Number"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   80
         Columns(5)._MaxComboItems=   5
         Columns(5).ValueItems(0)._DefaultItem=   0
         Columns(5).ValueItems(0).Value=   "S"
         Columns(5).ValueItems(0).Value.vt=   8
         Columns(5).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(5).ValueItems(0).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
         Columns(5).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
         Columns(5).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
         Columns(5).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
         Columns(5).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
         Columns(5).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
         Columns(5).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
         Columns(5).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
         Columns(5).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
         Columns(5).ValueItems(0).DisplayValue.vt=   9
         Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems(1)._DefaultItem=   0
         Columns(5).ValueItems(1).Value=   "N"
         Columns(5).ValueItems(1).Value.vt=   8
         Columns(5).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(5).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
         Columns(5).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
         Columns(5).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
         Columns(5).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
         Columns(5).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
         Columns(5).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
         Columns(5).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
         Columns(5).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
         Columns(5).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
         Columns(5).ValueItems(1).DisplayValue.vt=   9
         Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(5).ValueItems.Count=   2
         Columns(5).Caption=   "Qtd."
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).Caption=   "Valor"
         Columns(6).DataField=   ""
         Columns(6).NumberFormat=   "Standard"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   80
         Columns(7)._MaxComboItems=   5
         Columns(7).ValueItems(0)._DefaultItem=   0
         Columns(7).ValueItems(0).Value=   "S"
         Columns(7).ValueItems(0).Value.vt=   8
         Columns(7).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(7).ValueItems(0).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
         Columns(7).ValueItems(0).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
         Columns(7).ValueItems(0).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
         Columns(7).ValueItems(0).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
         Columns(7).ValueItems(0).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
         Columns(7).ValueItems(0).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
         Columns(7).ValueItems(0).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
         Columns(7).ValueItems(0).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
         Columns(7).ValueItems(0).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
         Columns(7).ValueItems(0).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
         Columns(7).ValueItems(0).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
         Columns(7).ValueItems(0).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
         Columns(7).ValueItems(0).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
         Columns(7).ValueItems(0).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
         Columns(7).ValueItems(0).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
         Columns(7).ValueItems(0).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
         Columns(7).ValueItems(0).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
         Columns(7).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
         Columns(7).ValueItems(0).DisplayValue(18)=   "//////////////////////////////8A"
         Columns(7).ValueItems(0).DisplayValue.vt=   9
         Columns(7).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
         Columns(7).ValueItems(1)._DefaultItem=   0
         Columns(7).ValueItems(1).Value=   "N"
         Columns(7).ValueItems(1).Value.vt=   8
         Columns(7).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(7).ValueItems(1).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
         Columns(7).ValueItems(1).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
         Columns(7).ValueItems(1).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
         Columns(7).ValueItems(1).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
         Columns(7).ValueItems(1).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
         Columns(7).ValueItems(1).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
         Columns(7).ValueItems(1).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
         Columns(7).ValueItems(1).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
         Columns(7).ValueItems(1).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
         Columns(7).ValueItems(1).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
         Columns(7).ValueItems(1).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
         Columns(7).ValueItems(1).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
         Columns(7).ValueItems(1).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
         Columns(7).ValueItems(1).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
         Columns(7).ValueItems(1).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
         Columns(7).ValueItems(1).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
         Columns(7).ValueItems(1).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
         Columns(7).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
         Columns(7).ValueItems(1).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
         Columns(7).ValueItems(1).DisplayValue.vt=   9
         Columns(7).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
         Columns(7).ValueItems(2)._DefaultItem=   0
         Columns(7).ValueItems(2).Value=   ""
         Columns(7).ValueItems(2).Value.vt=   8
         Columns(7).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
         Columns(7).ValueItems(2).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
         Columns(7).ValueItems(2).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
         Columns(7).ValueItems(2).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
         Columns(7).ValueItems(2).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
         Columns(7).ValueItems(2).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
         Columns(7).ValueItems(2).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
         Columns(7).ValueItems(2).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
         Columns(7).ValueItems(2).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
         Columns(7).ValueItems(2).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
         Columns(7).ValueItems(2).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
         Columns(7).ValueItems(2).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
         Columns(7).ValueItems(2).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
         Columns(7).ValueItems(2).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
         Columns(7).ValueItems(2).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
         Columns(7).ValueItems(2).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
         Columns(7).ValueItems(2).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
         Columns(7).ValueItems(2).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
         Columns(7).ValueItems(2).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
         Columns(7).ValueItems(2).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
         Columns(7).ValueItems(2).DisplayValue.vt=   9
         Columns(7).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
         Columns(7).ValueItems.Count=   3
         Columns(7).Caption=   "Incluir ?"
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).Caption=   "CodReduzido"
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).Caption=   "IPI"
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).Caption=   "CodFabricante"
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).Caption=   "Fabricante"
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(12)._VlistStyle=   0
         Columns(12)._MaxComboItems=   5
         Columns(12).Caption=   "DescricaoItem"
         Columns(12).DataField=   ""
         Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   13
         Splits(0)._UserFlags=   0
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).Locked=   -1  'True
         Splits(0).MarqueeStyle=   3
         Splits(0).RecordSelectorWidth=   503
         Splits(0).AllowColSelect=   0   'False
         Splits(0).DividerColor=   12632256
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=13"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=4577"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4498"
         Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
         Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
         Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
         Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
         Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
         Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(10)=   "Column(1).Width=1879"
         Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1799"
         Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
         Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66064"
         Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
         Splits(0)._ColumnProps(16)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(17)=   "Column(2).Width=1746"
         Splits(0)._ColumnProps(18)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(2)._WidthInPix=1667"
         Splits(0)._ColumnProps(20)=   "Column(2)._EditAlways=0"
         Splits(0)._ColumnProps(21)=   "Column(2)._ColStyle=66064"
         Splits(0)._ColumnProps(22)=   "Column(2).WrapText=1"
         Splits(0)._ColumnProps(23)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(24)=   "Column(3).Width=1402"
         Splits(0)._ColumnProps(25)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(26)=   "Column(3)._WidthInPix=1323"
         Splits(0)._ColumnProps(27)=   "Column(3)._EditAlways=0"
         Splits(0)._ColumnProps(28)=   "Column(3)._ColStyle=66065"
         Splits(0)._ColumnProps(29)=   "Column(3).WrapText=1"
         Splits(0)._ColumnProps(30)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(31)=   "Column(4).Width=979"
         Splits(0)._ColumnProps(32)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(33)=   "Column(4)._WidthInPix=900"
         Splits(0)._ColumnProps(34)=   "Column(4)._EditAlways=0"
         Splits(0)._ColumnProps(35)=   "Column(4)._ColStyle=66065"
         Splits(0)._ColumnProps(36)=   "Column(4).WrapText=1"
         Splits(0)._ColumnProps(37)=   "Column(4).FetchStyle=1"
         Splits(0)._ColumnProps(38)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(39)=   "Column(5).Width=1429"
         Splits(0)._ColumnProps(40)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(41)=   "Column(5)._WidthInPix=1349"
         Splits(0)._ColumnProps(42)=   "Column(5)._EditAlways=0"
         Splits(0)._ColumnProps(43)=   "Column(5).AllowSizing=0"
         Splits(0)._ColumnProps(44)=   "Column(5)._ColStyle=74258"
         Splits(0)._ColumnProps(45)=   "Column(5).WrapText=1"
         Splits(0)._ColumnProps(46)=   "Column(5).FetchStyle=1"
         Splits(0)._ColumnProps(47)=   "Column(5).AllowFocus=0"
         Splits(0)._ColumnProps(48)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(49)=   "Column(6).Width=1667"
         Splits(0)._ColumnProps(50)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(51)=   "Column(6)._WidthInPix=1588"
         Splits(0)._ColumnProps(52)=   "Column(6)._EditAlways=0"
         Splits(0)._ColumnProps(53)=   "Column(6)._ColStyle=66066"
         Splits(0)._ColumnProps(54)=   "Column(6).WrapText=1"
         Splits(0)._ColumnProps(55)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(56)=   "Column(7).Width=1111"
         Splits(0)._ColumnProps(57)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(58)=   "Column(7)._WidthInPix=1032"
         Splits(0)._ColumnProps(59)=   "Column(7)._EditAlways=0"
         Splits(0)._ColumnProps(60)=   "Column(7)._ColStyle=66065"
         Splits(0)._ColumnProps(61)=   "Column(7).WrapText=1"
         Splits(0)._ColumnProps(62)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(63)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(64)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(65)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(66)=   "Column(8)._EditAlways=0"
         Splits(0)._ColumnProps(67)=   "Column(8)._ColStyle=66064"
         Splits(0)._ColumnProps(68)=   "Column(8).Visible=0"
         Splits(0)._ColumnProps(69)=   "Column(8).WrapText=1"
         Splits(0)._ColumnProps(70)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(71)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(72)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(73)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(74)=   "Column(9)._EditAlways=0"
         Splits(0)._ColumnProps(75)=   "Column(9)._ColStyle=66064"
         Splits(0)._ColumnProps(76)=   "Column(9).Visible=0"
         Splits(0)._ColumnProps(77)=   "Column(9).WrapText=1"
         Splits(0)._ColumnProps(78)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(79)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(80)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(81)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(82)=   "Column(10)._EditAlways=0"
         Splits(0)._ColumnProps(83)=   "Column(10)._ColStyle=66064"
         Splits(0)._ColumnProps(84)=   "Column(10).Visible=0"
         Splits(0)._ColumnProps(85)=   "Column(10).WrapText=1"
         Splits(0)._ColumnProps(86)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(87)=   "Column(10)._MinWidth=76753120"
         Splits(0)._ColumnProps(88)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(89)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(90)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(91)=   "Column(11)._EditAlways=0"
         Splits(0)._ColumnProps(92)=   "Column(11)._ColStyle=66064"
         Splits(0)._ColumnProps(93)=   "Column(11).Visible=0"
         Splits(0)._ColumnProps(94)=   "Column(11).WrapText=1"
         Splits(0)._ColumnProps(95)=   "Column(11).Order=12"
         Splits(0)._ColumnProps(96)=   "Column(12).Width=2725"
         Splits(0)._ColumnProps(97)=   "Column(12).DividerColor=0"
         Splits(0)._ColumnProps(98)=   "Column(12)._WidthInPix=2646"
         Splits(0)._ColumnProps(99)=   "Column(12)._EditAlways=0"
         Splits(0)._ColumnProps(100)=   "Column(12)._ColStyle=66064"
         Splits(0)._ColumnProps(101)=   "Column(12).WrapText=1"
         Splits(0)._ColumnProps(102)=   "Column(12).Order=13"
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
         _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=74,.parent=43"
         _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=71,.parent=44"
         _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=72,.parent=45"
         _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=73,.parent=47"
         _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=32,.parent=43"
         _StyleDefs(46)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=44"
         _StyleDefs(47)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=45"
         _StyleDefs(48)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=47"
         _StyleDefs(49)  =   "Splits(0).Columns(3).Style:id=24,.parent=43,.alignment=2"
         _StyleDefs(50)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=44"
         _StyleDefs(51)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=45"
         _StyleDefs(52)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=47"
         _StyleDefs(53)  =   "Splits(0).Columns(4).Style:id=16,.parent=43,.alignment=2"
         _StyleDefs(54)  =   "Splits(0).Columns(4).HeadingStyle:id=13,.parent=44"
         _StyleDefs(55)  =   "Splits(0).Columns(4).FooterStyle:id=14,.parent=45"
         _StyleDefs(56)  =   "Splits(0).Columns(4).EditorStyle:id=15,.parent=47"
         _StyleDefs(57)  =   "Splits(0).Columns(5).Style:id=70,.parent=43,.alignment=1,.valignment=2"
         _StyleDefs(58)  =   ":id=70,.wraptext=-1,.locked=-1"
         _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=44,.alignment=2"
         _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=45"
         _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=47"
         _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=28,.parent=43,.alignment=1"
         _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=25,.parent=44"
         _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=26,.parent=45"
         _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=27,.parent=47"
         _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=62,.parent=43,.alignment=2"
         _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=59,.parent=44"
         _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=60,.parent=45"
         _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=61,.parent=47"
         _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=20,.parent=43"
         _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=17,.parent=44"
         _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=18,.parent=45"
         _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=19,.parent=47"
         _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=58,.parent=43"
         _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=44"
         _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=45"
         _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=47"
         _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=78,.parent=43"
         _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=44"
         _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=45"
         _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=47"
         _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=82,.parent=43"
         _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=44"
         _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=45"
         _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=47"
         _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=86,.parent=43"
         _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=44"
         _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=45"
         _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=47"
         _StyleDefs(90)  =   "Named:id=33:Normal"
         _StyleDefs(91)  =   ":id=33,.parent=0"
         _StyleDefs(92)  =   "Named:id=34:Heading"
         _StyleDefs(93)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(94)  =   ":id=34,.wraptext=-1"
         _StyleDefs(95)  =   "Named:id=35:Footing"
         _StyleDefs(96)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(97)  =   "Named:id=36:Selected"
         _StyleDefs(98)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(99)  =   "Named:id=37:Caption"
         _StyleDefs(100) =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(101) =   "Named:id=38:HighlightRow"
         _StyleDefs(102) =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(103) =   "Named:id=39:EvenRow"
         _StyleDefs(104) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(105) =   "Named:id=40:OddRow"
         _StyleDefs(106) =   ":id=40,.parent=33"
         _StyleDefs(107) =   "Named:id=41:RecordSelector"
         _StyleDefs(108) =   ":id=41,.parent=34"
         _StyleDefs(109) =   "Named:id=42:FilterBar"
         _StyleDefs(110) =   ":id=42,.parent=33"
      End
   End
End
Attribute VB_Name = "FrmAF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim VFV_ITENS As New XArray             'Vetor do grid de itens de um Pedido
Dim VFV_PENDENTES As New XArray         'Vetor do grid de Pendentes para inserção nos itens de um Pedido
Dim VFV_CPAGAMENTO As New XArray        'Vetor do grid de Condições de Pagamento
Dim VFV_COTACOES As New XArray          'Vetor do grid de Cotações de um Fornecedores
Dim XFL_EMITENTE As Long                'codigo do Emitente para alteração
Dim XFT_STATUS As String                'Status do Pedido - deverá ser avaliado para gravação do status da solicitação
Dim XFS_VALORANT As Single              'Valor anterior da parcela para calculo do total
Dim XFB_CALCULA As Boolean              'Controla o calculo do percentual e valor do desconto

Sub subEnviarEmailMudancaStatus()
  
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
  Dim XLT_MENSAGEM As String
  
  Me.MousePointer = vbHourglass
 
  'Pegando E-mail do Remetente
  XLT_SQL = "SELECT  func_tx_Email, func_tx_nome FROM Funcionarios WHERE func_tx_nome LIKE '" & XGT_USUARIO & "'"
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  If XLO_RECORDSET.EOF Then
      MsgBox "Seu e-mail não está cadastrado.O e-mail não pôde ser enviado. " + Chr(13) + "Favor cadastrar e depois gravar os vencedores novamente!", vbCritical, "ATENÇÃO"
      Me.MousePointer = vbDefault
      XLO_RECORDSET.Close
      Exit Sub
  Else
     XLT_REMETENTE = XLO_RECORDSET!func_tx_Email
  End If
  
  XLO_RECORDSET.Close
  
  'Pegando as solicitações que fazem parte do recebimento
  Dim XLT_SOLICITACAO As String
  
  XLT_SOLICITACAO = ""
  
  SubQOpenRecordset XLO_RECORDSET, "SELECT soli_cd_codigo " & _
        " FROM Solicitacoes WHERE soli_cd_codigo IN (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensAF WHERE aufo_cd_Codigo = " & CStr(Chave) & ")", Estatico
  
  While Not XLO_RECORDSET.EOF
     XLT_SOLICITACAO = XLT_SOLICITACAO + CStr(XLO_RECORDSET!soli_cd_Codigo) + ","
     XLO_RECORDSET.MoveNext
  Wend
  
  XLT_SOLICITACAO = Left(XLT_SOLICITACAO, Len(XLT_SOLICITACAO) - 1)
  XLO_RECORDSET.Close
  
  'Pegando o Email do Solicitante
  XLT_EMAIL = ""
  
  SubQOpenRecordset XLO_RECORDSET, "SELECT func_tx_nome, func_tx_email FROM " & _
        "Funcionarios WHERE func_cd_Operador in (SELECT func_cd_solicitante " & _
        " FROM Solicitacoes WHERE soli_cd_codigo in (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensAF WHERE aufo_cd_Codigo = " & CStr(Chave) & "))", Estatico
  
  While Not XLO_RECORDSET.EOF
      If IsNull(XLO_RECORDSET!func_tx_Email) Or (XLO_RECORDSET!func_tx_Email = "") Then
         MsgBox "O e-mail de " & XLO_RECORDSET!func_tx_nome & " não está cadastrado." & _
         " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois aprovar os vencedores novamente!!", vbCritical, "ATENÇÃO"
         Me.MousePointer = vbDefault
         XLO_RECORDSET.Close
         Exit Sub
      End If
      XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
      XLO_RECORDSET.MoveNext
  Wend
  
  XLO_RECORDSET.Close
  
  'Pegando o Email do gestor do CR
  XLT_SQL = "SELECT DISTINCT Funcionarios.func_tx_Nome, Funcionarios.func_tx_Email FROM AutorizacoesFornecimentos " & _
            "INNER JOIN ItensAF ON ItensAF.aufo_cd_Codigo = AutorizacoesFornecimentos.aufo_cd_Codigo " & _
            "INNER JOIN Solicitacoes ON Solicitacoes.soli_cd_codigo = ItensAF.soli_cd_codigo " & _
            "INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Solicitacoes.cere_cd_Pcr " & _
            "INNER JOIN Funcionarios ON Funcionarios.func_cd_Operador = CentroResultados.func_cd_gestor " & _
            "WHERE AutorizacoesFornecimentos.aufo_cd_Codigo = " & CStr(Chave) & ""
  
  SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
  
  While Not XLO_RECORDSET.EOF
      If IsNull(XLO_RECORDSET!func_tx_Email) Or (XLO_RECORDSET!func_tx_Email = "") Then
         MsgBox "O e-mail de " & XLO_RECORDSET!func_tx_nome & " não está cadastrado." & _
         " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois aprovar os vencedores novamente!!", vbCritical, "ATENÇÃO"
         Me.MousePointer = vbDefault
         XLO_RECORDSET.Close
         Exit Sub
      End If
      XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
      XLO_RECORDSET.MoveNext
  Wend
  
  XLO_RECORDSET.Close
  
  
  XLT_EMAIL = Left(XLT_EMAIL, Len(XLT_EMAIL) - 1)
  
  With FrmEnviarEmail
       .Servidor = XLT_SERVIDOR
       .Porta = XLT_PORTA
       .Assunto = "AUTORIAÇÃO DE FORNECIMENTO nº " & Chave
       .Mensagem = "Status: Autorização de Fornecimento Atendida" & ", referente às solicitações nº " & XLT_SOLICITACAO
       .Destinatario = XLT_EMAIL
       .Remetente = XLT_REMETENTE
       .Show vbModal
  End With
  
  Me.MousePointer = vbDefault

End Sub

'Alimenta o grid de Condições de Pagamento
Sub subAlimentaGridCPag(XLV_CODIGO As Variant)
    Dim XLT_SQL As String
    
    XLT_SQL = "SELECT * FROM CondPagamentosAF WHERE aufo_cd_Codigo = " & CStr(XLV_CODIGO) & " ORDER BY cpaf_cd_Parcela"
    
    subCarregaVetor XLT_SQL, Array("cpaf_cd_Parcela", "cpaf_dt_Vencimento", "cpaf_vl_valorParcela", "", "cpaf_cd_Parcela"), _
                    VFV_CPAGAMENTO, GrdCPagamento
    
    Call subCalculaTotParcelas
End Sub

'Alimenta o grid de itens
Sub subAlimentaGridITENS(XLV_CODIGO As Variant)
    Dim XLT_SQL As String
    
    'Larissa, 13/01/09: Alteração da consulta para incluir o campo observação (descrição do item)
    XLT_SQL = _
        "SELECT " & _
            "ItensAF.*, " & _
            "Materiais.mate_tx_NomeBase, " & _
            "Fabricantes.fabr_tx_RazaoSocial, " & _
            "CentroResultados.cere_cd_Estruturado, " & _
            "Case ItensAF.itaf_tx_DescricaoItem " & _
                "WHEN  NULL THEN ItensSolicitacoes.itso_tx_observacao " & _
                "Else ItensAF.itaf_tx_DescricaoItem " & _
            "END As Observacao " & _
        "FROM " & _
            "ItensAF " & _
            "LEFT JOIN Fabricantes ON Fabricantes.fabr_cd_Codigo = ItensAF.fabr_cd_Codigo " & _
            "LEFT JOIN Materiais ON Materiais.mate_cd_Reduzido = ItensAF.mate_cd_Reduzido " & _
            "LEFT JOIN Solicitacoes ON Solicitacoes.soli_cd_codigo = ItensAF.soli_cd_codigo " & _
            "LEFT JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Solicitacoes.cere_cd_Pcr " & _
            "LEFT JOIN ItensSolicitacoes ON ItensSolicitacoes.mate_cd_Reduzido = Materiais.mate_cd_Reduzido AND ItensSolicitacoes.soli_cd_Codigo = ItensAF.soli_cd_codigo " & _
        "WHERE aufo_cd_Codigo = " & CStr(XLV_CODIGO) & _
        "ORDER BY mate_tx_NomeBase, ItensAF.pedi_cd_Pedido "
    
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "soli_cd_Codigo", "cere_cd_Estruturado", _
                                         "pedi_cd_Pedido", "unfo_cd_UnidadeFornecimento", _
                                         "itaf_vl_Quantidade", "itaf_vl_Valor", "itaf_nr_Percipi", _
                                         "fabr_tx_RazaoSocial", "", "mate_cd_Reduzido", "fabr_cd_Codigo", "itaf_tx_DescricaoItem"), _
                    VFV_ITENS, FrmAF.GrdItens
End Sub

Private Sub CboCCusto_Change()
    If CboCCusto.Text <> "" Then
        DatCboCCusto.Recordset.Bookmark = CboCCusto.SelectedItem
        TxtLocalEntrega.Text = FunNulo(DatCboCCusto.Recordset.Fields("cere_tx_Endereco"))
    End If
End Sub

'Desabilita botoes de unidades
Sub subDesabilitaBotoes()
    CmdInserirItem.Enabled = False
    CmdAlterarItem.Enabled = False
    CmdExcluirItem.Enabled = False
End Sub

Private Sub CmdAlteraParcela_Click()
    If Not IsNull(GrdCPagamento.Columns(0).Value) Then
        panParcela.Tag = "A"
        CmdInsereParcela.Enabled = False
        CmdAlteraParcela.Enabled = False
        CmdExcluiParcela.Enabled = False
        panParcela.Visible = True
        LblParcela.Caption = GrdCPagamento.Columns("Parcela")
        DtpDtVencimento.Value = Format(GrdCPagamento.Columns("Vencimento").Value, "dd/mm/yyyy")
        DtpDtVencimento.Enabled = False
        TxtValorParcela.Text = Format(GrdCPagamento.Columns("Valor"), "standard")
        XFS_VALORANT = CSng(TxtValorParcela.Text)
        TxtValorParcela.SetFocus
    Else
        MsgBox "Selecione uma parcela para ser alterada", vbCritical, "Erro"
    End If
End Sub

Private Sub CmdAlterarItem_Click()
    Dim j As Integer
    Dim XLT_SQL As String
    
    If GrdItens.Columns("Situacao") = "E" Then
        MsgBox "O item não pode ser alterado por estar excluído.", vbCritical + vbOKOnly, "ATENÇÃO"
        GrdItens.SetFocus
        Exit Sub
    End If
    
    LblMaterial.Caption = "Material: " & GrdItens.Columns("Material")
    LblPedido.Caption = "Pedido: " & GrdItens.Columns("Pedido")
    LblUnidade.Caption = "Unidade: " & GrdItens.Columns("Un.")
    LblQuantidade.Caption = "Quantidade: " & GrdItens.Columns("Qtd.")
    TxtValorUnitario.Text = GrdItens.Columns("Valor")
    TxtIPI.Text = GrdItens.Columns("IPI")
    CboFabricante.BoundText = GrdItens.Columns("CodFabricante")
    txtAlteracaoDescricaoItem.Text = FunNulo(GrdItens.Columns("DescricaoItem"))
    
    PanAltItem.Visible = True
    CmdInserirItem.Enabled = False
    CmdAlterarItem.Enabled = False
    CmdExcluirItem.Enabled = False
End Sub

Private Sub CmdConfirmaParcela_Click()
    If CSng(TxtValorParcela.Text) <= 0 Then
        MsgBox "Valor da Parcela deve ser maior que zero!"
        TxtValorParcela.SetFocus
        Exit Sub
    End If
    If CSng(TxtValorParcela.Text) + CSng(LblTotParcelas.Caption) - XFS_VALORANT > CSng(LblTotAF.Caption) Then
        MsgBox "A soma das parcelas não pode dar maior que o valor total da AF!"
        TxtValorParcela.SetFocus
        Exit Sub
    End If
    If panParcela.Tag = "I" Then
        subInsereRegistroVetor Array(LblParcela.Caption, DtpDtVencimento.Value, TxtValorParcela.Text, "I", LblParcela.Caption), VFV_CPAGAMENTO, GrdCPagamento
    Else
        GrdCPagamento.Columns("Vencimento").Text = DtpDtVencimento.Value
        GrdCPagamento.Columns("Valor").Text = TxtValorParcela.Text
        GrdCPagamento.Columns("Situacao").Text = "A"
        GrdCPagamento.Update
    End If
    Call subCalculaTotParcelas
    Call CmdSairParcela_Click
End Sub

Private Sub CmdDesisteAltItem_Click()
    PanAltItem.Visible = False
    CmdInserirItem.Enabled = True
    CmdAlterarItem.Enabled = True
    CmdExcluirItem.Enabled = True
End Sub

' Cancela operacao
Private Sub CmdDesistir_Click()
  Unload Me
  XGB_RESPOSTA = False
End Sub

Private Sub CmdDesmarcar_Click()
    GrdPendentes.MoveFirst
    Do While Not GrdPendentes.EOF
        GrdPendentes.Columns("Incluir ?") = "N"
        GrdPendentes.MoveNext
    Loop
    GrdPendentes.MoveFirst
End Sub

Private Sub CmdExcluiParcela_Click()
    Dim XLI_PARCELA As Integer
    Dim XLS_VALOR As Single

    If Len(Trim(GrdCPagamento.Columns("Parcela").Text)) <> 0 Then
        XLS_VALOR = CSng(GrdCPagamento.Columns("Valor").Text)
        GrdCPagamento.Enabled = False
        
        If GrdCPagamento.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                If GrdCPagamento.Columns("Situacao").Text <> "" Then
                    GrdCPagamento.Delete
                Else
                    GrdCPagamento.Columns("Situacao").Text = "E"
                    GrdCPagamento.Update
                    GrdCPagamento.MoveNext
                End If
                LblTotParcelas.Caption = Format(CSng(LblTotParcelas.Caption) - XLS_VALOR, "standard")
            End If
        Else
            If MsgBox("Cancela Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                LblTotParcelas.Caption = Format(CSng(LblTotParcelas.Caption) + XLS_VALOR, "standard")
                GrdCPagamento.Columns("Situacao").Text = ""
                GrdCPagamento.Update
                GrdCPagamento.MoveNext
            End If
        End If
        
        GrdCPagamento.MoveFirst
        XLI_PARCELA = 0
        
        Do While Not GrdCPagamento.EOF
            If GrdCPagamento.Columns("Situacao") <> "E" Then
                XLI_PARCELA = XLI_PARCELA + 1
                GrdCPagamento.Columns("Parcela") = Format(XLI_PARCELA, "00")
            End If
            GrdCPagamento.MoveNext
        Loop
        
        GrdCPagamento.Enabled = True
    End If
    
    If VFV_CPAGAMENTO.UpperBound(1) = -1 Then
        subAlimentaGridCPag -1
        CmdAlteraParcela.Enabled = False
        CmdExcluiParcela.Enabled = False
    End If
    
    GrdCPagamento.MoveFirst
End Sub

Private Sub CmdExcluirItem_Click()
    If Len(Trim(GrdItens.Columns("Material").Text)) <> 0 Then
        subDesabilitaBotoes
        GrdItens.Enabled = False
        
        If GrdItens.Columns("Situacao").Text <> "E" Then
            If MsgBox("Confirma Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                TxtValorMercadoria.Text = Format(CSng(TxtValorMercadoria.Text) - CSng(GrdItens.Columns("Valor")) * CSng(GrdItens.Columns("Qtd.")), "standard") 'Corrigido Lucas Santiago - 13.01.09
                TxtTotalIPI.Text = Format((CSng(TxtTotalIPI.Text) - CSng(GrdItens.Columns("Valor")) * (CSng(GrdItens.Columns("IPI")) / 100)), "standard")
                If CSng(TxtPercDesconto.Text) <> 0 Then
                    TxtValDesconto.Text = Format((CSng(TxtSubTotal.Text) * CSng(TxtPercDesconto.Text) / 100), "standard")
                End If
                LblTotAF.Caption = TxtTotal.Text
                If GrdItens.Columns("Situacao").Text <> "" Then
                    GrdItens.Delete
                Else
                    GrdItens.Columns("Situacao").Text = "E"
                    GrdItens.Update
                    GrdItens.MoveNext
                End If
            End If
        Else
            If MsgBox("Cancela Remoção do Registro ?", vbYesNo + vbCritical, "CUIDADO") = vbYes Then 'Confirma exclusão
                GrdItens.Columns("Situacao").Text = ""
                TxtValorMercadoria.Text = Format(CSng(TxtValorMercadoria.Text) + CSng(GrdItens.Columns("Valor")), "standard")
                TxtTotalIPI.Text = Format((CSng(TxtTotalIPI.Text) + CSng(GrdItens.Columns("Valor")) * (CSng(GrdItens.Columns("IPI")) / 100)), "standard")
                If CSng(TxtPercDesconto.Text) <> 0 Then
                    TxtValDesconto.Text = Format((CSng(TxtSubTotal.Text) * CSng(TxtPercDesconto.Text) / 100), "standard")
                End If
                LblTotAF.Caption = TxtTotal.Text
            End If
        End If
        
        GrdItens.Enabled = True
        GrdItens.Update
        subHabilitaBotoes
    End If
    
    If VFV_ITENS.UpperBound(1) = -1 Then
        subAlimentaGridITENS -1
    End If
    
    If VFV_ITENS(0, 0) <> Empty Then
        CboFornecedor.Enabled = False
    Else
        CboFornecedor.Enabled = True
    End If
End Sub

'habilita botoes de Itens
Sub subHabilitaBotoes()
    CmdInserirItem.Enabled = True
    CmdAlterarItem.Enabled = True
    CmdExcluirItem.Enabled = True
    Exit Sub
    
ErroHabilitaBotoes:
    funTrataErros (ComMensagem)
End Sub

Private Sub CmdGravaAltItem_Click()
    Dim j As Integer
    If IsNull(TxtValorUnitario.Text) Or (TxtValorUnitario.Text = "") Then TxtValorUnitario.Text = "0,00"
    
    'Corrigido Lucas Santiago - 13.01.09
    TxtValorMercadoria.Text = Format(CSng(TxtValorMercadoria.Text) - CSng(GrdItens.Columns("Valor")) * CSng(GrdItens.Columns("Qtd.")) + CSng(TxtValorUnitario.Text) * CSng(GrdItens.Columns("Qtd.")), "standard")
    TxtTotalIPI.Text = Format((CSng(TxtTotalIPI.Text) - CSng(GrdItens.Columns("Valor")) * CSng(GrdItens.Columns("IPI")) / 100 + CSng(TxtValorUnitario.Text) * CSng(TxtIPI.Text) / 100), "standard")
    
    If CSng(TxtPercDesconto.Text) <> 0 Then
        TxtValDesconto.Text = Format((CSng(TxtSubTotal.Text) * CSng(TxtPercDesconto.Text) / 100), "standard")
    End If
    
    LblTotAF.Caption = TxtTotal.Text
    LblTotParcelas.Caption = Format(CSng(LblTotParcelas.Caption), "standard")
    GrdItens.Columns("Valor") = TxtValorUnitario.Text
    GrdItens.Columns("IPI") = TxtIPI.Text
    GrdItens.Columns("Fabricante") = CboFabricante.Text
    GrdItens.Columns("CodFabricante") = CboFabricante.BoundText
    GrdItens.Columns("DescricaoItem") = txtAlteracaoDescricaoItem.Text
        
    Call CmdDesisteAltItem_Click
End Sub

Private Sub CmdInsereParcela_Click()
    Dim XLI_PARCELA As Integer
    Dim XLD_DATAPARCELA1 As Date
    
    panParcela.Tag = "I"
    CmdInsereParcela.Enabled = False
    CmdAlteraParcela.Enabled = False
    CmdExcluiParcela.Enabled = False
    panParcela.Visible = True
    TxtValorParcela.Text = Format((CSng(LblTotAF.Caption) - (LblTotParcelas.Caption)), "standard")
    XFS_VALORANT = 0
        
    'Numerar a parcela sem considerar os itens Deletados
    GrdCPagamento.MoveFirst
    XLI_PARCELA = 0
    XLD_DATAPARCELA1 = Now
    Do While Not GrdCPagamento.EOF
        If GrdCPagamento.Columns("Situacao") <> "E" And GrdCPagamento.Columns("Parcela") <> "" Then
            If XLI_PARCELA = 0 Then
                XLD_DATAPARCELA1 = CVDate(GrdCPagamento.Columns("Vencimento"))
            End If
            XLI_PARCELA = XLI_PARCELA + 1
        End If
        GrdCPagamento.MoveNext
    Loop
    LblParcela.Caption = Format((XLI_PARCELA + 1), "00")
    DtpDtVencimento.Enabled = True
    DtpDtVencimento.Value = Format((XLD_DATAPARCELA1 + 30 * XLI_PARCELA), "dd/mm/yyyy")
    
    GrdCPagamento.MoveFirst
    DtpDtVencimento.SetFocus
End Sub

Private Sub CmdInserirItem_Click()
    Dim XLT_SQL As String
    
    subDesabilitaBotoes
    GrdItens.Enabled = False
    
    'Só mostrar as solicitações aprovadas, pendentes e da empresa que se esta trabalhando
    XLT_SQL = "SELECT * FROM ConsCOMitensAFSOL  WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & " AND focl_cd_FornCli = " & CboFornecedor.BoundText
'    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "soli_cd_Codigo", "cere_cd_Estruturado", "pedi_cd_Pedido", "cofo_cd_UnidadeFornecimento", _
'                                         "QTDFORNECIMENTO", "cofo_vl_valor", "", "mate_cd_reduzido", "mate_nr_PercIPI", "fabr_cd_Codigo", "fabr_tx_RazaoSocial", "Observacao"), _
'                    VFV_PENDENTES, FrmAF.GrdPendentes
    
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "soli_cd_Codigo", "cere_cd_Estruturado", "pedi_cd_Pedido", "cofo_cd_UnidadeFornecimento", _
                                         "QTDFORNECIMENTO", "liquidoReal", "", "mate_cd_reduzido", "mate_nr_PercIPI", "fabr_cd_Codigo", "fabr_tx_RazaoSocial", "Observacao"), _
                    VFV_PENDENTES, FrmAF.GrdPendentes


    GrdPendentes.MoveFirst
    
    If GrdPendentes.Columns("Material") = "" Then
        MsgBox "Não existem Cotações aprovadas para emissão da Autorização de Fornecimento.", vbInformation + vbOKOnly, "ATENÇÃO"
        subHabilitaBotoes
        Exit Sub
    End If
    
    PanSolicitacoes.Visible = True
    PanSolicitacoes.Enabled = True
    PanSolicitacoes.Top = 390
    PanSolicitacoes.Left = 75
    
    CmdDesistirPendentes.SetFocus
End Sub

Private Sub CmddesistirPendentes_Click()
    PanSolicitacoes.Visible = False
    PanSolicitacoes.Enabled = False
    GrdItens.Enabled = True
    subHabilitaBotoes
    GrdItens.SetFocus
    Exit Sub
End Sub

Private Sub CmdInserirPendentes_Click()
    Dim XLS_TOTINCLUIDO As Single
    Dim XLS_TOTIPI As Single
    
    XLS_TOTINCLUIDO = 0
    XLS_TOTIPI = 0
    GrdPendentes.MoveFirst
    Do While Not GrdPendentes.EOF
        If GrdPendentes.Columns("Incluir ?").Value = "S" Then
            'Checar se já foi inserido no grid
            If Not funAchouNoGridItens(GrdPendentes.Columns("Solicitação"), GrdPendentes.Columns("CodReduzido")) Then
                subInsereRegistroVetor Array(GrdPendentes.Columns("Material").Text, GrdPendentes.Columns("solicitação"), _
                                   GrdPendentes.Columns("Centro de Custo"), GrdPendentes.Columns("Pedido"), _
                                   GrdPendentes.Columns("Un."), GrdPendentes.Columns("Qtd."), GrdPendentes.Columns("Valor"), _
                                   GrdPendentes.Columns("IPI"), GrdPendentes.Columns("Fabricante"), "I", _
                                   GrdPendentes.Columns("CodReduzido"), GrdPendentes.Columns("CodFabricante"), GrdPendentes.Columns("DescricaoItem")), _
                               VFV_ITENS, GrdItens
                XLS_TOTINCLUIDO = XLS_TOTINCLUIDO + CSng(GrdPendentes.Columns("Valor")) * CSng(GrdPendentes.Columns("Qtd."))
                XLS_TOTIPI = XLS_TOTIPI + CSng(GrdPendentes.Columns("Valor")) * CSng(GrdPendentes.Columns("Qtd.")) * (CSng(GrdPendentes.Columns("IPI")) / 100)
            End If
        End If
        GrdPendentes.MoveNext
    Loop
    
    TxtValorMercadoria.Text = Format(CSng(TxtValorMercadoria.Text) + XLS_TOTINCLUIDO, "standard")
    TxtTotalIPI.Text = Format(CSng(TxtTotalIPI.Text) + XLS_TOTIPI, "standard")
    PanSolicitacoes.Enabled = False
    PanSolicitacoes.Visible = False
    
    If VFV_ITENS(0, 0) <> Empty Then
        subHabilitaBotoes
        CboFornecedor.Enabled = False
    Else
        CmdInserirItem.Enabled = True
    End If
    
    GrdItens.Enabled = True
    GrdItens.SetFocus
End Sub

Function funAchouNoGridItens(XLL_SOLICITACAO, XLL_CODMATERIAL) As Boolean
    funAchouNoGridItens = False
    GrdItens.MoveFirst
    
    If GrdItens.Columns("Solicitação") <> "" Then
        Do While Not GrdItens.EOF
            If CLng(GrdItens.Columns("Solicitação")) = XLL_SOLICITACAO And CLng(GrdItens.Columns("CodReduzido")) = XLL_CODMATERIAL Then
                funAchouNoGridItens = True
                Exit Do
            End If
            GrdItens.MoveNext
        Loop
    End If
    
    GrdItens.MoveFirst
End Function

Private Sub CmdMarcar_Click()
    GrdPendentes.MoveFirst
    Do While Not GrdPendentes.EOF
        GrdPendentes.Columns("Incluir ?") = "S"
        GrdPendentes.MoveNext
    Loop
    GrdPendentes.MoveFirst
End Sub

Private Sub CmdSairParcela_Click()
    CmdInsereParcela.Enabled = True
    CmdAlteraParcela.Enabled = True
    CmdExcluiParcela.Enabled = True
    panParcela.Visible = False
    
    If VFV_CPAGAMENTO(0, 0) = "" Then
        CmdAlteraParcela.Enabled = False
        CmdExcluiParcela.Enabled = False
    End If
End Sub

Private Sub Form_Load()
    XFB_CALCULA = False
    Set Formulario = Me
    Dim XLT_SQL As String
    
    'Só mostrar os fornecedores que possuem pedidos aprovados e pendentes
    subConectarControleDadosNV DatCboFornecedor, "SELECT DISTINCT FornClientes.*, ItensAF.aufo_cd_Codigo, CotacoesFornecedores.cofo_tx_Vencedor FROM ItensAF RIGHT JOIN (CotacoesFornecedores LEFT JOIN FornClientes ON CotacoesFornecedores.focl_cd_FornCli = FornClientes.focl_cd_FornCli) ON (ItensAF.pedi_cd_Pedido = CotacoesFornecedores.pedi_cd_Pedido) AND (ItensAF.mate_cd_Reduzido = CotacoesFornecedores.mate_cd_Reduzido) WHERE (cofo_tx_Vencedor = 'S' AND aufo_cd_codigo is null) ORDER BY focl_tx_RazaoSocial", Estatico
    subConectarControleDadosNV DatCboCCusto, "SELECT * FROM CentroResultados WHERE empr_cd_Empresa = " & CStr(PCodEmpresa) & " ORDER BY cere_tx_Descricao", Estatico
    subConectarControleDadosNV DatCboFabricante, "SELECT * FROM Fabricantes ORDER BY fabr_tx_RazaoSocial", Estatico
    
    If XInserir = "I" Then
        subPrepararInsercao
        subHabilitaBotoes
    ElseIf XInserir = "A" Or XInserir = "C" Then
        subPreencheCampos
        subHabilitaBotoes
        
        If XInserir = "C" Then
            panAutorizacao.Enabled = False
            PanItens.Enabled = False
            PanCondPag.Enabled = False
        End If
    End If
End Sub

Sub subPrepararInsercao()
    Dim XLO_EMPRESA As Object
    
    XFL_EMITENTE = func_cd_operador
    TxtEmitente.Text = XGT_USUARIO
    TxtDtEmissao.Text = Format(Now(), "dd/mm/yyyy")
    CboFornecedor.BoundText = ""
    CboCCusto.BoundText = XGL_CODPCR
    
    SubQOpenRecordset XLO_EMPRESA, "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & CStr(PCodEmpresa), "Estatico"
    TxtEndFatura.Text = FunNulo(XLO_EMPRESA!empr_tx_endereco) + "-CEP:" + FunNulo(XLO_EMPRESA!empr_tx_Cep)
    TxtCondPag.Text = ""
    TxtPrazoForn.Text = ""
    DTPDtEntrega.Value = Format(Now(), "dd/mm/yyyy")
    
    TxtValorMercadoria.Text = "0,00"
    TxtTotalIPI.Text = "0,00"
    TxtValDesconto.Text = "0,00"
    TxtFrete.Text = "0,00"
    TxtSeguros.Text = "0,00"
    TxtOutros.Text = "0,00"
    LblTotAF.Caption = "0,00"
    
    TxtObservacao.Text = ""
    OptCIF.Value = True
    TxtFrete.Enabled = False
    
    subAlimentaGridITENS -1
    subAlimentaGridCPag -1
End Sub

Sub subPreencheCampos()
    Dim XLO_AF As Object
    
    SubQOpenRecordset XLO_AF, _
      "SELECT * FROM ConsCOMafs WHERE aufo_cd_Codigo = " & CStr(Chave), "Estatico"
    
    'preenchimento dos campos
    XFL_EMITENTE = XLO_AF!func_cd_Emitente
    TxtEmitente.Text = FunNulo(XLO_AF!Emitente)
    TxtDtEmissao.Text = Format(FunNulo(XLO_AF!aufo_dt_Emissao), "dd/mm/yyyy")
    
    subConectarControleDadosNV DatCboFornecedor, _
      "SELECT * FROM FornClientes " & _
      "WHERE focl_cd_FornCli = " & CStr(XLO_AF!focl_cd_FornCli), Estatico
    
    CboFornecedor.BoundText = FunNulo(XLO_AF!focl_cd_FornCli)
    CboFornecedor.Enabled = False
    CboCCusto.BoundText = FunNulo(XLO_AF!cere_cd_Pcr)
    TxtEndFatura.Text = FunNulo(XLO_AF!aufo_tx_EndFaturamento)
    txtEndCobranca.Text = FunNulo(XLO_AF!aufo_tx_EndCobranca)
    TxtLocalEntrega.Text = FunNulo(XLO_AF!aufo_tx_LocalEntrega)
    TxtCondPag.Text = FunNulo(XLO_AF!aufo_tx_PrazoPag)
    TxtPrazoForn.Text = FunNulo(XLO_AF!aufo_tx_Prazoforn)
    TxtObservacao.Text = FunNulo(XLO_AF!aufo_me_Observacao)
    DTPDtEntrega.Value = Format(XLO_AF!aufo_dt_Entrega, "dd/mm/yyyy")
    TxtValorMercadoria.Text = Format(FunNulo(XLO_AF!aufo_vl_ValorTotal), "standard")
    TxtTotalIPI.Text = Format(FunNulo(XLO_AF!aufo_vl_TotalIPI), "standard")
    TxtValDesconto.Text = Format(FunNulo(XLO_AF!aufo_vl_Desconto), "standard")
    
    If FunNulo(XLO_AF!aufo_tx_TipoFrete) = "C" Then
      OptCIF.Value = True
      TxtFrete.Enabled = False
    Else
      OptFOB.Value = True
    End If
    
    TxtFrete.Text = Format(FunNulo(XLO_AF!aufo_vl_Frete), "standard")
    TxtSeguros.Text = Format(FunNulo(XLO_AF!aufo_vl_Seguro), "standard")
    TxtOutros.Text = Format(FunNulo(XLO_AF!aufo_vl_Outros), "standard")
    TxtPercDesconto.Text = (CSng(TxtValDesconto.Text) / CSng(TxtSubTotal.Text)) * 100
    TxtPercSeguro.Text = (CSng(TxtSeguros.Text) / CSng(TxtSubTotal.Text)) * 100
    XLO_AF.Close
    
    subAlimentaGridITENS Chave
    subAlimentaGridCPag Chave
End Sub

' Gravação de registro

Private Sub CmdGravar_Click()
    Dim XLT_SQL As String
    Dim XLO_AFS As Object
    Dim XLT_STATUS As String
    Dim XLT_STATUSSOLICITACAO As String
    Dim XLO_CHECK As Object
    Dim XLB_ACHOU As Boolean
    Dim XLO_ITENSRM As Object
    Dim j As Integer

    If VFV_ITENS(0, 0) = Empty Then
        MsgBox "Não houve composição de itens para este Pedido. Insira itens ou cancele o pedido.", vbCritical + vbOKOnly, "ATENÇÃO"
        Exit Sub
    End If
    
    If FunObrigatorioCBO(CboCCusto, "O Centro de Custo é obrigatório") Then Exit Sub
    If FunObrigatorioTXT(TxtEndFatura, "O Endereço para faturamento é obrigatório") Then Exit Sub
    If FunObrigatorioTXT(TxtLocalEntrega, "O Local de Entrega é obrigatório") Then Exit Sub
    
    If CSng(LblTotParcelas.Caption) <> CSng(LblTotAF.Caption) Then
        MsgBox "O total das parcelas não bate com o total da AF. Confira!", vbCritical + vbOKOnly, "ATENÇÃO"
        TabAFs.Tab = 2
        GrdCPagamento.SetFocus
        Exit Sub
    End If
    
    'Checagem de utilização dos itens pendentes dos pedidos por outra AF.
    XLB_ACHOU = False
    GrdItens.MoveFirst
    
    Do While Not GrdItens.EOF
        XLT_SQL = "SELECT * FROM itensAF WHERE mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND soli_cd_Codigo = " & GrdItens.Columns("Solicitação")
        SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        If Not XLO_CHECK.EOF Then
            If Not IsNull(XLO_CHECK!aufo_cd_Codigo) Then
                If XLO_CHECK!aufo_cd_Codigo <> Chave Then
                    XLB_ACHOU = True
                    MsgBox "O Material: " & GrdItens.Columns("Material") & ", Solicitação Nº " & GrdItens.Columns("Solicitação") & ", já foi considerado em outra AF. " & Chr(13) & "Retire-o e refaça a sua AF.", vbCritical + vbOKOnly, "ATENÇÃO"
                End If
            End If
        End If
        GrdItens.MoveNext
    Loop
    
    If XLB_ACHOU Then
        TabAFs.Tab = 1
        GrdItens.SetFocus
        Exit Sub
    End If
    
    On Error GoTo TrataErro
    
    Conexao.BeginTrans
    
    If XInserir = "I" Then
        'Abre o banco de Dados
        SubQOpenRecordset XLO_AFS, "SELECT * FROM AutorizacoesFornecimentos WHERE aufo_cd_Codigo = -1", Dinamico
        XLO_AFS.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        SubQOpenRecordset XLO_AFS, "SELECT * FROM AutorizacoesFornecimentos WHERE aufo_cd_Codigo = " & CStr(Chave), Dinamico
    End If
    
    XLO_AFS!focl_cd_FornCli = CLng(CboFornecedor.BoundText)
    XLO_AFS!cere_cd_Pcr = CboCCusto.BoundText
    XLO_AFS!func_cd_Emitente = XFL_EMITENTE
    XLO_AFS!aufo_vl_ValorTotal = CSng(TxtValorMercadoria.Text)
    XLO_AFS!aufo_vl_TotalIPI = CSng(TxtTotalIPI.Text)
    XLO_AFS!aufo_dt_Emissao = Format(TxtDtEmissao.Text, "dd/mm/yyyy")
    XLO_AFS!aufo_vl_Desconto = CSng(TxtValDesconto.Text)
    XLO_AFS!aufo_vl_Frete = CSng(TxtFrete.Text)
    XLO_AFS!aufo_vl_Seguro = CSng(TxtSeguros.Text)
    XLO_AFS!aufo_vl_Outros = CSng(TxtOutros.Text)
    XLO_AFS!aufo_tx_PrazoPag = FunNulo(TxtCondPag.Text)
    XLO_AFS!aufo_tx_Prazoforn = FunNulo(TxtPrazoForn.Text)
    XLO_AFS!aufo_tx_EndFaturamento = FunNulo(TxtEndFatura.Text)
    XLO_AFS!aufo_tx_EndCobranca = txtEndCobranca.Text
    XLO_AFS!aufo_tx_LocalEntrega = FunNulo(TxtLocalEntrega.Text)
    XLO_AFS!aufo_dt_Entrega = Format(DTPDtEntrega.Value, "dd/mm/yyyy")
    XLO_AFS!aufo_me_Observacao = FunNulo(TxtObservacao.Text)
    
    If OptCIF.Value = True Then
        XLO_AFS!aufo_tx_TipoFrete = "C"
    Else
        XLO_AFS!aufo_tx_TipoFrete = "F"
    End If
    
    XLO_AFS.Update

    'Colocar esta condição se precisar setar o registro criado por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        Chave = XLO_AFS!aufo_cd_Codigo
    End If

    XLO_AFS.Close

    'Gravar dados dos Itens selecionados em CotacoesFornecedores
    GrdItens.MoveFirst
    Do While Not GrdItens.EOF
        XLT_STATUS = GrdItens.Columns("Situacao")
        If XLT_STATUS = "E" Then   'Exclusão do registro
            XLT_SQL = "DELETE FROM ItensAF WHERE mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND aufo_cd_Codigo = " & CStr(Chave) & " AND pedi_cd_Pedido = " & GrdItens.Columns("Pedido") & " AND soli_cd_Codigo = " & GrdItens.Columns("Solicitação")
            Conexao.Execute XLT_SQL
        Else
            XLT_SQL = "SELECT * FROM ItensAF WHERE mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND aufo_cd_Codigo = " & CStr(Chave) & " AND pedi_cd_Pedido = " & GrdItens.Columns("Pedido") & " AND soli_cd_Codigo = " & GrdItens.Columns("Solicitação")
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Dinamico
            
            If XLO_CHECK.EOF Then
               XLO_CHECK.AddNew
               XLO_CHECK!mate_cd_Reduzido = CLng(GrdItens.Columns("CodReduzido"))
               XLO_CHECK!aufo_cd_Codigo = Chave
               XLO_CHECK!pedi_cd_Pedido = CLng(GrdItens.Columns("Pedido"))
               XLO_CHECK!soli_cd_Codigo = CLng(GrdItens.Columns("Solicitação"))
            End If
            XLO_CHECK!unfo_cd_UnidadeFornecimento = GrdItens.Columns("Un.")
            If GrdItens.Columns("CodFabricante") <> "" Then
                XLO_CHECK!fabr_cd_Codigo = GrdItens.Columns("CodFabricante")
            End If
            XLO_CHECK!itaf_vl_Quantidade = CSng(GrdItens.Columns("Qtd."))
            XLO_CHECK!itaf_vl_valor = CDbl(GrdItens.Columns("Valor"))
            XLO_CHECK!itaf_nr_Percipi = CDbl(GrdItens.Columns("IPI"))
            XLO_CHECK!itaf_tx_DescricaoItem = FunNulo(GrdItens.Columns("DescricaoItem"))
            
            XLO_CHECK.Update
            XLO_CHECK.Close
        End If
        
        '----------------------------------------------------------------------
        'Gravar Status das Solicitações que compõem a AF
        XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = 'S15' WHERE soli_cd_Codigo = " & GrdItens.Columns("Solicitação") & " AND CAST(right(soli_tx_Status,2) AS int) < 15"
        Conexao.Execute XLT_SQL
        'Gravar Status dos Itens das Solicitações que compõem a Af
        XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = 'S15' WHERE soli_cd_Codigo = " & GrdItens.Columns("Solicitação") & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido")
        Conexao.Execute XLT_SQL
        'Gravar Status do Pedido que está sendo usado para compor a AF
        XLT_SQL = "UPDATE Pedidos SET pedi_tx_Status = 'S15' WHERE pedi_cd_Pedido = " & GrdItens.Columns("Pedido") & " AND CAST(right(pedi_tx_Status,2) AS int) < 15"
        Conexao.Execute XLT_SQL
        '----------------------------------------------------------------------
        
        'Gravar data do atendimentos de itens de uma RM (Estoque) no momento que a AF de compra deste item for emitida
        XLT_SQL = "SELECT * FROM ItensRMSolicitacoes WHERE soli_cd_Codigo = " & GrdItens.Columns("Solicitação") & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido")
        SubQOpenRecordset XLO_ITENSRM, XLT_SQL, Dinamico
        If Not XLO_ITENSRM.EOF Then
           XLO_ITENSRM!irms_dt_Atendimento = Date
           XLO_ITENSRM.Update
           Call subChecaStatusRM(XLO_ITENSRM!itrm_cd_codigo)
        End If
        XLO_ITENSRM.Close
        '----------------------------------------------------------------------
                
        GrdItens.MoveNext
    Loop
    
    'Gravar dados das Condições de Pagamento
    GrdCPagamento.MoveFirst
    Do While Not GrdCPagamento.EOF
        XLT_STATUS = GrdCPagamento.Columns("Situacao")
        If XLT_STATUS = "E" Then   'Exclusão do registro
            XLT_SQL = "DELETE FROM CondPagamentosAF WHERE aufo_cd_Codigo = " & Str(Chave) & " AND cpaf_cd_Parcela = " & GrdCPagamento.Columns("ParcelaORI")
            Conexao.Execute XLT_SQL
        Else
            XLT_SQL = "SELECT * FROM CondPagamentosAF WHERE aufo_cd_Codigo = " & Str(Chave) & " AND cpaf_cd_Parcela = " & GrdCPagamento.Columns("ParcelaORI")
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Dinamico
            
            If XLO_CHECK.EOF Then
               XLO_CHECK.AddNew
               XLO_CHECK!aufo_cd_Codigo = Chave
            End If
            XLO_CHECK!cpaf_cd_Parcela = CLng(GrdCPagamento.Columns("Parcela"))
            XLO_CHECK!cpaf_dt_Vencimento = Format(GrdCPagamento.Columns("Vencimento"), "dd/mm/yyyy")
            XLO_CHECK!cpaf_vl_ValorParcela = GrdCPagamento.Columns("Valor")
            XLO_CHECK.Update
        End If
        
        GrdCPagamento.MoveNext
    Loop
    
    Conexao.CommitTrans
    XGB_RESPOSTA = True
    Unload Me
    
    If XGB_EMAIL Then
        Call subEnviarEmailMudancaStatus
    End If

    Exit Sub

TrataErro:
  Conexao.RollbackTrans
  funTrataErros (ComMensagem)
End Sub
Private Sub Form_Activate()
  Set Formulario = Me
End Sub

Private Sub GrdCPagamento_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
  If GrdCPagamento.Columns("Situacao").CellValue(Bookmark) = "E" Then
    CellStyle.ForeColor = vbRed
  End If
End Sub

Private Sub GrdPendentes_DblClick()
  If Not GrdPendentes.EOF And Not GrdPendentes.BOF Then
    If GrdPendentes.Columns("Incluir ?").Value = "S" Then
       GrdPendentes.Columns("Incluir ?").Value = "N"
    Else
       GrdPendentes.Columns("Incluir ?").Value = "S"
    End If
    GrdPendentes.Refresh
  End If
End Sub

Private Sub GrdItens_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueDBGrid70.StyleDisp)
  If GrdItens.Columns("Situacao").CellValue(Bookmark) = "E" Then
    CellStyle.ForeColor = vbRed
  End If
End Sub

Private Sub GrdItens_GotFocus()
  TabAFs.Tab = 1
End Sub

Private Sub OptCIF_Click()
  If OptCIF.Value = True Then
    TxtFrete.Text = "0,00"
    TxtFrete.Enabled = False
  End If
End Sub

Private Sub OptFOB_Click()
  If OptFOB.Value = True Then TxtFrete.Enabled = True
End Sub

Private Sub TabAFs_Click(PreviousTab As Integer)
  If TabAFs.Tab = 1 Or TabAFs.Tab = 2 Then
    If CboFornecedor.BoundText = "" Then
      MsgBox "O fornecedor deve ser selecionado antes de definir itens e condições de pagamento.", vbCritical + vbOKOnly, "ATENÇÃO"
      TabAFs.Tab = 0
      CboFornecedor.SetFocus
    End If
  End If
End Sub

Private Sub TxtFrete_Change()
  Call subCalculaTotal
End Sub

Private Sub TxtFrete_KeyPress(KeyAscii As Integer)
  If funValidaNumero(KeyAscii) Then KeyAscii = 0
End Sub

Private Sub TxtIPI_KeyPress(KeyAscii As Integer)
  If funValidaNumero(KeyAscii) Then KeyAscii = 0
End Sub

Private Sub TxtOutros_Change()
  Call subCalculaTotal
End Sub

Private Sub TxtOutros_KeyPress(KeyAscii As Integer)
  If funValidaNumero(KeyAscii) Then KeyAscii = 0
End Sub

Private Sub TxtPercDesconto_Change()
  If TxtPercDesconto.Text = "" Then
    TxtPercDesconto.Text = "0"
  End If
  If CSng(TxtPercDesconto.Text) > 0 And XFB_CALCULA Then
    XFB_CALCULA = False
    If CSng(TxtSubTotal.Text) > 0 Then
      TxtValDesconto.Text = Format(CSng(TxtSubTotal.Text) * CSng(TxtPercDesconto.Text) / 100, "standard")
    Else
      TxtValDesconto.Text = "0,00"
    End If
  ElseIf CSng(TxtPercDesconto.Text) = 0 Then
    TxtValDesconto.Text = "0,00"
  End If
End Sub

Private Sub TxtPercDesconto_GotFocus()
    Call subSelecionaTXT(TxtPercDesconto)
End Sub


Private Sub TxtPercDesconto_KeyPress(KeyAscii As Integer)
  If funValidaNumero(KeyAscii) Then KeyAscii = 0
  XFB_CALCULA = True
End Sub

Private Sub TxtPercSeguro_Change()
    If TxtPercSeguro.Text = "" Then
        TxtPercSeguro.Text = "0"
    End If
    If CSng(TxtPercSeguro.Text) > 0 And XFB_CALCULA Then
        XFB_CALCULA = False
        If CSng(TxtSubTotal.Text) > 0 Then
            TxtSeguros.Text = Format(CSng(TxtSubTotal.Text) * CSng(TxtPercSeguro.Text) / 100, "standard")
        Else
            TxtSeguros.Text = "0,00"
        End If
    ElseIf CSng(TxtPercSeguro.Text) = 0 Then
            TxtSeguros.Text = "0,00"
    End If
End Sub

Private Sub TxtPercSeguro_GotFocus()
    Call subSelecionaTXT(TxtPercSeguro)
End Sub


Private Sub TxtPercSeguro_KeyPress(KeyAscii As Integer)
    If funValidaNumero(KeyAscii) Then KeyAscii = 0
    XFB_CALCULA = True
End Sub


Private Sub TxtSeguros_Change()
    If TxtSeguros.Text = "" Then
        TxtSeguros.Text = "0"
    End If
    If CSng(TxtSeguros.Text) > 0 And XFB_CALCULA Then
        XFB_CALCULA = False
        If CSng(TxtSubTotal.Text) > 0 Then
            TxtPercSeguro.Text = CSng(TxtSeguros.Text) / CSng(TxtSubTotal.Text) * 100
        Else
            TxtPercSeguro.Text = 0
        End If
    End If
    Call subCalculaTotal
End Sub

Private Sub TxtSeguros_KeyPress(KeyAscii As Integer)
    If funValidaNumero(KeyAscii) Then KeyAscii = 0
    XFB_CALCULA = True
End Sub


Private Sub TxtTotalIPI_Change()
    Call subCalculaTotal
End Sub

Private Sub TxtValDesconto_Change()
    If TxtValDesconto.Text = "" Then
        TxtValDesconto.Text = "0"
    End If
    If CSng(TxtValDesconto.Text) > 0 And XFB_CALCULA Then
        XFB_CALCULA = False
        If CSng(TxtSubTotal.Text) > 0 Then
            TxtPercDesconto.Text = CSng(TxtValDesconto.Text) / CSng(TxtSubTotal.Text) * 100
        Else
            TxtPercDesconto.Text = 0
        End If
    End If
    Call subCalculaTotal
End Sub


Private Sub TxtValDesconto_KeyPress(KeyAscii As Integer)
    If funValidaNumero(KeyAscii) Then KeyAscii = 0
    XFB_CALCULA = True
End Sub


Sub subCalculaTotParcelas()
    Dim XLS_TOTAL As Single
    Dim XLL_LINHA As Long
    
    XLS_TOTAL = 0
    LblTotParcelas.Caption = Format(0, "standard")
    If GrdCPagamento.Columns("Valor") <> "" Then
        GrdCPagamento.MoveFirst
        Do While Not GrdCPagamento.EOF
            If GrdCPagamento.Columns("Situacao") <> "E" Then
                XLS_TOTAL = XLS_TOTAL + CSng(GrdCPagamento.Columns("Valor"))
            End If
            GrdCPagamento.MoveNext
        Loop
        LblTotParcelas.Caption = Format(XLS_TOTAL, "standard")
    End If
End Sub
Sub subCalculaTotal()
    TxtTotal.Text = Format(CSng(TxtValorMercadoria.Text) + CSng(TxtTotalIPI.Text) - CSng(TxtValDesconto.Text) + CSng(TxtFrete.Text) + CSng(TxtSeguros.Text) + CSng(TxtOutros.Text), "standard")
    TxtSubTotal.Text = Format(CSng(TxtValorMercadoria.Text) + CSng(TxtTotalIPI.Text), "standard")
    LblTotAF.Caption = TxtTotal.Text
End Sub

Private Sub TxtValorMercadoria_Change()
    Call subCalculaTotal
End Sub


Private Sub TxtValorParcela_KeyPress(KeyAscii As Integer)
    If funValidaNumero(KeyAscii) Then KeyAscii = 0
End Sub


Private Sub TxtValorUnitario_KeyPress(KeyAscii As Integer)
    If funValidaNumero(KeyAscii) Then KeyAscii = 0
End Sub


