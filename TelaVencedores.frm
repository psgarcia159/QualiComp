VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{0D623638-DBA2-11D1-B5DF-0060976089D0}#7.0#0"; "tdbg7.ocx"
Begin VB.Form TelaVencedores 
   Caption         =   "Definição de Vencedores das Cotações"
   ClientHeight    =   5445
   ClientLeft      =   1230
   ClientTop       =   2490
   ClientWidth     =   9450
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5445
   ScaleWidth      =   9450
   Begin Threed.SSPanel PanBotoes 
      Height          =   375
      Left            =   75
      TabIndex        =   12
      Top             =   4995
      Width           =   9255
      _Version        =   65536
      _ExtentX        =   16325
      _ExtentY        =   661
      _StockProps     =   15
      BackColor       =   -2147483644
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
      Begin VB.CommandButton CmdDesmarcar 
         Caption         =   "Desmarcar &Vencedores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   540
         TabIndex        =   17
         Top             =   45
         Width           =   2190
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Desistir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   7785
         TabIndex        =   16
         Top             =   45
         Width           =   1470
      End
      Begin VB.CommandButton CmdGravar 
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
         Height          =   300
         Left            =   6153
         TabIndex        =   15
         Top             =   45
         Width           =   1470
      End
      Begin VB.CommandButton CmdJustificativa 
         Caption         =   "&Justificativa"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4522
         TabIndex        =   14
         Top             =   45
         Width           =   1470
      End
      Begin VB.CommandButton CmdMenorPreco 
         Caption         =   "&Menor Preço"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2891
         TabIndex        =   13
         Top             =   45
         Width           =   1470
      End
   End
   Begin Threed.SSPanel PanJustificativa 
      Height          =   3090
      Left            =   1575
      TabIndex        =   7
      Top             =   1395
      Visible         =   0   'False
      Width           =   6510
      _Version        =   65536
      _ExtentX        =   11483
      _ExtentY        =   5450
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
      Begin VB.CommandButton CmdDesisteJustificativa 
         Caption         =   "&Desistir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5115
         TabIndex        =   11
         Top             =   2670
         Width           =   1155
      End
      Begin VB.CommandButton CmdGravaJustificativa 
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
         Height          =   300
         Left            =   3885
         TabIndex        =   10
         Top             =   2670
         Width           =   1155
      End
      Begin VB.TextBox TxtJustificativa 
         Height          =   2010
         Left            =   180
         MaxLength       =   250
         TabIndex        =   9
         Text            =   "Text1"
         Top             =   525
         Width           =   6120
      End
      Begin VB.Label LblTitulo 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Justificativa de: Material"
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
         Height          =   465
         Left            =   195
         TabIndex        =   8
         Top             =   120
         Width           =   6255
      End
   End
   Begin TrueDBGrid70.TDBGrid GrdCotacao 
      Height          =   4230
      Left            =   4260
      TabIndex        =   6
      Top             =   720
      Width           =   5085
      _ExtentX        =   8969
      _ExtentY        =   7461
      _LayoutType     =   4
      _RowHeight      =   39
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Fornecedor"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Cotação"
      Columns(1).DataField=   ""
      Columns(1).NumberFormat=   "Standard"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Desconto (%)"
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Valor Liquido"
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Total Líquido"
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Desconto Pedido (%)"
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "Valor Real"
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "Standard"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).Caption=   "Total Real"
      Columns(7).DataField=   ""
      Columns(7).NumberFormat=   "Standard"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   80
      Columns(8)._MaxComboItems=   5
      Columns(8).ValueItems(0)._DefaultItem=   0
      Columns(8).ValueItems(0).Value=   "S"
      Columns(8).ValueItems(0).Value.vt=   8
      Columns(8).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(8).ValueItems(0).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(8).ValueItems(0).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(8).ValueItems(0).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(8).ValueItems(0).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(8).ValueItems(0).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(8).ValueItems(0).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(8).ValueItems(0).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(8).ValueItems(0).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(8).ValueItems(0).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(8).ValueItems(0).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(8).ValueItems(0).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(8).ValueItems(0).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(8).ValueItems(0).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(8).ValueItems(0).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(8).ValueItems(0).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(8).ValueItems(0).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(8).ValueItems(0).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(8).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(8).ValueItems(0).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(8).ValueItems(0).DisplayValue.vt=   9
      Columns(8).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(1)._DefaultItem=   0
      Columns(8).ValueItems(1).Value=   "N"
      Columns(8).ValueItems(1).Value.vt=   8
      Columns(8).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(8).ValueItems(1).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(8).ValueItems(1).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(8).ValueItems(1).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(8).ValueItems(1).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(8).ValueItems(1).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(8).ValueItems(1).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(8).ValueItems(1).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(8).ValueItems(1).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(8).ValueItems(1).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(8).ValueItems(1).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(8).ValueItems(1).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(8).ValueItems(1).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(8).ValueItems(1).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(8).ValueItems(1).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(8).ValueItems(1).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(8).ValueItems(1).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(8).ValueItems(1).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(8).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(8).ValueItems(1).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(8).ValueItems(1).DisplayValue.vt=   9
      Columns(8).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems(2)._DefaultItem=   0
      Columns(8).ValueItems(2).Value=   ""
      Columns(8).ValueItems(2).Value.vt=   8
      Columns(8).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(8).ValueItems(2).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(8).ValueItems(2).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(8).ValueItems(2).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(8).ValueItems(2).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(8).ValueItems(2).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(8).ValueItems(2).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(8).ValueItems(2).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(8).ValueItems(2).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(8).ValueItems(2).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(8).ValueItems(2).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(8).ValueItems(2).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(8).ValueItems(2).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(8).ValueItems(2).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(8).ValueItems(2).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(8).ValueItems(2).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(8).ValueItems(2).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(8).ValueItems(2).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(8).ValueItems(2).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(8).ValueItems(2).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(8).ValueItems(2).DisplayValue.vt=   9
      Columns(8).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(8).ValueItems.Count=   3
      Columns(8).Caption=   "Menor Preço"
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   80
      Columns(9)._MaxComboItems=   5
      Columns(9).ValueItems(0)._DefaultItem=   0
      Columns(9).ValueItems(0).Value=   "S"
      Columns(9).ValueItems(0).Value.vt=   8
      Columns(9).ValueItems(0).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(9).ValueItems(0).DisplayValue(0)=   "bHQAABIEAABCTRIEAAAAAAAANgAAACgAAAARAAAAEwAAAAEAGAAAAAAA3AMAAAAAAAAAAAAAAAAA"
      Columns(9).ValueItems(0).DisplayValue(1)=   "AAAAAAD///////////////////////////////////////////////////////////////////8A"
      Columns(9).ValueItems(0).DisplayValue(2)=   "////////////////////////////////////////////////////////////////////AP//////"
      Columns(9).ValueItems(0).DisplayValue(3)=   "/////////////////////////////////////////////////////////////wD/////////////"
      Columns(9).ValueItems(0).DisplayValue(4)=   "//////////////////////////////////////////////////////8A////////////gICAgICA"
      Columns(9).ValueItems(0).DisplayValue(5)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICA////////////AP///////////4CAgP//////////"
      Columns(9).ValueItems(0).DisplayValue(6)=   "/////////////////////////4CAgP///////////wD///////////+AgID///////////8AAAD/"
      Columns(9).ValueItems(0).DisplayValue(7)=   "//////////////////+AgID///////////8A////////////gICA////////AAAAAAAAAAAA////"
      Columns(9).ValueItems(0).DisplayValue(8)=   "////////////gICA////////////AP///////////4CAgP///wAAAAAAAAAAAAAAAAAAAP//////"
      Columns(9).ValueItems(0).DisplayValue(9)=   "/////4CAgP///////////wD///////////+AgID///8AAAAAAAD///8AAAAAAAAAAAD///////+A"
      Columns(9).ValueItems(0).DisplayValue(10)=   "gID///////////8A////////////gICA////AAAA////////////AAAAAAAAAAAA////gICA////"
      Columns(9).ValueItems(0).DisplayValue(11)=   "////////AP///////////4CAgP///////////////////////wAAAAAAAP///4CAgP//////////"
      Columns(9).ValueItems(0).DisplayValue(12)=   "/wD///////////+AgID///////////////////////////8AAAD///+AgID///////////8A////"
      Columns(9).ValueItems(0).DisplayValue(13)=   "////////gICA////////////////////////////////////gICA////////////AP//////////"
      Columns(9).ValueItems(0).DisplayValue(14)=   "/4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////wD/////////////////"
      Columns(9).ValueItems(0).DisplayValue(15)=   "//////////////////////////////////////////////////8A////////////////////////"
      Columns(9).ValueItems(0).DisplayValue(16)=   "////////////////////////////////////////////AP//////////////////////////////"
      Columns(9).ValueItems(0).DisplayValue(17)=   "/////////////////////////////////////wD/////////////////////////////////////"
      Columns(9).ValueItems(0).DisplayValue(18)=   "//////////////////////////////8A"
      Columns(9).ValueItems(0).DisplayValue.vt=   9
      Columns(9).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(1)._DefaultItem=   0
      Columns(9).ValueItems(1).Value=   "N"
      Columns(9).ValueItems(1).Value.vt=   8
      Columns(9).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(9).ValueItems(1).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(9).ValueItems(1).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(9).ValueItems(1).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(9).ValueItems(1).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(9).ValueItems(1).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(9).ValueItems(1).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(9).ValueItems(1).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(9).ValueItems(1).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(9).ValueItems(1).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(9).ValueItems(1).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(9).ValueItems(1).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(9).ValueItems(1).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(9).ValueItems(1).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(9).ValueItems(1).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(9).ValueItems(1).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(9).ValueItems(1).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(9).ValueItems(1).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(9).ValueItems(1).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(9).ValueItems(1).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(9).ValueItems(1).DisplayValue.vt=   9
      Columns(9).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems(2)._DefaultItem=   0
      Columns(9).ValueItems(2).Value=   ""
      Columns(9).ValueItems(2).Value.vt=   8
      Columns(9).ValueItems(2).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(9).ValueItems(2).DisplayValue(0)=   "bHQAACYEAABCTSYEAAAAAAAANgAAACgAAAASAAAAEgAAAAEAGAAAAAAA8AMAAAAAAAAAAAAAAAAA"
      Columns(9).ValueItems(2).DisplayValue(1)=   "AAAAAAD/////////////////////////////////////////////////////////////////////"
      Columns(9).ValueItems(2).DisplayValue(2)=   "//8AAP//////////////////////////////////////////////////////////////////////"
      Columns(9).ValueItems(2).DisplayValue(3)=   "/wAA////////////////////////////////////////////////////////////////////////"
      Columns(9).ValueItems(2).DisplayValue(4)=   "AAD///////////////////////////////////////////////////////////////////////8A"
      Columns(9).ValueItems(2).DisplayValue(5)=   "AP///////////4CAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgP///////////////wAA"
      Columns(9).ValueItems(2).DisplayValue(6)=   "////////////gICA////////////////////////////////////gICA////////////////AAD/"
      Columns(9).ValueItems(2).DisplayValue(7)=   "//////////+AgID///////////////////////////////////+AgID///////////////8AAP//"
      Columns(9).ValueItems(2).DisplayValue(8)=   "/////////4CAgP///////////////////////////////////4CAgP///////////////wAA////"
      Columns(9).ValueItems(2).DisplayValue(9)=   "////////gICA////////////////////////////////////gICA////////////////AAD/////"
      Columns(9).ValueItems(2).DisplayValue(10)=   "//////+AgID///////////////////////////////////+AgID///////////////8AAP//////"
      Columns(9).ValueItems(2).DisplayValue(11)=   "/////4CAgP///////////////////////////////////4CAgP///////////////wAA////////"
      Columns(9).ValueItems(2).DisplayValue(12)=   "////gICA////////////////////////////////////gICA////////////////AAD/////////"
      Columns(9).ValueItems(2).DisplayValue(13)=   "//+AgID///////////////////////////////////+AgID///////////////8AAP//////////"
      Columns(9).ValueItems(2).DisplayValue(14)=   "/4CAgP///////////////////////////////////4CAgP///////////////wAA////////////"
      Columns(9).ValueItems(2).DisplayValue(15)=   "gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA////////////////AAD/////////////"
      Columns(9).ValueItems(2).DisplayValue(16)=   "//////////////////////////////////////////////////////////8AAP//////////////"
      Columns(9).ValueItems(2).DisplayValue(17)=   "/////////////////////////////////////////////////////////wAA////////////////"
      Columns(9).ValueItems(2).DisplayValue(18)=   "////////////////////////////////////////////////////////AAA="
      Columns(9).ValueItems(2).DisplayValue.vt=   9
      Columns(9).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(9).ValueItems.Count=   3
      Columns(9).Caption=   "Venc."
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).Caption=   "CodFornecedor"
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).Caption=   "Nº de Parcelas"
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).Caption=   "Prazo 1ª Parcela"
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).Caption=   "Prazo de Entrega"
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
      Splits(0)._ColumnProps(1)=   "Column(0).Width=4339"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4260"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=1482"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=1402"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1).AllowSizing=0"
      Splits(0)._ColumnProps(15)=   "Column(1)._ColStyle=74258"
      Splits(0)._ColumnProps(16)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(17)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(18)=   "Column(1).AllowFocus=0"
      Splits(0)._ColumnProps(19)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(20)=   "Column(2).Width=1588"
      Splits(0)._ColumnProps(21)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(2)._WidthInPix=1508"
      Splits(0)._ColumnProps(23)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(24)=   "Column(2)._ColStyle=66066"
      Splits(0)._ColumnProps(25)=   "Column(2).WrapText=1"
      Splits(0)._ColumnProps(26)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(27)=   "Column(3).Width=1588"
      Splits(0)._ColumnProps(28)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(29)=   "Column(3)._WidthInPix=1508"
      Splits(0)._ColumnProps(30)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(31)=   "Column(3)._ColStyle=66066"
      Splits(0)._ColumnProps(32)=   "Column(3).WrapText=1"
      Splits(0)._ColumnProps(33)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(34)=   "Column(4).Width=1773"
      Splits(0)._ColumnProps(35)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(36)=   "Column(4)._WidthInPix=1693"
      Splits(0)._ColumnProps(37)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._ColStyle=66066"
      Splits(0)._ColumnProps(39)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(40)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(41)=   "Column(5).Width=1773"
      Splits(0)._ColumnProps(42)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(5)._WidthInPix=1693"
      Splits(0)._ColumnProps(44)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(45)=   "Column(5)._ColStyle=66066"
      Splits(0)._ColumnProps(46)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(47)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(48)=   "Column(6).Width=1773"
      Splits(0)._ColumnProps(49)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(50)=   "Column(6)._WidthInPix=1693"
      Splits(0)._ColumnProps(51)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(52)=   "Column(6)._ColStyle=66066"
      Splits(0)._ColumnProps(53)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(54)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(55)=   "Column(7).Width=1773"
      Splits(0)._ColumnProps(56)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(57)=   "Column(7)._WidthInPix=1693"
      Splits(0)._ColumnProps(58)=   "Column(7)._EditAlways=0"
      Splits(0)._ColumnProps(59)=   "Column(7)._ColStyle=66066"
      Splits(0)._ColumnProps(60)=   "Column(7).WrapText=1"
      Splits(0)._ColumnProps(61)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(62)=   "Column(8).Width=1085"
      Splits(0)._ColumnProps(63)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(64)=   "Column(8)._WidthInPix=1005"
      Splits(0)._ColumnProps(65)=   "Column(8)._EditAlways=0"
      Splits(0)._ColumnProps(66)=   "Column(8)._ColStyle=66065"
      Splits(0)._ColumnProps(67)=   "Column(8).WrapText=1"
      Splits(0)._ColumnProps(68)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(69)=   "Column(9).Width=1085"
      Splits(0)._ColumnProps(70)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(71)=   "Column(9)._WidthInPix=1005"
      Splits(0)._ColumnProps(72)=   "Column(9)._EditAlways=0"
      Splits(0)._ColumnProps(73)=   "Column(9)._ColStyle=66065"
      Splits(0)._ColumnProps(74)=   "Column(9).WrapText=1"
      Splits(0)._ColumnProps(75)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(76)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(77)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(78)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(79)=   "Column(10)._EditAlways=0"
      Splits(0)._ColumnProps(80)=   "Column(10)._ColStyle=66064"
      Splits(0)._ColumnProps(81)=   "Column(10).Visible=0"
      Splits(0)._ColumnProps(82)=   "Column(10).WrapText=1"
      Splits(0)._ColumnProps(83)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(84)=   "Column(11).Width=1640"
      Splits(0)._ColumnProps(85)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(86)=   "Column(11)._WidthInPix=1561"
      Splits(0)._ColumnProps(87)=   "Column(11)._EditAlways=0"
      Splits(0)._ColumnProps(88)=   "Column(11)._ColStyle=66064"
      Splits(0)._ColumnProps(89)=   "Column(11).WrapText=1"
      Splits(0)._ColumnProps(90)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(91)=   "Column(12).Width=1535"
      Splits(0)._ColumnProps(92)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(93)=   "Column(12)._WidthInPix=1455"
      Splits(0)._ColumnProps(94)=   "Column(12)._EditAlways=0"
      Splits(0)._ColumnProps(95)=   "Column(12)._ColStyle=66064"
      Splits(0)._ColumnProps(96)=   "Column(12).WrapText=1"
      Splits(0)._ColumnProps(97)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(98)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(99)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(100)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(101)=   "Column(13)._EditAlways=0"
      Splits(0)._ColumnProps(102)=   "Column(13)._ColStyle=66064"
      Splits(0)._ColumnProps(103)=   "Column(13).WrapText=1"
      Splits(0)._ColumnProps(104)=   "Column(13).Order=14"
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
      _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=70,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(42)  =   ":id=70,.wraptext=-1,.locked=-1"
      _StyleDefs(43)  =   "Splits(0).Columns(1).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(44)  =   "Splits(0).Columns(1).FooterStyle:id=68,.parent=45"
      _StyleDefs(45)  =   "Splits(0).Columns(1).EditorStyle:id=69,.parent=47"
      _StyleDefs(46)  =   "Splits(0).Columns(2).Style:id=58,.parent=43,.alignment=1"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=55,.parent=44"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=56,.parent=45"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=57,.parent=47"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=78,.parent=43,.alignment=1"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=75,.parent=44"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=76,.parent=45"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=77,.parent=47"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=74,.parent=43,.alignment=1"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=71,.parent=44"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=72,.parent=45"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=73,.parent=47"
      _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=82,.parent=43,.alignment=1"
      _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=79,.parent=44"
      _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=80,.parent=45"
      _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=81,.parent=47"
      _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=86,.parent=43,.alignment=1"
      _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=83,.parent=44"
      _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=84,.parent=45"
      _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=85,.parent=47"
      _StyleDefs(66)  =   "Splits(0).Columns(7).Style:id=90,.parent=43,.alignment=1"
      _StyleDefs(67)  =   "Splits(0).Columns(7).HeadingStyle:id=87,.parent=44"
      _StyleDefs(68)  =   "Splits(0).Columns(7).FooterStyle:id=88,.parent=45"
      _StyleDefs(69)  =   "Splits(0).Columns(7).EditorStyle:id=89,.parent=47"
      _StyleDefs(70)  =   "Splits(0).Columns(8).Style:id=28,.parent=43,.alignment=2"
      _StyleDefs(71)  =   "Splits(0).Columns(8).HeadingStyle:id=25,.parent=44"
      _StyleDefs(72)  =   "Splits(0).Columns(8).FooterStyle:id=26,.parent=45"
      _StyleDefs(73)  =   "Splits(0).Columns(8).EditorStyle:id=27,.parent=47"
      _StyleDefs(74)  =   "Splits(0).Columns(9).Style:id=62,.parent=43,.alignment=2"
      _StyleDefs(75)  =   "Splits(0).Columns(9).HeadingStyle:id=59,.parent=44"
      _StyleDefs(76)  =   "Splits(0).Columns(9).FooterStyle:id=60,.parent=45"
      _StyleDefs(77)  =   "Splits(0).Columns(9).EditorStyle:id=61,.parent=47"
      _StyleDefs(78)  =   "Splits(0).Columns(10).Style:id=16,.parent=43"
      _StyleDefs(79)  =   "Splits(0).Columns(10).HeadingStyle:id=13,.parent=44"
      _StyleDefs(80)  =   "Splits(0).Columns(10).FooterStyle:id=14,.parent=45"
      _StyleDefs(81)  =   "Splits(0).Columns(10).EditorStyle:id=15,.parent=47"
      _StyleDefs(82)  =   "Splits(0).Columns(11).Style:id=20,.parent=43"
      _StyleDefs(83)  =   "Splits(0).Columns(11).HeadingStyle:id=17,.parent=44"
      _StyleDefs(84)  =   "Splits(0).Columns(11).FooterStyle:id=18,.parent=45"
      _StyleDefs(85)  =   "Splits(0).Columns(11).EditorStyle:id=19,.parent=47"
      _StyleDefs(86)  =   "Splits(0).Columns(12).Style:id=32,.parent=43"
      _StyleDefs(87)  =   "Splits(0).Columns(12).HeadingStyle:id=29,.parent=44"
      _StyleDefs(88)  =   "Splits(0).Columns(12).FooterStyle:id=30,.parent=45"
      _StyleDefs(89)  =   "Splits(0).Columns(12).EditorStyle:id=31,.parent=47"
      _StyleDefs(90)  =   "Splits(0).Columns(13).Style:id=24,.parent=43"
      _StyleDefs(91)  =   "Splits(0).Columns(13).HeadingStyle:id=21,.parent=44"
      _StyleDefs(92)  =   "Splits(0).Columns(13).FooterStyle:id=22,.parent=45"
      _StyleDefs(93)  =   "Splits(0).Columns(13).EditorStyle:id=23,.parent=47"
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
   Begin Threed.SSPanel PanPedido 
      Height          =   405
      Left            =   60
      TabIndex        =   0
      Top             =   15
      Width           =   9240
      _Version        =   65536
      _ExtentX        =   16298
      _ExtentY        =   714
      _StockProps     =   15
      ForeColor       =   4210688
      BackColor       =   12632256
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
      Begin VB.Label LblComprador 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0C0C0&
         Caption         =   "Comprador:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   240
         Left            =   3795
         TabIndex        =   4
         Top             =   105
         Width           =   5355
      End
      Begin VB.Label LblPedido 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Pedido Nº:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004000&
         Height          =   225
         Left            =   105
         TabIndex        =   3
         Top             =   90
         Width           =   2370
      End
   End
   Begin TrueDBGrid70.TDBGrid GrdItens 
      Height          =   4230
      Left            =   45
      TabIndex        =   5
      Top             =   720
      Width           =   4200
      _ExtentX        =   7408
      _ExtentY        =   7461
      _LayoutType     =   4
      _RowHeight      =   39
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Material"
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Un."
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
      Columns(2).ValueItems(0).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(2).ValueItems(0).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(2).ValueItems(0).DisplayValue(7)=   "vwAAAAAAAL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(8)=   "v7////+/v78AAAAAAAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(2).ValueItems(0).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/AAAAAAAAAAAAAAAAv7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/vwAAAAAAAL+/vwAAAAAAAL+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(2).ValueItems(0).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v78AAAAAAAC/v7+/v78AAAAAAAC/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/AAAAv7+/v7+/v7+/AAAAAAAA"
      Columns(2).ValueItems(0).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(14)=   "v7+/vwAAAAAAAL+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v78AAAAAAAC/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(2).ValueItems(0).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(2).ValueItems(0).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(0).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(2).ValueItems(0).DisplayValue.vt=   9
      Columns(2).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems(1)._DefaultItem=   0
      Columns(2).ValueItems(1).Value=   "N"
      Columns(2).ValueItems(1).Value.vt=   8
      Columns(2).ValueItems(1).DisplayValue.CLSID=   "{0BE35204-8F91-11CE-9DE3-00AA004BB851}"
      Columns(2).ValueItems(1).DisplayValue(0)=   "bHQAADYFAABCTTYFAAAAAAAANgAAACgAAAAVAAAAFAAAAAEAGAAAAAAAAAUAAAAAAAAAAAAAAAAA"
      Columns(2).ValueItems(1).DisplayValue(1)=   "AAAAAAC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(2)=   "v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(3)=   "v7+/v7+/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(4)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v79/f39/f39/f39/f39/f39/"
      Columns(2).ValueItems(1).DisplayValue(5)=   "f39/f39/f39/f39/f39/f39/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(6)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/"
      Columns(2).ValueItems(1).DisplayValue(7)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(8)=   "v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/"
      Columns(2).ValueItems(1).DisplayValue(9)=   "v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(10)=   "v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/"
      Columns(2).ValueItems(1).DisplayValue(11)=   "v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(12)=   "v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(13)=   "v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/v////7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(14)=   "v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7////+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(15)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v79/f3+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/////v7+/"
      Columns(2).ValueItems(1).DisplayValue(16)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/f39/v7+/v7+/v7+/v7+/AL+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(17)=   "v////7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v39/f7+/v7+/v7+/v7+/vwC/v7+/"
      Columns(2).ValueItems(1).DisplayValue(18)=   "v7+/v7+/v7////////////////////////////////////////////////+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(19)=   "v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(20)=   "v7+/v7+/v7+/AL+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(21)=   "v7+/v7+/v7+/v7+/v7+/vwC/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(22)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v78Av7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/"
      Columns(2).ValueItems(1).DisplayValue(23)=   "v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/v7+/AA=="
      Columns(2).ValueItems(1).DisplayValue.vt=   9
      Columns(2).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(2).ValueItems.Count=   2
      Columns(2).Caption=   "Qtd."
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "CodReduzido"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "CodVencedor"
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Justificativa"
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).Caption=   "ValorCotacao"
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).Locked=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=4498"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=4419"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=74256"
      Splits(0)._ColumnProps(6)=   "Column(0).WrapText=1"
      Splits(0)._ColumnProps(7)=   "Column(0).FetchStyle=1"
      Splits(0)._ColumnProps(8)=   "Column(0).AllowFocus=0"
      Splits(0)._ColumnProps(9)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(10)=   "Column(1).Width=794"
      Splits(0)._ColumnProps(11)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._WidthInPix=714"
      Splits(0)._ColumnProps(13)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(14)=   "Column(1)._ColStyle=66065"
      Splits(0)._ColumnProps(15)=   "Column(1).WrapText=1"
      Splits(0)._ColumnProps(16)=   "Column(1).FetchStyle=1"
      Splits(0)._ColumnProps(17)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(18)=   "Column(2).Width=847"
      Splits(0)._ColumnProps(19)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(2)._WidthInPix=767"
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
      Splits(0)._ColumnProps(36)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(37)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(38)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(39)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(40)=   "Column(4)._ColStyle=66064"
      Splits(0)._ColumnProps(41)=   "Column(4).Visible=0"
      Splits(0)._ColumnProps(42)=   "Column(4).WrapText=1"
      Splits(0)._ColumnProps(43)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(44)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(45)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(46)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(47)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(48)=   "Column(5)._ColStyle=66064"
      Splits(0)._ColumnProps(49)=   "Column(5).Visible=0"
      Splits(0)._ColumnProps(50)=   "Column(5).WrapText=1"
      Splits(0)._ColumnProps(51)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(52)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(53)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(54)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(55)=   "Column(6)._EditAlways=0"
      Splits(0)._ColumnProps(56)=   "Column(6)._ColStyle=66064"
      Splits(0)._ColumnProps(57)=   "Column(6).Visible=0"
      Splits(0)._ColumnProps(58)=   "Column(6).WrapText=1"
      Splits(0)._ColumnProps(59)=   "Column(6).Order=7"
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
      _StyleDefs(41)  =   "Splits(0).Columns(1).Style:id=16,.parent=43,.alignment=2"
      _StyleDefs(42)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=44"
      _StyleDefs(43)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=45"
      _StyleDefs(44)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=47"
      _StyleDefs(45)  =   "Splits(0).Columns(2).Style:id=70,.parent=43,.alignment=1,.valignment=2"
      _StyleDefs(46)  =   ":id=70,.wraptext=-1,.locked=-1"
      _StyleDefs(47)  =   "Splits(0).Columns(2).HeadingStyle:id=67,.parent=44,.alignment=2"
      _StyleDefs(48)  =   "Splits(0).Columns(2).FooterStyle:id=68,.parent=45"
      _StyleDefs(49)  =   "Splits(0).Columns(2).EditorStyle:id=69,.parent=47"
      _StyleDefs(50)  =   "Splits(0).Columns(3).Style:id=20,.parent=43"
      _StyleDefs(51)  =   "Splits(0).Columns(3).HeadingStyle:id=17,.parent=44"
      _StyleDefs(52)  =   "Splits(0).Columns(3).FooterStyle:id=18,.parent=45"
      _StyleDefs(53)  =   "Splits(0).Columns(3).EditorStyle:id=19,.parent=47"
      _StyleDefs(54)  =   "Splits(0).Columns(4).Style:id=24,.parent=43"
      _StyleDefs(55)  =   "Splits(0).Columns(4).HeadingStyle:id=21,.parent=44"
      _StyleDefs(56)  =   "Splits(0).Columns(4).FooterStyle:id=22,.parent=45"
      _StyleDefs(57)  =   "Splits(0).Columns(4).EditorStyle:id=23,.parent=47"
      _StyleDefs(58)  =   "Splits(0).Columns(5).Style:id=28,.parent=43"
      _StyleDefs(59)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=44"
      _StyleDefs(60)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=45"
      _StyleDefs(61)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=47"
      _StyleDefs(62)  =   "Splits(0).Columns(6).Style:id=32,.parent=43"
      _StyleDefs(63)  =   "Splits(0).Columns(6).HeadingStyle:id=29,.parent=44"
      _StyleDefs(64)  =   "Splits(0).Columns(6).FooterStyle:id=30,.parent=45"
      _StyleDefs(65)  =   "Splits(0).Columns(6).EditorStyle:id=31,.parent=47"
      _StyleDefs(66)  =   "Named:id=33:Normal"
      _StyleDefs(67)  =   ":id=33,.parent=0"
      _StyleDefs(68)  =   "Named:id=34:Heading"
      _StyleDefs(69)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(70)  =   ":id=34,.wraptext=-1"
      _StyleDefs(71)  =   "Named:id=35:Footing"
      _StyleDefs(72)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(73)  =   "Named:id=36:Selected"
      _StyleDefs(74)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(75)  =   "Named:id=37:Caption"
      _StyleDefs(76)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(77)  =   "Named:id=38:HighlightRow"
      _StyleDefs(78)  =   ":id=38,.parent=33,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
      _StyleDefs(79)  =   "Named:id=39:EvenRow"
      _StyleDefs(80)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(81)  =   "Named:id=40:OddRow"
      _StyleDefs(82)  =   ":id=40,.parent=33"
      _StyleDefs(83)  =   "Named:id=41:RecordSelector"
      _StyleDefs(84)  =   ":id=41,.parent=34"
      _StyleDefs(85)  =   "Named:id=42:FilterBar"
      _StyleDefs(86)  =   ":id=42,.parent=33"
   End
   Begin VB.Label LblItens 
      Caption         =   "Itens:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   330
      Left            =   60
      TabIndex        =   2
      Top             =   450
      Width           =   1095
   End
   Begin VB.Label LblCotacoes 
      Caption         =   "Cotações:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   330
      Left            =   4335
      TabIndex        =   1
      Top             =   420
      Width           =   2880
   End
End
Attribute VB_Name = "TelaVencedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim VFV_ITENS As New XArray       'Vetor do grid de Itens que deverão ser definidos os vencedores
Dim VFV_COTACOES As New XArray    'Vetor do grid de Cotações que conterá os fornecedores que cotaram e os vencedores

Private Sub CmdDesisteJustificativa_Click()
    PanJustificativa.Visible = False
    CmdMenorPreco.Enabled = True
    CmdJustificativa.Enabled = True
    CmdGravar.Enabled = True
    CmdSair.Enabled = True
End Sub
Sub subEnviarEmailCotacao() '(XLT_STATUS As String)
  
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
  
  'Pegando o Email dos Destinatários (Autorizadores)
  XLT_EMAIL = ""
  
'  SubQOpenRecordset XLO_RECORDSET, "SELECT func_tx_nome, func_tx_email FROM " & _
'        "Funcionarios WHERE func_cd_Operador in (SELECT func_cd_Operador FROM " & _
'        "Habilitacoes WHERE roti_tx_Programa = 'FrmPedidos' AND roti_tx_ordem = '4' " & _
'        "AND habi_bl_Habilitado = 'S')", Estatico


'  While Not XLO_RECORDSET.EOF
'      If IsNull(XLO_RECORDSET!func_tx_Email) Then
'         MsgBox "O e-mail de " & XLO_RECORDSET!func_tx_nome & " não está cadastrado." & _
'         " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois gravar os vencedores novamente!!", vbCritical, "ATENÇÃO"
'         Me.MousePointer = vbDefault
'         XLO_RECORDSET.Close
'         Exit Sub
'      Else
'         XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
'      End If
'      XLO_RECORDSET.MoveNext
'  Wend
'  XLO_RECORDSET.Close

'   SubQOpenRecordset XLO_RECORDSET, "SELECT DISTINCT Gestor.func_tx_Email func_tx_EmailGestor, Gestor.func_tx_Nome func_tx_NomeGestor, Diretor.func_tx_Email func_tx_EmailDiretor, Diretor.func_tx_Nome func_tx_NomeDiretor FROM Pedidos " & _
'         "INNER JOIN ItensSolicitacoes ON ItensSolicitacoes.pedi_cd_Pedido = Pedidos.pedi_cd_Pedido " & _
'         "INNER JOIN Solicitacoes ON Solicitacoes.soli_cd_codigo = ItensSolicitacoes.soli_cd_Codigo " & _
'         "INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Solicitacoes.cere_cd_Pcr " & _
'         "LEFT JOIN Funcionarios Gestor ON CentroResultados.func_cd_gestor = Gestor.func_cd_Operador " & _
'         "LEFT JOIN Funcionarios Diretor ON CentroResultados.func_cd_diretor = Diretor.func_cd_Operador " & _
'         " Where Pedidos.pedi_cd_Pedido = " & CStr(Chave) & "", Estatico
         
    XLT_SQL = "SELECT Funcionarios.func_tx_Nome, Funcionarios.func_tx_Email FROM Funcionarios " & _
              " INNER JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = Funcionarios.cere_cd_Pcr " & _
              " INNER JOIN Habilitacoes  ON Habilitacoes.func_cd_Operador = Funcionarios.func_cd_Operador " & _
              " WHERE Habilitacoes.habi_bl_Habilitado = 'S' AND Habilitacoes.roti_tx_Ordem = 4 AND Habilitacoes.roti_tx_Programa = 'FrmPedidos' AND CentroResultados.empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_RECORDSET, XLT_SQL, Estatico
    
    While Not XLO_RECORDSET.EOF
        If IsNull(XLO_RECORDSET!func_tx_Email) Then
            MsgBox "O e-mail do diretor não está cadastrado." & _
            " O e-mail não pôde ser enviado. " + Chr(13) + " Favor cadastrar e depois gravar os vencedores novamente!!", vbCritical, "ATENÇÃO"
            Me.MousePointer = vbDefault
            XLO_RECORDSET.Close
            Exit Sub
        Else
            XLT_EMAIL = XLT_EMAIL + XLO_RECORDSET!func_tx_Email + ";"
        End If
        XLO_RECORDSET.MoveNext
  Wend
  XLO_RECORDSET.Close
  
  'Pegando o Email do Solicitante
  SubQOpenRecordset XLO_RECORDSET, "SELECT func_tx_nome, func_tx_email FROM " & _
        "Funcionarios WHERE func_cd_Operador in (SELECT func_cd_solicitante " & _
        " FROM Solicitacoes WHERE soli_cd_codigo in (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensSolicitacoes WHERE pedi_cd_pedido = " & CStr(Chave) & "))", Estatico
  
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
  
  'Pegando as solicitações que fazem parte do recebimento
  Dim XLT_SOLICITACAO As String
  
  XLT_SOLICITACAO = ""
  
  SubQOpenRecordset XLO_RECORDSET, "SELECT soli_cd_codigo " & _
        " FROM Solicitacoes WHERE soli_cd_codigo IN (SELECT DISTINCT soli_cd_codigo  " & _
        " FROM ItensSolicitacoes WHERE pedi_cd_pedido = " & CStr(Chave) & ")", Estatico
  
  While Not XLO_RECORDSET.EOF
     XLT_SOLICITACAO = XLT_SOLICITACAO + CStr(XLO_RECORDSET!soli_cd_Codigo) + ","
     XLO_RECORDSET.MoveNext
  Wend
  
  XLT_SOLICITACAO = Left(XLT_SOLICITACAO, Len(XLT_SOLICITACAO) - 1)
  XLO_RECORDSET.Close
  
  
  With FrmEnviarEmail
            .Servidor = XLT_SERVIDOR
            .Porta = XLT_PORTA
            .Assunto = "PEDIDO DE COTAÇÃO nº " & Chave
            .Mensagem = "Status: Definidos Vencedores . Atenção Gestor, o processo de cotação já foi concluído. Favor aprovar o pedido de cotação nº " & Chave & " que possuem as solicitações nº: " & XLT_SOLICITACAO
            .Destinatario = XLT_EMAIL
            .Remetente = XLT_REMETENTE
            .Show vbModal
  End With
  
  Me.MousePointer = vbDefault

End Sub

Private Sub CmdDesmarcar_Click()
    Dim XLO_CHECK As ADODB.Recordset
    Dim XLL_PRIMEIRO As Boolean
    
    If MsgBox("Deseja desmarcar vencedores e retornar ao Status de Cotações Cadastradas?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
        GrdItens.MoveFirst
        Do While Not GrdItens.EOF
            SubQOpenRecordset XLO_CHECK, "SELECT * FROM CotacoesFornecedores WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " ORDER BY cofo_vl_valor", Dinamico
            XLL_PRIMEIRO = True
            Do While Not XLO_CHECK.EOF
                If XLL_PRIMEIRO Then
                    XLO_CHECK!cofo_tx_vencedor = "N"
                    XLL_PRIMEIRO = False
                    GrdItens.Columns("CodVencedor") = Null
                Else
                    XLO_CHECK!cofo_tx_vencedor = "N"
                End If
                XLO_CHECK.Update
                XLO_CHECK.MoveNext
            Loop
            XLO_CHECK.Close
            GrdItens.MoveNext
        Loop
        GrdItens.MoveFirst
    End If
End Sub

Private Sub CmdGravaJustificativa_Click()
    GrdItens.Columns("Justificativa") = TxtJustificativa.Text
    Call CmdDesisteJustificativa_Click
End Sub


Private Sub CmdGravar_Click()
    Dim XLT_PENDENCIA As String
    Dim XLT_TEMCOTACAO As String
    Dim XLT_SQL As String
    Dim XLO_CHECK As Object
    Dim XLT_SERVIDOR As String
    Dim XLT_PORTA As String
    Dim XLT_REMETENTE As String

    
    XLT_PENDENCIA = "S10"
    XLT_TEMCOTACAO = "N"
    Conexao.BeginTrans
    GrdItens.MoveFirst
    Do While Not GrdItens.EOF
        XLT_SQL = "UPDATE CotacoesFornecedores  SET cofo_tx_Vencedor = 'N', cofo_me_Justificativa = '' WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido")
        Conexao.Execute XLT_SQL
        If ((GrdItens.Columns("CodVencedor") = "") Or (GrdItens.Columns("CodVencedor") <> "" And GrdItens.Columns("ValorCotacao") = "0,00")) Then
            XLT_PENDENCIA = "S09"
        Else
            XLT_TEMCOTACAO = "S"
            XLT_SQL = "UPDATE CotacoesFornecedores  SET cofo_tx_Vencedor = 'S', cofo_me_Justificativa = '" & GrdItens.Columns("Justificativa") & "', cofo_vl_valor = " & Replace(Replace(GrdItens.Columns("ValorCotacao"), ".", ""), ",", ".") & " WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND focl_cd_fornCli = " & GrdItens.Columns("CodVencedor")
            Conexao.Execute XLT_SQL
        End If
        GrdItens.MoveNext
    Loop
    If XLT_TEMCOTACAO = "N" Then
        XLT_PENDENCIA = "S08"
    End If
    'Gravar o Status nos itens
    XLT_SQL = "UPDATE ItensSolicitacoes SET itso_tx_Status = '" & XLT_PENDENCIA & "' WHERE pedi_cd_Pedido = " & CStr(Chave)
    Conexao.Execute XLT_SQL
    'Atualizando Status da Solicitação
    SubQOpenRecordset XLO_CHECK, "SELECT * FROM ItensSolicitacoes WHERE pedi_cd_Pedido = " & CStr(Chave), Estatico
    Do While Not XLO_CHECK.EOF
        XLT_SQL = "UPDATE Solicitacoes SET soli_tx_Status = '" & XLT_PENDENCIA & "' WHERE soli_cd_Codigo = " & XLO_CHECK!soli_cd_Codigo
        Conexao.Execute XLT_SQL
        XLO_CHECK.MoveNext
    Loop
    XLO_CHECK.Close
    
    'Atualizando Status do Pedido
    XLT_SQL = "UPDATE Pedidos SET pedi_tx_Status = '" & XLT_PENDENCIA & "' WHERE pedi_cd_Pedido = " & CStr(Chave)
    Conexao.Execute XLT_SQL
    
    Conexao.CommitTrans
    
    Unload Me
    
    If XGB_EMAIL Then
        Call subEnviarEmailCotacao
    End If
    
    
End Sub

Private Sub CmdJustificativa_Click()
    PanJustificativa.Visible = True
    TxtJustificativa.Text = GrdItens.Columns("Justificativa")
    CmdMenorPreco.Enabled = False
    CmdJustificativa.Enabled = False
    CmdGravar.Enabled = False
    CmdSair.Enabled = False
    TxtJustificativa.SetFocus
End Sub

Private Sub CmdMenorPreco_Click()
    Dim XLO_CHECK As ADODB.Recordset
    Dim XLL_PRIMEIRO As Boolean
    Dim XLT_SQL As String
    
    
    If MsgBox("Deseja definir os vencedores pelo menor preço?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
        GrdItens.MoveFirst
        Do While Not GrdItens.EOF
        
            XLT_SQL = "SELECT CotacoesFornecedores.*," & _
                        "(CASE " & _
                            "WHEN CotacoesFornecedores.cofo_nr_PercDesconto >= 0 AND CotacoesFornecedores.cofo_nr_PercDescontoCompra >=0 THEN (CotacoesFornecedores.cofo_vl_valor * (1 - (CotacoesFornecedores.cofo_nr_PercDesconto / 100)) * (1 - (CotacoesFornecedores.cofo_nr_PercDescontoCompra / 100))) " & _
                            "WHEN CotacoesFornecedores.cofo_nr_PercDesconto >= 0 AND CotacoesFornecedores.cofo_nr_PercDescontoCompra IS NULL THEN CotacoesFornecedores.cofo_vl_valor * (1 - (CotacoesFornecedores.cofo_nr_PercDesconto / 100)) " & _
                            "WHEN CotacoesFornecedores.cofo_nr_PercDesconto IS NULL AND CotacoesFornecedores.cofo_nr_PercDescontoCompra >=0 THEN CotacoesFornecedores.cofo_vl_valor * (1 - (CotacoesFornecedores.cofo_nr_PercDescontoCompra / 100)) " & _
                            "ELSE CotacoesFornecedores.cofo_vl_valor " & _
                        "END) liquidoReal " & _
                       "FROM CotacoesFornecedores WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND cofo_vl_valor <> 0 " & " ORDER BY liquidoReal"
                      
            SubQOpenRecordset XLO_CHECK, XLT_SQL, Dinamico
            XLL_PRIMEIRO = True
            Do While Not XLO_CHECK.EOF
                If XLL_PRIMEIRO Then
                    XLO_CHECK!cofo_tx_vencedor = "S"
                    XLL_PRIMEIRO = False
                    GrdItens.Columns("CodVencedor") = XLO_CHECK!focl_cd_FornCli
                    GrdItens.Columns("ValorCotacao") = XLO_CHECK!cofo_vl_Valor
                    'GrdItens.Columns("ValorCotacao") = XLO_CHECK!liquidoReal
                Else
                    XLO_CHECK!cofo_tx_vencedor = "N"
                End If
                XLO_CHECK.Update
                XLO_CHECK.MoveNext
            Loop
            XLO_CHECK.Close
            GrdItens.MoveNext
        Loop
        GrdItens.MoveFirst
    End If
    
'    If MsgBox("Deseja definir os vencedores pelo menor preço?", vbQuestion + vbYesNo, "ATENÇÃO") = vbYes Then
'        GrdItens.MoveFirstdItens.EOF
'        Do While Not Gr
'            subQOpenRecordset XLO_CHECK, "SELECT * FROM CotacoesFornecedores WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " ORDER BY cofo_vl_valor", Dinamico
'            XLL_PRIMEIRO = True
'            Do While Not XLO_CHECK.EOF
'                If XLL_PRIMEIRO Then
'                    XLO_CHECK!cofo_tx_vencedor = "S"
'                    XLL_PRIMEIRO = False
'                    GrdItens.Columns("CodVencedor") = XLO_CHECK!focl_cd_FornCli
'                Else
'                    XLO_CHECK!cofo_tx_vencedor = "N"
'                End If
'                XLO_CHECK.Update
'                XLO_CHECK.MoveNext
'            Loop
'            XLO_CHECK.Close
'            GrdItens.MoveNext
'        Loop
'        GrdItens.MoveFirst
'    End If
End Sub


Private Sub CmdSair_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    Dim XLT_SQL As String
    Dim XLO_CHECK As Object
    
    XLT_SQL = "SELECT DISTINCT CotacoesFornecedores.pedi_cd_Pedido, CotacoesFornecedores.mate_cd_Reduzido, CotacoesFornecedores.cofo_cd_UnidadeFornecimento, CotacoesFornecedores.cofo_nr_Quantidade, Materiais.mate_tx_NomeBase, '' AS cofo_vl_valor FROM Materiais INNER JOIN CotacoesFornecedores ON Materiais.mate_cd_Reduzido = CotacoesFornecedores.mate_cd_Reduzido WHERE pedi_cd_Pedido = " & Str(Chave) & " ORDER BY Materiais.mate_tx_NomeBase"
    subCarregaVetor XLT_SQL, Array("mate_tx_nomebase", "cofo_cd_UnidadeFornecimento", _
                                         "cofo_nr_Quantidade", "mate_cd_reduzido", "", "", ""), _
                    VFV_ITENS, GrdItens

    GrdItens.MoveFirst
    'Definir Vencedores e Justificativa gravadas
    Do While Not GrdItens.EOF
        SubQOpenRecordset XLO_CHECK, "SELECT * FROM CotacoesFornecedores WHERE pedi_cd_Pedido = " & CStr(Chave) & " AND mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND cofo_tx_Vencedor = 'S'", Estatico
        If Not XLO_CHECK.EOF Then
            GrdItens.Columns("CodVencedor") = XLO_CHECK!focl_cd_FornCli
            GrdItens.Columns("Justificativa") = FunNulo(XLO_CHECK!cofo_me_Justificativa)
            GrdItens.Columns("ValorCotacao") = XLO_CHECK!cofo_vl_Valor
        End If
        XLO_CHECK.Close
        
        GrdItens.MoveNext
    Loop
    GrdItens.MoveFirst
    GrdItens.SetFocus
End Sub

Private Sub Form_Load()
    'Ajustar a Tela à resolução do monitor
'    TelaVencedores.Top = Int(Resolucaoy - TelaVencedores.Height) / 2
'    TelaVencedores.Left = Int(ResolucaoX - TelaVencedores.Width) / 2
    
    TelaVencedores.Top = 1000
    TelaVencedores.Height = Resolucaoy - 1380
    TelaVencedores.Width = ResolucaoX - 30
    TelaVencedores.Left = 5
    TelaVencedores.GrdItens.Height = TelaVencedores.Height - TelaVencedores.GrdItens.Top - TelaVencedores.PanBotoes.Height - 500
    TelaVencedores.GrdCotacao.Height = TelaVencedores.GrdItens.Height
    TelaVencedores.GrdCotacao.Width = TelaVencedores.Width - TelaVencedores.GrdCotacao.Left - 200
    TelaVencedores.PanBotoes.Top = TelaVencedores.GrdItens.Top + TelaVencedores.GrdItens.Height + 50
    TelaVencedores.PanBotoes.Left = 75 + (TelaVencedores.Width - TelaVencedores.PanBotoes.Width) / 2
    TelaVencedores.PanPedido.Left = 75 + (TelaVencedores.Width - TelaVencedores.PanPedido.Width) / 2
    
    
    LblPedido.Caption = "Pedido Nº: " & CStr(Chave)
End Sub


Private Sub GrdCotacao_DblClick()
    Dim XLV_INDICE As Variant
    Dim XLL_X As Integer
    
    GrdItens.Columns("CodVencedor") = GrdCotacao.Columns("CodFornecedor")
    GrdItens.Columns("ValorCotacao") = GrdCotacao.Columns("Cotação")
    XLV_INDICE = GrdCotacao.RowBookmark(GrdCotacao.row)
    For XLL_X = 0 To VFV_COTACOES.UpperBound(1)
        If XLV_INDICE = XLL_X Then
            subSetaVal VFV_COTACOES, XLL_X, 9, "S"
    '        GrdItens.Columns("CodVencedor") = VFV_COTACOES(XLL_X, 4)
        Else
            subSetaVal VFV_COTACOES, XLL_X, 9, "N"
        End If
    Next
    GrdCotacao.ReBind
End Sub



Private Sub GrdItens_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    Dim XLT_SQL As String
    Dim XLL_X As Integer
    Dim XLS_MENORVALOR As Single
    Dim XLL_INDICE As Integer

    If GrdItens.Columns("CodReduzido") <> "" Then
'        XLT_SQL = "SELECT CotacoesFornecedores.*, FornClientes.focl_tx_RazaoSocial," & _
'        " CotacoesFornecedores.cofo_nr_Quantidade * CotacoesFornecedores.cofo_vl_valor * (1 - (CotacoesFornecedores.cofo_nr_PercDesconto / 100)) total," & _
'        " CotacoesFornecedores.cofo_vl_valor * (1 - (CotacoesFornecedores.cofo_nr_PercDesconto / 100)) valorLiquido" & _
'        " FROM CotacoesFornecedores LEFT JOIN FornClientes ON CotacoesFornecedores.focl_cd_FornCli = FornClientes.focl_cd_FornCli WHERE mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND pedi_cd_Pedido = " & CStr(Chave) & " AND cofo_vl_Valor <> 0 " & " ORDER BY focl_tx_RazaoSocial"
        
        XLT_SQL = "SELECT * FROM ConsCOMCotacoesFornecedores WHERE mate_cd_Reduzido = " & GrdItens.Columns("CodReduzido") & " AND pedi_cd_Pedido = " & CStr(Chave) & " AND cofo_vl_Valor <> 0 " & " ORDER BY focl_tx_RazaoSocial"
        
        
        subCarregaVetor XLT_SQL, Array("focl_tx_RazaoSocial", "cofo_vl_Valor", "cofo_nr_PercDesconto", "valorLiquido", "totalLiquido", "descontoPedido", _
                                             "liquidoReal", "totalReal", "", "", "focl_cd_FornCli", "cofo_nr_Parcelas", "cofo_nr_PrazoParcela1", "cofo_nr_PrazoEntrega"), _
                        VFV_COTACOES, GrdCotacao
    
        GrdCotacao.MoveFirst
        'Definir o menor preço e definir vencedor
        XLS_MENORVALOR = VFV_COTACOES(0, 7)
        XLL_INDICE = 0
        For XLL_X = 0 To VFV_COTACOES.UpperBound(1)
            If VFV_COTACOES(XLL_X, 7) < XLS_MENORVALOR Then
                XLS_MENORVALOR = VFV_COTACOES(XLL_X, 7)
                XLL_INDICE = XLL_X
            End If
            subSetaVal VFV_COTACOES, XLL_X, 8, "N"
            subSetaVal VFV_COTACOES, XLL_X, 9, "N"
            If VFV_COTACOES(XLL_X, 10) = GrdItens.Columns("CodVencedor") Then
                subSetaVal VFV_COTACOES, XLL_X, 9, "S"
            End If
        Next
        subSetaVal VFV_COTACOES, XLL_INDICE, 8, "S"
        GrdCotacao.ReBind
    End If
End Sub


