VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmMudaMes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Mudar Mês"
   ClientHeight    =   1515
   ClientLeft      =   1740
   ClientTop       =   2760
   ClientWidth     =   3285
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmMudaMes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1515
   ScaleWidth      =   3285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   75
      Left            =   0
      TabIndex        =   4
      Top             =   780
      Width           =   3315
   End
   Begin VB.CommandButton CmdConfirma 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   420
      TabIndex        =   1
      Top             =   1020
      Width           =   1095
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   1920
      TabIndex        =   0
      Top             =   1020
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker DTPData 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "dd/MM/yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1046
         SubFormatType   =   3
      EndProperty
      Height          =   315
      Left            =   1860
      TabIndex        =   2
      Top             =   180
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
      CustomFormat    =   "MM/yyyy"
      DateIsNull      =   -1  'True
      Format          =   24576003
      CurrentDate     =   37460
   End
   Begin VB.Label LblMA 
      Alignment       =   1  'Right Justify
      Caption         =   "Mudar para mês / ano:"
      Height          =   195
      Left            =   180
      TabIndex        =   3
      Top             =   300
      Width           =   1635
   End
End
Attribute VB_Name = "FrmMudaMes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdCancelar_Click()
  Unload Me
End Sub

Private Sub CmdConfirma_Click()
Dim XLD_Data As Date
Dim XLO_RsMes As adodb.Recordset
  
  XLD_Data = Format(DTPData.Value, "MM/YYYY")
  SubQOpenRecordset XLO_RsMes, _
      "SELECT * From Fechamento " & _
      "WHERE   fech_dt_mes = " & FunNuloData(XLD_Data, NomeSgbd), Dinamico
      
  If XLO_RsMes.EOF Then
    If MsgBox("Este Mes não existe. Deseja Criar? " & Format(DTPData.Value, "MM/YYYY"), vbYesNo, "Abrindo Mês Contábil") = 6 Then
      Conexao.Execute _
        "INSERT INTO Fechamento (fech_dt_Mes, fech_tx_Status) " & _
        "values( " & FunNuloData(XLD_Data, NomeSgbd) & ",'A')"
      'seta a data atual para a nova data
      XGD_MESATUAL = XLD_Data
    End If
  Else
    XGD_MESATUAL = XLD_Data
  End If
  MdiPrincipal.Caption = "QualiCont - Mês Contabil Atual: " & Format(XGD_MESATUAL, "MM/YYYY")
  Unload Me
End Sub

Private Sub Form_Load()
  DTPData.Value = XGD_MESATUAL
End Sub
