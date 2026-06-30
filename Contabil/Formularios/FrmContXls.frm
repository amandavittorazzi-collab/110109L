VERSION 5.00
Begin VB.Form FrmContXls 
   Caption         =   "Form1"
   ClientHeight    =   3135
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3135
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   675
      Left            =   810
      TabIndex        =   0
      Top             =   780
      Width           =   1995
   End
End
Attribute VB_Name = "FrmContXls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
'Vá até Project > References e habilite a opção Microsoft Excel XX Object Library no para o ofice 2003 use o Microsoft Excel 11 Object Library.

Dim xl As New Excel.Application
Dim xlw As Excel.Workbook

'Abrir o arquivo do Excel

Set xlw = xl.Workbooks.Open("D:\_Transmissão\Skype\sergio.xls")

' definir qual a planilha de trabalho

xlw.Sheets("Plan1").Select

'Exibe o conteúdo da célula na posição 2,3

' variavel = xlw.Application.Cells(2, 3).Value

'MsgBox xlw.Application.Cells(2, 3).Value


'for lin=0 to









' Fechar a planilha sem salvar alterações

' Para salvar mude False para True

xlw.Close False

' Liberamos a memória

Set xlw = Nothing

Set xl = Nothing
End Sub
