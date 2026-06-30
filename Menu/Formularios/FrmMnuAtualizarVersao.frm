VERSION 5.00
Begin VB.Form FrmMnuAtualizarVersao 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   6780
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6780
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton CmdOk 
      Caption         =   "&Atualizar"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   6300
      Width           =   1935
   End
   Begin VB.CommandButton CmdCancel 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   2550
      TabIndex        =   2
      Top             =   6300
      Width           =   1935
   End
   Begin VB.ListBox ListaSistema 
      Height          =   5100
      Left            =   120
      Sorted          =   -1  'True
      Style           =   1  'Checkbox
      TabIndex        =   1
      Top             =   570
      Width           =   4395
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   "ATUALIZAR VERSÃO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   345
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   4425
   End
End
Attribute VB_Name = "FrmMnuAtualizarVersao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Programa(1 To 5) As String
Private Sub Form_Load()
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    AnalisaPasta ("F:\Integrado\" + CaminhoOracle + "\")
End Sub
Private Sub AnalisaPasta(Diretorio As String)
'    Dim PastasSistema As New FileSystemObject
'    Dim BuscaPasta, SubPastas, Pasta As Folder
'    Set BuscaPasta = PastasSistema.GetFolder(Diretorio)
'    Set SubPastas = BuscaPasta.SubFolders
'    '****************************************************************************************************************************
'    ListaSistema.Clear
'    For Each Pasta In SubPastas
'        Caminho = UCase(Pasta.Path)
'        Programa = ""
'        For A = Len(Caminho) To 1 Step -1
'            If Mid(Caminho, A, 1) = "\" Then Exit For
'            Programa = Mid(Caminho, A, 1) + Programa
'        Next A
'        If ArquivExiste(Caminho + "\" + Programa + ".Exe") Then
'           ListaSistema.AddItem (Programa)
'        End If
'    Next
    Programa(1) = UCase("Menu")
    Programa(2) = UCase("Caf")
    Programa(3) = UCase("Sped")
    Programa(4) = UCase("Contabil")
    Programa(5) = UCase("Livro")
    For i = 1 To 5
        If ArquivExiste(Diretorio + Programa(i) + ".Exe") Then
            ListaSistema.AddItem (CStr(Programa(i)))
        End If
    Next
End Sub
Private Sub CmdOk_Click()
'    For A = 0 To ListaSistema.ListCount - 1
'        If ListaSistema.Selected(A) = True Then
'            SQL = "DELETE MnuAtualiza WHERE Sistema = " + AspTip + ListaSistema.List(A) + AspTip
'            AbreTabela.SqlSELECT (SQL)
'        End If
'    Next A
'    Unload Me
    If PLstCount(ListaSistema) = 0 Then
       Me.Hide
       MsgBox "Selecione pelo menos um Módulo", vbInformation, "Atenção !!!"
       Me.Show
       Exit Sub
    End If
    Dim Tempo As Long
    Dim AtualizaMenu As Integer
    Screen.MousePointer = vbHourglass
    Open "C:\Linner\Sto1.Bat" For Output As #1
    For A = 0 To ListaSistema.ListCount - 1
        If ListaSistema.Selected(A) = True Then
            If ListaSistema.List(A) = "CAF" Then
                Print #1, UCase("DEL C:\Integrado\" + CaminhoOracle + "\Caf.Exe")
                Print #1, UCase("COPY F:\Integrado\" + CaminhoOracle + "\Caf.Exe C:\Integrado\" + CaminhoOracle + "\Caf.Exe")
                Tempo = Tempo + 1500
            End If
            If ListaSistema.List(A) = "SPED" Then
                Print #1, UCase("DEL C:\Integrado\" + CaminhoOracle + "\Sped.Exe")
                Print #1, UCase("COPY F:\Integrado\" + CaminhoOracle + "\Sped.Exe C:\Integrado\" + CaminhoOracle + "\Sped.Exe")
                Tempo = Tempo + 1500
            End If
            If ListaSistema.List(A) = "CONTABIL" Then
                Print #1, UCase("DEL C:\Integrado\" + CaminhoOracle + "\Contabil.Exe")
                Print #1, UCase("COPY F:\Integrado\" + CaminhoOracle + "\Contabil.Exe C:\Integrado\" + CaminhoOracle + "\Contabil.Exe")
                Tempo = Tempo + 1500
            End If
            If ListaSistema.List(A) = "LIVRO" Then
                Print #1, UCase("DEL C:\Integrado\" + CaminhoOracle + "\Livro.Exe")
                Print #1, UCase("COPY F:\Integrado\" + CaminhoOracle + "\Livro.Exe C:\Integrado\" + CaminhoOracle + "\Livro.Exe")
                Tempo = Tempo + 1500
            End If
            If ListaSistema.List(A) = "MENU" Then
                AtualizaMenu = AtualizaMenu + 1
            End If
        End If
    Next A
    Close #1
    If (Tempo <> 0) Then
        RetVal = Shell("C:\Linner\Sto1.Bat", vbHide)
        Sleep (Tempo)
        MsgBox "Atualizado Com Sucesso!", vbInformation, "Atenção ! ! !"
    End If
    Screen.MousePointer = 0
    '********************************************************************
    If (AtualizaMenu = 1) Then
        Ms = MCenterSt("ATENÇÃO " + Usuariooracle, 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("Para Atualizar o Menu ", 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("Localize pelo EXPLORER o arquivo", 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt(UCase("       C:\Atualiza.Bat"), 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("e execute-o com um duplo click", 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("ou Click no Atalho do seu DeskTop", 50) + Chr(13) + Chr(13)
        Ms = Ms + MCenterSt("       Obrigado !!!", 50)
        MsgBox UCase(Ms), vbExclamation, "Atenção ! ! !"
        '**********************************************************************************
        Arq = "C:\Atualiza.Bat"
        Open Arq For Output As #1
        Print #1, UCase("CLS")
        Print #1, UCase("C: ")
        Print #1, UCase("CD \")
        Print #1, UCase("MD Integrado")
        Print #1, UCase("CD Integrado")
        Print #1, UCase("MD " + CaminhoOracle)
        Print #1, UCase("CLS")
        Print #1, UCase("C: ")
        Print #1, UCase("CD \")
        Print #1, UCase("CD Integrado")
        Print #1, UCase("COPY F:\INTEGRADO\" + CaminhoOracle + "\Menu.Exe C:\INTEGRADO\" + CaminhoOracle + "\Menu.Exe")
        '**********************************************************************************
        End
    End If
    Unload Me
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub




