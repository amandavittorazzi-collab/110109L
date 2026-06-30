Attribute VB_Name = "Modulo_Status"
Dim ControlFontSize(999) As Double
Dim ControlHeight(999) As Double
Dim ControlLeft(999) As Double
Dim ControlOkSize As Boolean
Dim ControlTimerStart As Double
Dim ControlTop(999) As Double
Dim ControlWidth(999) As Double
Global ControlForm As Form
Global ControlFormOk As Boolean
Global ControlFormSize As Boolean
Global vEmpRetorno As String
Function ReSizePosition(Forms As Form)
    Set ControlForm = Forms
    ControlFormOk = True
    '*********************************************************************************************************************************
    ControlHeight(0) = 0
    ControlWidth(0) = 0
    ControlOkSize = False
    ControlFormSize = False
    '*********************************************************************************************************************************
    Forms.Height = 6885
    Forms.Width = 11595
    '*********************************************************************************************************************************
    ControlHeight(0) = 6885
    ControlWidth(0) = 11595
    '****************************************************************************************************************************
  '  Forms.Move (MDIForm1.Width - ControlWidth(0)) / 2 - (MDIForm1.Width * 0.0035), (MDIForm1.Height - ControlHeight(0)) / 2 - (MDIForm1.Picture1.Height + MDIForm1.StatusBar1.Height)
     Forms.Move (MDIForm1.Width - ControlWidth(0)) / 2 - 100, (MDIForm1.Height - ControlHeight(0)) / 2 - 950
    '*********************************************************************************************************************************
    On Error Resume Next
    Dim Controle As Control
    '****************************************************************************************************************************
    A = 0
    '****************************************************************************************************************************
    For Each Controle In Forms
        ControlGridTxtOK = True
        If Controle.Tag <> "NoResize" Then
            A = A + 1
            ControlLeft(A) = Controle.Left
            ControlTop(A) = Controle.Top
            ControlHeight(A) = Controle.Height
            ControlWidth(A) = Controle.Width
            ControlFontSize(A) = Controle.FontSize
        End If
    Next
    '*********************************************************************************************************************************
End Function
Function ReSizeTest(Forms As Form) As Boolean
    ReSizeTest = False
    If Forms.WindowState = 1 Then Exit Function
    If ControlOkSize = True Then Exit Function
    If ControlHeight(0) = 0 Or ControlWidth(0) = 0 Then Exit Function
    If Forms.Height = ControlHeight(0) And Forms.Width = ControlWidth(0) Then Exit Function
    ReSizeTest = True
End Function
Function ReSizeForm(Forms As Form)
    ControlFormSize = True
End Function
Function ReSizeFormMouseMove(Forms As Form)
    If (ControlFormSize = True) Then
        ReSizeControl Forms
    End If
End Function
Function ReSizeControl(Forms As Form)
    If Timer - ControlTimerStart <= 0.5 Then Exit Function
    ControlTimerStart = Timer
    Dim FormCenter As Boolean
    FormCenter = False
    ControlOkSize = True
    If Forms.WindowState = 2 Then
        If ControlHeight(0) < MDIForm1.Height * 0.8 Then
            ControlHeight(0) = MDIForm1.Height * 0.8
            ControlWidth(0) = MDIForm1.Width * 0.9
        Else
            ControlHeight(0) = 6885
            ControlWidth(0) = 11595
        End If
        FormCenter = True
        Forms.WindowState = 0
        '*********************************************************************************************************************************
        On Error Resume Next
        Forms.Height = ControlHeight(0)
        Forms.Width = ControlWidth(0)
    Else
        '*********************************************************************************************************************************
        If Forms.Height > MDIForm1.Height * 0.8 Then Forms.Height = MDIForm1.Height * 0.8: FormCenter = True
        If Forms.Width > MDIForm1.Width * 0.9 Then Forms.Width = MDIForm1.Width * 0.9: FormCenter = True
        '*********************************************************************************************************************************
        ControlHeight(0) = Forms.Height
        ControlWidth(0) = Forms.Width
    End If
    '*********************************************************************************************************************************
    SizeHeight = Forms.Height / 6885
    SizeWidth = Forms.Width / 11595
    SizeFontSize = SizeWidth
    '*********************************************************************************************************************************
    ControlOkSize = False
    '*********************************************************************************************************************************
    If FormCenter = True Then
       Forms.Move (MDIForm1.Width - ControlWidth(0)) / 2 - (MDIForm1.Width * 0.0035), (MDIForm1.Height - ControlHeight(0)) / 2 - (MDIForm1.Picture1.Height + MDIForm1.StatusBar1.Height)
    End If
    '*********************************************************************************************************************************
    On Error Resume Next
    Dim Controle As Control
    A = 0
    For Each Controle In Forms
        If Controle.Tag <> "NoResize" Then
            A = A + 1
            If Controle.Tag <> "TabSize" Then
                Controle.Left = ControlLeft(A) * SizeWidth
            End If
            
            
            If Controle.Tag <> "Grid" Then
                Controle.Top = ControlTop(A) * SizeHeight
                Controle.Width = ControlWidth(A) * SizeWidth
                Controle.FontSize = ControlFontSize(A) * SizeFontSize
                Controle.Height = ControlHeight(A) * SizeHeight
            Else
                Controle.Height = ControlHeight(A) * SizeHeight * 0.9
            End If
            
             
      End If
    Next
    '*********************************************************************************************************************************
    ControlFormSize = False
    '*********************************************************************************************************************************
End Function
Sub MensStatusBar(Mens As String)
    MDIForm1.StatusBar1.Panels(4) = Mens
End Sub

Public Function VerificaAssociacaoEmpresa(CodidoEmp As String) As Boolean
    
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <='50'" + Chr(13)
    SQL = SQL + " AND   Codigo <> '00'" + Chr(13)
'    If EmpresaContabilOk = True Then
    SQL = SQL + " AND   Codigo IN (SELECT Associacao FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Livros")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblConsFun = AbreTabela.SqlSELECT(SQL)
    
    If TblConsFun.EOF = False Then
        VerificaAssociacaoEmpresa = True
        Set TblConsFun = Nothing
        Exit Function
    End If
    Set TblConsFun = Nothing
    
    SQL = " SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " AND   Codigo <> '00'" + Chr(13)
    SQL = SQL + " WHERE Codigo <='50'" + Chr(13)
'    If EmpresaContabilOk = True Then
    SQL = SQL + " AND   Codigo IN (SELECT Empresa FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Livros")) + " AND Associacao = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblConsFun = AbreTabela.SqlSELECT(SQL)
        
    If TblConsFun.EOF = False Then
        vEmpRetorno = LTrim(TblConsFun("Codigo"))
        VerificaAssociacaoEmpresa = False
    Else
        VerificaAssociacaoEmpresa = True
    End If
    Set TblConsFun = Nothing
    
    Exit Function
    '****************************************************************************************************************************
End Function
