Attribute VB_Name = "modBridas"
Option Explicit
'Dim LastPanel As Integer, PanelItems() As Integer, _
'    ThisPanel As Integer, frmAsisBridas As New frmBridas1
'Const DesignTimeControls = 11
'Const Pi = 3.141592
'Private Brida1 As clsBrida1
'
'Public Sub AsisBridas()
'    On Error GoTo Error3
'    Dim I As Integer
'    Set Brida1 = New clsBrida1
'    LastPanel = 0
'    SetUpWiz
'    'Muestra el primer panel
'    ThisPanel = 1
'    With frmAsisBridas
'        .Command1(0).Enabled = False
'        .Caption = "Asistente de Cálculo de Bridas. Paso 1 de 4"
'        'Llena el formulario
'        For I = 0 To .Controls.Count - 1
'            If Val(.Controls(I).Tag) > DesignTimeControls And _
'               Val(.Controls(I).Tag) <= DesignTimeControls + PanelItems(1) Then
'               .Controls(I).Visible = True
'            ElseIf Val(.Controls(I).Tag) > DesignTimeControls And _
'               Val(.Controls(I).Tag) > DesignTimeControls + PanelItems(1) Then
'               .Controls(I).Visible = False
'            End If
'        Next I
'        .Show vbModal
'    End With
'    Exit Sub
'Error3:
'    MsgBox "Error en 3"
'    Resume Next
'End Sub
'
'Private Sub SetUpWiz()
'    'Panel 1 Tipo de Brida y Dimensiones
'    ItemsInPanel 35 ' Subtotal 46
'    'Panel 2 Tension Admisible y Valores de Junta
'    ItemsInPanel 36 ' Subtotal 76
'    'Panel 3 Carga y Areas sobre bulones
'    ItemsInPanel 27 ' Subtotal 103
'    'Panel 4 Tipo y dimensiones de la Junta
'    ItemsInPanel 47 ' Total 150
'End Sub
'
'Private Sub ItemsInPanel(HowMany As Integer)
'   LastPanel = LastPanel + 1
'   ReDim Preserve PanelItems(1 To LastPanel)
'   If LastPanel > 1 Then
'        PanelItems(LastPanel) = HowMany + PanelItems(LastPanel - 1)
'    Else
'        PanelItems(LastPanel) = HowMany 'only for first panel
'    End If
'End Sub
'
''Public Sub ChangePanel(Which As Integer)
''    Dim I As Integer
''    Static strTipo As String
''    Static Wm1 As Long
''    Static Wm2 As Long
''    Static W As Long
''    Static Am1 As Single
''    Static Am2 As Single
''    Static Am As Single
''    Static Ab As Single
''    Static A As Single
''    Static B As Single
''    Static G As Single
''    Static C As Single
''    Static go As Single
''    Static g1 As Single
''    Static h As Single
''    Static cf As Single
''    Static ho As Single
''    Static MaterJta As String
''    Static ClaseJta As String
''    Static m As Single
''    Static yo As Long
''    Static N As Single
''    Static bo As Single
''    Static HDo  As Long
''    Static HGo  As Long
''    Static HTo  As Long
''    Static hD As Single
''    Static hG As Single
''    Static hT As Single
''    Static Mo1 As Single
''    Static Mo2 As Single
''    Static mo As Single
''    Static Sf  As Long
''    Static Sn  As Long
''    Static Sba  As Long
''    Static Sbd  As Long
''    Static P As Single
''    Dim tc As Single
''    Dim tmin As Single
''    Dim SH  As Long
''    Dim SR  As Long
''    Dim ST  As Long
'''    Dim f As Single
'''    Dim FL As Single
'''    Dim VL As Single
'''    Dim e As Single
'''    Dim d As Single
'''    Dim L As Single
''    P = CSng(frmModelo1.Label2(0).Caption)
''    Select Case Which
''        Case 1  'Next or Finish
''            If ThisPanel = 1 Then
''                frmAsisBridas.Command1(0).Enabled = True
''            End If
''            Select Case ThisPanel
''                Case 1 ' Tipo de Brida y Dimensiones
''                    With frmAsisBridas
''                        For I = 0 To 7
''                            If .Command6(I).Caption = "mm" Then
''                                MsgBox "Debe pasar todas las dimensiones a pulgadas", vbInformation + vbOKOnly, "Problema de unidades"
''                                Exit Sub
''                            End If
''                        Next I
''                        If .Label1(2).Caption = "" Then
''                            MsgBox "Debe seleccionar el Tipo de Brida", vbInformation + vbOKOnly, "Tipo de Brida"
''                            Exit Sub
''                        End If
''                        For I = 0 To 7
''                            If .Text1(I).Text = "" Then
''                            MsgBox "Debe completar las Dimensiones de la Brida", vbInformation + vbOKOnly, "Tipo de Brida"
''                            Exit Sub
''                            End If
''                        Next
''                        .Command1(0).Enabled = True
''                        .Caption = "Asistente de Cálculo de Bridas. Paso 2 de 4"
''                        strTipo = Brida1.LOIº(.Label1(2).Caption)
''                        If .Option1(0).Value = True Then
''                            strTipo = strTipo & " NORMAL"
''                        Else
''                            strTipo = strTipo & " REVERSA"
''                        End If
''                        A = CSng(.Text1(0).Text)
''                        B = CSng(.Text1(1).Text)
''                        C = CSng(.Text1(2).Text)
''                        G = CSng(.Text1(3).Text)
''                        go = CSng(.Text1(4).Text)
''                        g1 = CSng(.Text1(5).Text)
''                        h = CSng(.Text1(6).Text)
''                        cf = CSng(.Text1(7).Text)
''                        ho = ((B * go) ^ 0.5)
''                        ' Deficicion de propiedades panel 1
'''                        Brida1.A = A
'''                        Brida1.B = B
'''                        Brida1.C = C
'''                        Brida1.G = G
'''                        Brida1.go = go
'''                        Brida1.g1 = g1
'''                        Brida1.h = h
'''                        Brida1.cf = cf
'''                        Brida1.ho = ho
''                    End With
''                Case 2 'Tensiones Admisibles y Juntas
''                    With frmAsisBridas
''                        For I = 0 To 5
''                            If .Text2(I).Text = "" Then
''                            MsgBox "Debe seleccionar las Tensiones Admisibles", vbInformation + vbOKOnly, "Tipo de Brida"
''                            Exit Sub
''                            End If
''                        Next
''                        For I = 0 To 2
''                            If .Label3(I).Caption = "" Then
''                            MsgBox "Debe seleccionar la Junta", vbInformation + vbOKOnly, "Tipo de Brida"
''                            Exit Sub
''                            End If
''                        Next
''                        MaterJta = .Combo2(0).Text
''                        ClaseJta = .Combo2(1).Text
''                        m = CSng(.Label3(0).Caption)
''                        yo = CSng(.Label3(1).Caption)
''                        bo = CSng(.Label3(2).Caption)
''                        Sbd = CLng(.Text2(5).Text)
''                        Sba = CLng(.Text2(4).Text)
''                        Wm1 = Brida1.Wm1º(G, P, bo, m)
''                        Wm2 = Brida1.Wm2º(G, bo, yo)
''                        Am1 = Brida1.Am1º(Wm1, Sbd)
''                        Am2 = Brida1.Am2º(Wm2, Sba)
''                        .Label4(0).Caption = Format(Wm1, "0")
''                        .Label4(1).Caption = Format(Wm2, "0")
''                        .Label4(2).Caption = Format(Am1, "0.00")
''                        .Label4(3).Caption = Format(Am2, "0.00")
''                        ' Deficicion de propiedades panel 2
'''                        Brida1.MaterJta = MaterJta
'''                        Brida1.ClaseJta = ClaseJta
'''                        Brida1.m = m
'''                        Brida1.yo = yo
'''                        Brida1.N = N
'''                        Brida1.bo = bo
'''                        Brida1.Sbd = Sbd
'''                        Brida1.Sba = Sba
'''                        Brida1.Wm1 = Wm1
'''                        Brida1.Wm2 = Wm2
'''                        Brida1.Am1 = Am1
'''                        Brida1.Am2 = Am2
''                    End With
''                Case 3 'Cargas y seleccion de los bulones y seleccion
''                    With frmAsisBridas
''                        .Caption = "Asistente de Cálculo de Bridas. Paso 4 de 4"
''                        ' Por condiciones operativas
''                        Mo1 = Brida1.Mo1º(strTipo, Wm1, P, G, B, C, go, g1, hD, hT, hG, HDo, HTo, HGo, A)
''                        .Label6(6).Caption = Format(Abs(Mo1), "0.0")
''                        .Label6(0).Caption = Format(HDo, "0")
''                        .Label6(1).Caption = Format(hD, "0.000")
''                        .Label6(2).Caption = Format(HGo, "0")
''                        .Label6(3).Caption = Format(hG, "0.000")
''                        .Label6(4).Caption = Format(HTo, "0")
''                        .Label6(5).Caption = Format(hT, "0.000")
''                        ' Por ajuste de junta
''                        Ab = CSng(.Label5(1).Caption)
''                        If Am1 >= Am2 Then
''                            Am = .Label4(2).Caption
''                        Else
''                            Am = .Label4(3).Caption
''                        End If
''                        W = (Am + Ab) * Sba / 2
''                        Mo2 = Brida1.Mo2º(W, G, C)
''                        .Label6(9).Caption = Format(Abs(Mo2), "0.0")
''                        .Label6(7).Caption = Format(W, "0")
''                        .Label6(8).Caption = Format(hG, "0.000")
''                        ' Tensiones
''                        If CSng(.Label6(6).Caption) >= CSng(.Label6(9).Caption) Then
''                            mo = CSng(.Label6(6).Caption)
''                            Sf = CLng(.Text2(1).Text)
''                            Sn = CLng(.Text2(3))
''                        Else
''                            mo = CSng(.Label6(9).Caption)
''                            Sf = CLng(.Text2(0).Text)
''                            Sn = CLng(.Text2(2))
''                        End If
''                        tmin = Brida1.tminº(strTipo, A, B, go, g1, h, mo, Sf)
''                        SH = Brida1.SH
''                        SR = Brida1.SR
''                        ST = Brida1.ST
''                        .Label7(0).Caption = Format(tmin, "0.000")
''                        .Label7(1).Caption = Format(SH, "0")
''                        .Label7(2).Caption = Format(SR, "0")
''                        .Label7(3).Caption = Format(ST, "0")
'''                        .Label7(4).Caption = Format(ST2 / 14.2233, "0")
''                        .Label7(5).Caption = Format(1.5 * Sf, "0")
''                        .Label7(6).Caption = Format(Sf, "0")
''                        .Label7(7).Caption = Format(Sf, "0")
''                        .Label7(8).Caption = Format(Sf, "0")
''                        .Label7(9).Caption = Format(.Text1(7).Text, "0.000")
''                        .Label7(10).Caption = Format(CSng(.Label7(0).Caption) + CSng(.Label7(9).Caption), "0.000")
'''                        Brida1.Mo1 = Mo1
'''                        Brida1.HDo = HDo
'''                        Brida1.hD = hD
'''                        Brida1.HGo = HGo
'''                        Brida1.hG = hG
'''                        Brida1.HTo = HTo
'''                        Brida1.hT = hT
'''                        Brida1.Abu = Ab
'''                        Brida1.Am1 = Am1
'''                        Brida1.Am2 = Am2
'''                        Brida1.W = W
'''                        Brida1.Mo2 = Mo2
'''                        Brida1.mo = mo
'''                        Brida1.Sfd = Sf
'''                        Brida1.Snd = Sn
'''                        Brida1.tc = tmin
'''                        Brida1.SH = SH
'''                        Brida1.SR = SR
'''                        Brida1.ST = ST
''                    End With
''                Case 4 ' Momentos y Espesor de Brida
''                    With frmAsisBridas
''                        .Caption = "Asistente de Cálculo de Bridas. Paso 5 de 5"
''                    End With
''                Case 5
''                    ThisPanel = ThisPanel + 1
''            End Select
''            ThisPanel = ThisPanel + 1
''            If ThisPanel = LastPanel Then
''                frmAsisBridas.Command1(1).Caption = "&Guardar"
''            ElseIf ThisPanel > LastPanel Then
''                frmAsisBridas.Hide
''                Save
''            End If
''            SetNewPanel ThisPanel - 1, NextPanel(ThisPanel - 1)
''        Case 2 'Back
''            If ThisPanel = LastPanel Then
''                    frmAsisBridas.Command1(1).Caption = "&Siguiente"
''            End If
''            Select Case ThisPanel
''                Case 2
''                    frmAsisBridas.Command1(0).Enabled = False
''                    frmAsisBridas.Caption = "Asistente de Cálculo de Bridas. Paso 1 de 4"
''                Case 3
''                    frmAsisBridas.Caption = "Asistente de Cálculo de Bridas. Paso 2 de 4"
''                Case 4
''                    frmAsisBridas.Caption = "Asistente de Cálculo de Bridas. Paso 3 de 4"
''            End Select
''            SetNewPanel ThisPanel, PrevPanel(ThisPanel)
''            ThisPanel = ThisPanel - 1
''            If ThisPanel = 1 Then
''                frmAsisBridas.Command1(0).Enabled = False
''            End If
''        Case Else 'shouldn't get here
''            MsgBox "Internal Wizard Error, dog breath!"
''    End Select
''End Sub
'
'Private Function NextPanel(OldPanel As Integer) As Integer
'    If OldPanel = LastPanel Then
'        NextPanel = OldPanel
'    Else
'        NextPanel = OldPanel + 1
'    End If
'End Function
'
'Private Function PrevPanel(OldPanel As Integer) As Integer
'    If OldPanel = 1 Then
'        PrevPanel = OldPanel
'    Else
'        PrevPanel = OldPanel - 1
'    End If
'End Function
'Private Sub SetNewPanel(oldP As Integer, newP As Integer)
'    Dim I As Integer
'    If newP > oldP Then 'Forwards
'        For I = 0 To frmAsisBridas.Controls.Count - 1
'            If Val(frmAsisBridas.Controls(I).Tag) > PanelItems(oldP) + DesignTimeControls And _
'                Val(frmAsisBridas.Controls(I).Tag) <= PanelItems(newP) + DesignTimeControls Then
'                 frmAsisBridas.Controls(I).Visible = True
'            Else
'                If Val(frmAsisBridas.Controls(I).Tag) > DesignTimeControls Then
'                    frmAsisBridas.Controls(I).Visible = False
'                End If
'            End If
'        Next I
'    ElseIf newP > 1 Then 'Backwards
'        For I = 0 To frmAsisBridas.Controls.Count - 1
'            If Val(frmAsisBridas.Controls(I).Tag) <= PanelItems(newP) + DesignTimeControls And _
'                Val(frmAsisBridas.Controls(I).Tag) > PanelItems(PrevPanel(newP)) + DesignTimeControls Then
'                 frmAsisBridas.Controls(I).Visible = True
'            Else
'                If Val(frmAsisBridas.Controls(I).Tag) > DesignTimeControls Then
'                    frmAsisBridas.Controls(I).Visible = False
'                End If
'            End If
'        Next I
'    Else 'special case for backwards to first panel
'        For I = 0 To frmAsisBridas.Controls.Count - 1
'            If Val(frmAsisBridas.Controls(I).Tag) <= PanelItems(newP) + DesignTimeControls And _
'                Val(frmAsisBridas.Controls(I).Tag) > DesignTimeControls Then
'                 frmAsisBridas.Controls(I).Visible = True
'            Else
'                If Val(frmAsisBridas.Controls(I).Tag) > DesignTimeControls Then
'                    frmAsisBridas.Controls(I).Visible = False
'                End If
'            End If
'        Next I
'    End If
'End Sub
'
''Public Sub Save()
''    Dim strTipo As String
''    If frmBridas.Label1(0).Caption <> "" And frmAsisBridas.Label1(1).Caption <> "" Then
''        With frmBridas
''            Brida1.Usuario = .Label1(0).Caption
''            Brida1.Modelo = .Label1(1).Caption
''            Brida1.BridaNro = CLng(.Label1(3).Caption)
''            strTipo = Brida1.LOIº(.Label1(2).Caption)
''            If .Option1(0).Value = True Then
''                strTipo = strTipo & " NORMAL"
''            Else
''                strTipo = strTipo & " REVERSA"
''            End If
''            Brida1.TipoBrida = strTipo
''            Brida1.Sketch = .Label1(2).Caption
''            Brida1.Funcion = .Text4.Text
''            Brida1.P = CSng(frmModelo.Text1(0).Text) * 14.2233
''            Brida1.Temp = CLng(frmModelo.Text1(1).Text) * 1.8 + 32
''            If IsNumeric(.Text1(0).Text) Then Brida1.A = CSng(.Text1(0).Text)
''            If IsNumeric(.Text1(1).Text) Then Brida1.B = CSng(.Text1(1).Text)
''            If IsNumeric(.Text1(2).Text) Then Brida1.C = CSng(.Text1(2).Text)
''            If IsNumeric(.Text1(3).Text) Then Brida1.G = CSng(.Text1(3).Text)
''            If IsNumeric(.Text1(4).Text) Then Brida1.go = CSng(.Text1(4).Text)
''            If IsNumeric(.Text1(5).Text) Then Brida1.g1 = CSng(.Text1(5).Text)
''            If IsNumeric(.Text1(6).Text) Then Brida1.h = CSng(.Text1(6).Text)
''            If IsNumeric(.Text1(7).Text) Then Brida1.cf = CSng(.Text1(7).Text)
''            Brida1.MaterBrida = .Combo1(0).Text
''            If IsNumeric(.Text2(0).Text) Then Brida1.Sfa = CLng(.Text2(0).Text)
''            If IsNumeric(.Text2(1).Text) Then Brida1.Sfd = CLng(.Text2(1).Text)
''            Brida1.MaterCuello = .Combo1(1).Text
''            If IsNumeric(.Text2(2).Text) Then Brida1.Sna = CLng(.Text2(2).Text)
''            If IsNumeric(.Text2(3).Text) Then Brida1.Snd = CLng(.Text2(3).Text)
''            Brida1.MaterBulon = .Combo1(2).Text
''            If IsNumeric(.Text2(4).Text) Then Brida1.Sba = CLng(.Text2(4).Text)
''            If IsNumeric(.Text2(5).Text) Then Brida1.Sbd = CLng(.Text2(5).Text)
''            Brida1.MaterJta = .Combo2(0).Text
''            Brida1.ClaseJta = .Combo2(1).Text
'''            Brida1.FacingSketch = .Label3(5).Caption
''            If IsNumeric(.Label3(0).Caption) Then Brida1.m = .Label3(0).Caption
''            If IsNumeric(.Label3(1).Caption) Then Brida1.yo = .Label3(1).Caption
''            If IsNumeric(.Label3(2).Caption) Then Brida1.b1 = .Label3(2).Caption
'''            Brida1.Columna = .Label3(6).Caption
''            If IsNumeric(.Text5.Text) Then Brida1.N = CSng(.Text5.Text)
'''            If IsNumeric(.Label3(8).Caption) Then Brida1.Wo = CSng(.Label3(8).Caption)
'''            If IsNumeric(.Label3(9).Caption) Then Brida1.Tn = CSng(.Label3(9).Caption)
''            If IsNumeric(.Label4(0).Caption) Then Brida1.Wm1 = CLng(.Label4(0).Caption)
''            If IsNumeric(.Label4(1).Caption) Then Brida1.Wm2 = CLng(.Label4(1).Caption)
''            If IsNumeric(.Label4(4).Caption) Then Brida1.W = CLng(.Label4(4).Caption)
''            If IsNumeric(.Label4(2).Caption) Then Brida1.Am1 = CSng(.Label4(2).Caption)
''            If IsNumeric(.Label4(3).Caption) Then Brida1.Am2 = CSng(.Label4(3).Caption)
''            Brida1.NormaBulon = .Label5(0).Caption & ""
''            Brida1.Medida = .Label5(1).Caption & ""
''            If IsNumeric(.Label5(1).Caption) Then Brida1.Abu = CSng(.Label5(1).Caption)
''            If IsNumeric(.Text5.Text) Then Brida1.Nb = CLng(.Text5.Text)
''
''            If IsNumeric(.Text3.Text) Then Brida1.tnom = CSng(.Text3.Text)
''            If IsNumeric(.Label7(0).Caption) Then Brida1.tc = CSng(.Label7(0).Caption)
''            If IsNumeric(.Label7(3).Caption) Then Brida1.ST = CLng(.Label7(3).Caption)
'''            Brida1.ST2 = ""
''            Brida1.Save .Label1(0).Caption, .Label1(1).Caption, CLng(.Label1(3).Caption)
''            Set frmAsisBridas = Nothing
''        End With
''    End If
''    Set Brida1 = Nothing
''End Sub
'
'
