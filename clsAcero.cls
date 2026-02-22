VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsAcero"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strAce As String
Private strApl As String
Private sngT100 As Single
Private sngT150 As Single
Private sngT200 As Single
Private sngT250 As Single
Private sngT300 As Single
Private sngT400 As Single
Private sngT500 As Single
Private sngT600 As Single
Private sngT650 As Single
Private sngT700 As Single
Private sngT750 As Single
Private sngT800 As Single
Private sngT850 As Single
Private sngT900 As Single

Public Property Get Acero() As String
    Acero = strAce
End Property

Public Property Let Acero(ByVal strValue As String)
    strAce = strValue
End Property

Public Property Get Aplicacion() As String
    Aplicacion = strApl
End Property

Public Property Let Aplicacion(ByVal strValue As String)
    strApl = strValue
End Property

Public Property Get Temp100() As Single
    Temp100 = sngT100
End Property

Public Property Let Temp100(ByVal sngValue As Single)
    sngT100 = sngValue
End Property

Public Property Get Temp150() As Single
    Temp150 = sngT150
End Property

Public Property Let Temp150(ByVal sngValue As Single)
    sngT150 = sngValue
End Property

Public Property Get Temp200() As Single
    Temp200 = sngT200
End Property

Public Property Let Temp200(ByVal sngValue As Single)
    sngT200 = sngValue
End Property

Public Property Get Temp250() As Single
    Temp250 = sngT250
End Property

Public Property Let Temp250(ByVal sngValue As Single)
    sngT250 = sngValue
End Property

Public Property Get Temp300() As Single
    Temp300 = sngT300
End Property

Public Property Let Temp300(ByVal sngValue As Single)
    sngT300 = sngValue
End Property

Public Property Get Temp400() As Single
    Temp400 = sngT400
End Property

Public Property Let Temp400(ByVal sngValue As Single)
    sngT400 = sngValue
End Property

Public Property Get Temp500() As Single
    Temp500 = sngT500
End Property

Public Property Let Temp500(ByVal sngValue As Single)
    sngT500 = sngValue
End Property

Public Property Get Temp600() As Single
    Temp600 = sngT600
End Property

Public Property Let Temp600(ByVal sngValue As Single)
    sngT600 = sngValue
End Property

Public Property Get Temp650() As Single
    Temp650 = sngT650
End Property

Public Property Let Temp650(ByVal sngValue As Single)
    sngT650 = sngValue
End Property

Public Property Get Temp700() As Single
    Temp700 = sngT700
End Property

Public Property Let Temp700(ByVal sngValue As Single)
    sngT700 = sngValue
End Property

Public Property Get Temp750() As Single
    Temp750 = sngT750
End Property

Public Property Let Temp750(ByVal sngValue As Single)
    sngT750 = sngValue
End Property

Public Property Get Temp800() As Single
    Temp800 = sngT800
End Property

Public Property Let Temp800(ByVal sngValue As Single)
    sngT800 = sngValue
End Property

Public Property Get Temp850() As Single
    Temp850 = sngT850
End Property

Public Property Let Temp850(ByVal sngValue As Single)
    sngT850 = sngValue
End Property

Public Property Get Temp900() As Single
    Temp900 = sngT900
End Property

Public Property Let Temp900(ByVal sngValue As Single)
    sngT900 = sngValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetListASTM() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT Acero From ASTM"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListASTM = rst
End Function

Public Function GetListIRAM() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT Acero From IRAM"
    Set rst = db.OpenRecordset(strSQL)
    Set GetListIRAM = rst
End Function

Public Function GetData(ByVal strNor As String, ByVal strAce As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    If strAce <> "" Then
        If strNor = "ASME VIII-DIV.1" Then
            strSQL = "PARAMETERS [Ace] String;"
            strSQL = strSQL & "SELECT * FROM ASTM "
            strSQL = strSQL & "WHERE Acero=[Ace]"
            With db
                For Each qdfDummy In .QueryDefs
                    If qdfDummy.Name = "GetDataASTM" Then
                        blnQdExst = True
                    End If
                Next
                If blnQdExst = True Then
                    Set qdfDummy = .QueryDefs("GetDataASTM")
                Else
                    Set qdfDummy = .CreateQueryDef("GetDataASTM", strSQL)
                End If
            End With
            qdfDummy.Parameters("Ace") = strAce
            Set rst = qdfDummy.OpenRecordset()
            Debug.Print rst.RecordCount
        ElseIf strNor = "IRAM 2526/97" Then
            strSQL = "PARAMETERS [Ace] String;"
            strSQL = strSQL & "SELECT * FROM IRAM "
            strSQL = strSQL & "WHERE Acero=[Ace]"
            With db
                For Each qdfDummy In .QueryDefs
                    If qdfDummy.Name = "GetDataIRAM" Then
                        blnQdExst = True
                    End If
                Next
                If blnQdExst = True Then
                    Set qdfDummy = .QueryDefs("GetDataIRAM")
                Else
                    Set qdfDummy = .CreateQueryDef("GetDataIRAM", strSQL)
                End If
            End With
            qdfDummy.Parameters("Ace") = strAce
            Set rst = qdfDummy.OpenRecordset()
            Debug.Print rst.RecordCount
        End If
    End If
    Set GetData = rst
End Function

Public Sub Delete(strUsu As String)
'    Dim rst As Recordset
'    Set rst = GetDataUS(strUsu)
'    With rst
'        If .EOF And .BOF Then
'            MsgBox "El registro no existe ", vbInformation
'        Else
'            .Delete
'        End If
'    End With
'    rst.Close
'    Set rst = Nothing
End Sub

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function TensionAdm(ByVal lngTempF As Long, ByVal strAce As String) As Long
    Dim rst As DAO.Recordset
    If strAce <> "" Then
        Set rst = GetData("ASME VIII-DIV.1", strAce)
        Debug.Print rst.RecordCount
        With rst
            Select Case lngTempF
                Case Is <= 100
                    TensionAdm = !Temp100 * 1000
                Case Is <= 150 And lngTempF > 100
                    If !Temp150 <> 0 Then
                        TensionAdm = (!Temp100 - (lngTempF - 100) / 50 * (!Temp100 - !Temp150)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 200 And lngTempF > 150
                    If !Temp200 <> 0 Then
                        TensionAdm = (!Temp150 - (lngTempF - 150) / 50 * (!Temp150 - !Temp200)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 250 And lngTempF > 200
                    If !Temp250 <> 0 Then
                        TensionAdm = (!Temp200 - (lngTempF - 200) / 50 * (!Temp200 - !Temp250)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 300 And lngTempF > 250
                    If !Temp300 <> 0 Then
                        TensionAdm = (!Temp250 - (lngTempF - 250) / 50 * (!Temp250 - !Temp300)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 400 And lngTempF > 300
                    If !Temp400 <> 0 Then
                        TensionAdm = (!Temp300 - (lngTempF - 300) / 100 * (!Temp300 - !Temp400)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 500 And lngTempF > 400
                    If !Temp500 <> 0 Then
                        TensionAdm = (!Temp400 - (lngTempF - 400) / 100 * (!Temp400 - !Temp500)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 600 And lngTempF > 500
                    If !Temp600 <> 0 Then
                        TensionAdm = (!Temp500 - (lngTempF - 500) / 100 * (!Temp500 - !Temp600)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 650 And lngTempF > 600
                    If !Temp650 <> 0 Then
                        TensionAdm = (!Temp600 - (lngTempF - 600) / 50 * (!Temp600 - !Temp650)) * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 700 And lngTempF > 650
                    If !Temp700 <> 0 Then
                        TensionAdm = (!Temp700 + !Temp100) / 2 * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 750 And lngTempF > 700
                    If !Temp750 <> 0 Then
                        TensionAdm = (!Temp750 + !Temp100) / 2 * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 800 And lngTempF > 750
                    If !Temp800 <> 0 Then
                        TensionAdm = (!Temp800 + !Temp100) / 2 * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 850 And lngTempF > 800
                    If !Temp850 <> 0 Then
                        TensionAdm = (!Temp850 + !Temp100) / 2 * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Is <= 900 And lngTempF > 850
                    If !Temp900 <> 0 Then
                        TensionAdm = (!Temp900 + !Temp100) / 2 * 1000
                    Else
                        MsgBox "No es un material apropiado para" + vbCrLf + "esta Temperatura", vbExclamation + vbOKOnly, ProgTitle
                        Exit Function
                    End If
                Case Else
                    MsgBox "La temperatura está fuera de rango"
            End Select
        End With
    End If
End Function

Public Function Re(ByVal strAce As String) As Long
    Dim rst As DAO.Recordset
    If strAce <> "" Then
        Set rst = GetData("IRAM 2526/97", strAce)
        Debug.Print rst.RecordCount
        Re = rst!Re
    End If
End Function

Public Function Rg(ByVal strAce As String) As Long
    Dim rst As DAO.Recordset
    If strAce <> "" Then
        Set rst = GetData("IRAM 2526/97", strAce)
        Debug.Print rst.RecordCount
        Rg = rst!Rg
    End If
End Function

