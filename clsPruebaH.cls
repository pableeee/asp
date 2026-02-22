VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPruebaH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private strID As String
Private strNro As String
Private strAcVer As String
Private dteFec As Date
Private sngPres As Single
Private strDur As String
Private strBba As String
Private strFlu As String
Private lngTem As Long
Private strMan As String
Private strRan As String

Public Property Get Usuario() As String
    Usuario = strUsu
End Property

Public Property Let Usuario(ByVal strValue As String)
    strUsu = strValue
End Property

Public Property Get Modelo() As String
    Modelo = strMod
End Property

Public Property Let Modelo(ByVal strValue As String)
    strMod = strValue
End Property

Public Property Get ID() As String
    ID = strID
End Property

Public Property Let ID(ByVal strValue As String)
    strID = strValue
End Property

Public Property Get NroActa() As String
    NroActa = strNro
End Property

Public Property Let NroActa(ByVal strValue As String)
    strNro = strValue
End Property

Public Property Get NroAcVer() As String
    NroAcVer = strAcVer
End Property

Public Property Let NroAcVer(ByVal strValue As String)
    strAcVer = strValue
End Property

Public Property Get Fecha() As Date
    Fecha = dteFec
End Property

Public Property Let Fecha(ByVal dteValue As Date)
    dteFec = dteValue
End Property

Public Property Get Presion() As Single
    Presion = sngPres
End Property

Public Property Let Presion(ByVal sngValue As Single)
    sngPres = sngValue
End Property

Public Property Get Duracion() As String
    Duracion = strDur
End Property

Public Property Let Duracion(ByVal strValue As String)
    strDur = strValue
End Property

Public Property Get Bomba() As String
    Bomba = strBba
End Property

Public Property Let Bomba(ByVal strValue As String)
    strBba = strValue
End Property

Public Property Get Fluido() As String
    Fluido = strFlu
End Property

Public Property Let Fluido(ByVal strValue As String)
    strFlu = strValue
End Property

Public Property Get Tempagua() As Long
    Tempagua = lngTem
End Property

Public Property Let Tempagua(ByVal lngValue As Long)
    lngTem = lngValue
End Property

Public Property Get Manometro() As String
    Manometro = strMan
End Property

Public Property Let Manometro(ByVal strValue As String)
    strMan = strValue
End Property

Public Property Get Rango() As String
    Rango = strRan
End Property

Public Property Let Rango(ByVal strValue As String)
    strRan = strValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function GetListRep() As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT * FROM PruebaHImp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListPHI" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListPHI")
        Else
            Set qdfDummy = .CreateQueryDef("GetListPHI", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRep = rst
End Function

Public Function GetData(strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM PruebaH "
    strSQL = strSQL & "WHERE NroActa=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataPH" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataPH")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataPH", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nro") = strNro
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Function GetDataAcVer(strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM PruebaH "
    strSQL = strSQL & "WHERE NroAcVer=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAVPH" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAVPH")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAVPH", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strNro
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataAcVer = rst
End Function

Public Sub Save(strNro As String)
    Dim strDia As String
    Dim strMes As String
    Dim strAño As String
    Dim rst As DAO.Recordset
    Set rst = GetData(strNro)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !NroActa = strNro
        Else
            .Edit
        End If
        !Usuario = Usuario
        !Modelo = Modelo
        !IDInterno = ID
        !NroAcVer = NroAcVer & ""
        !Fecha = Fecha
        !Presion = Presion
        !Duracion = Duracion & ""
        !Bomba = Bomba & ""
        !Fluido = Fluido & ""
        !Tempagua = Tempagua
        !Manometro = Manometro & ""
        !Rango = Rango & ""
        strDia = CStr(Day(Fecha))
        strMes = CStr(Month(Fecha))
        strAño = CStr(Year(Fecha) + 5)
        !ProxPH = CDate(strDia & "/" & strMes & "/" & strAño)
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strNro As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strNro)
    With rst
        If .EOF And .BOF Then
            MsgBox "El registro no existe ", vbInformation
        Else
            .Delete
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Function GetList(strUsu As String, strMod As String, strID As String)
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "PARAMETERS [USU] String,[MOD] String,[ID] String;"
    strSQL = strSQL & "SELECT NroActa FROM PruebaH "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListPH" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListPH")
        Else
            Set qdfDummy = .CreateQueryDef("GetListPH", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    qdfDummy.Parameters("ID") = strID
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListBba() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Bomba FROM PruebaH"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListBba" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListBba")
        Else
            Set qdfDummy = .CreateQueryDef("GetListBba", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListBba = rst
End Function

Public Function GetListDur() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Duracion FROM PruebaH"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListDur" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListDur")
        Else
            Set qdfDummy = .CreateQueryDef("GetListDur", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListDur = rst
End Function

Public Function GetListFlu() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Fluido FROM PruebaH"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListFlu" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListFlu")
        Else
            Set qdfDummy = .CreateQueryDef("GetListFlu", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListFlu = rst
End Function

Public Function GetListMan() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Manometro FROM PruebaH"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMan" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMan")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMan", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListMan = rst
End Function
Public Function GetListRan() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Rango FROM PruebaH"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListRan" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListRan")
        Else
            Set qdfDummy = .CreateQueryDef("GetListRan", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRan = rst
End Function

Public Function PrintRep(strAct As String) As DAO.Recordset
    Dim strSQL As String
    Dim strTipCab As String
    Dim strErr As String
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst2 = db.OpenRecordset("PruebaHImp")
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strErr = ""
    strSQL = "PARAMETERS [ACT] String;"
    strSQL = strSQL & "SELECT PruebaH.*,Modelos.Fabricante,"
    strSQL = strSQL & "Modelos.CapacNom,Modelos.PresionMaxAdm "
    strSQL = strSQL & "FROM PruebaH,Modelos "
    strSQL = strSQL & "WHERE PruebaH.NroActa=[ACT] "
    strSQL = strSQL & "AND Modelos.Usuario=PruebaH.Usuario AND Modelos.Modelo=PruebaH.Modelo"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "PrintRepPH" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("PrintRepPH")
        Else
            Set qdfDummy = .CreateQueryDef("PrintRepPH", strSQL)
        End If
    End With
    qdfDummy.Parameters("Act") = strAct
    Set rst1 = qdfDummy.OpenRecordset()
    Debug.Print rst1.RecordCount
    If strErr <> "Error" Then
        With rst2
            .AddNew
            !NroActa = rst1!NroActa
            !Fecha = rst1!Fecha
            !Usuario = rst1!Usuario
            !Modelo = rst1!Modelo
            !IDInterno = rst1!IDInterno
            !CapacNom = rst1!CapacNom
            !Fabricante = rst1!Fabricante
            !PresAdm = rst1!PresionMaxAdm
            !Presion = rst1!Presion
            !Bomba = rst1!Bomba
            !Duracion = rst1!Duracion
            !Fluido = rst1!Fluido
            !Temp = rst1!Tempagua
            !Manometro = rst1!Manometro
            !Rango = rst1!Rango
            !ProxPH = rst1!ProxPH
            .Update
        End With
        Set PrintRep = rst2
    End If
    rst1.Close
    Set rst1 = Nothing
    rst2.Close
    Set rst2 = Nothing
End Function

Public Sub CleanFile()
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Set rst = db.OpenRecordset("PruebaHImp")
    With rst
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                .Delete
                .MoveNext
            Loop
        End If
    End With
End Sub

Public Function GetNext() As String
    Dim lngLast As Long
    Dim lngLong As Long
    Dim strVal As String
    Dim tblCred As Recordset
    Set tblCred = db.OpenRecordset("PruebaH", dbOpenTable)
    With tblCred
        .Index = "PrimaryKey"
        If Not .EOF Then
            .MoveLast
            lngLast = CLng(Mid(!NroActa, 1, 4))
            lngLast = lngLast + 1
            
        Else
            lngLast = 1
        End If
    End With
    strVal = CStr(lngLast)
    lngLong = Len(strVal)
    Select Case lngLong
        Case 1
            GetNext = "000" & strVal
        Case 2
            GetNext = "00" & strVal
        Case 3
            GetNext = "0" & strVal
        Case 4
            GetNext = strVal
        Case Else
            MsgBox "Error de Programa", vbExclamation + vbOKOnly, "Función Numerar"
    End Select

End Function
