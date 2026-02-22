VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUsuario1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private lngID As Long
Private strEmp As String
Private strRub As String
Private strCUI As String
Private strCal As String
Private strNum As String
Private strPis As String
Private strOfi As String
Private strLoc As String
Private strCod As String
Private strPar As String
Private strPro As String
Private strTel As String
Private strInt As String
Private strFax As String
Private strEma As String

Public Property Get ID() As Long
    ID = lngID
End Property

Public Property Let ID(ByVal lngValue As Long)
    lngID = lngValue
End Property

Public Property Get Empresa() As String
    Empresa = strEmp
End Property

Public Property Let Empresa(ByVal strValue As String)
    strEmp = strValue
End Property

Public Property Get Rubro() As String
    Rubro = strRub
End Property

Public Property Let Rubro(ByVal strValue As String)
    strRub = strValue
End Property

Public Property Get CUIT() As String
    CUIT = strCUI
End Property

Public Property Let CUIT(ByVal strValue As String)
    strCUI = strValue
End Property

Public Property Get Calle() As String
    Calle = strCal
End Property

Public Property Let Calle(ByVal strValue As String)
    strCal = strValue
End Property

Public Property Get Numero() As String
    Numero = strNum
End Property

Public Property Let Numero(ByVal strValue As String)
    strNum = strValue
End Property

Public Property Get Piso() As String
    Piso = strPis
End Property

Public Property Let Piso(ByVal strValue As String)
    strPis = strValue
End Property

Public Property Get Oficina() As String
    Oficina = strOfi
End Property

Public Property Let Oficina(ByVal strValue As String)
    strOfi = strValue
End Property

Public Property Get Localidad() As String
    Localidad = strLoc
End Property

Public Property Let Localidad(ByVal strValue As String)
    strLoc = strValue
End Property

Public Property Get CodPos() As String
    CodPos = strCod
End Property

Public Property Let CodPos(ByVal strValue As String)
    strCod = strValue
End Property

Public Property Get Partido() As String
    Partido = strPar
End Property

Public Property Let Partido(ByVal strValue As String)
    strPar = strValue
End Property

Public Property Get Provincia() As String
    Provincia = strPro
End Property

Public Property Let Provincia(ByVal strValue As String)
    strPro = strValue
End Property

Public Property Get Telefono() As String
    Telefono = strTel
End Property

Public Property Let Telefono(ByVal strValue As String)
    strTel = strValue
End Property

Public Property Get Interno() As String
    Interno = strInt
End Property

Public Property Let Interno(ByVal strValue As String)
    strInt = strValue
End Property

Public Property Get Fax() As String
    Fax = strFax
End Property

Public Property Let Fax(ByVal strValue As String)
    strFax = strValue
End Property

Public Property Get E_Mail() As String
    E_Mail = strEma
End Property

Public Property Let E_Mail(ByVal strValue As String)
    strEma = strValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetList() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT Empresa From Empresas"
    Set rst = db.OpenRecordset(strSQL)
    Set GetList = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetData(strUsu As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String;"
    strSQL = strSQL & "SELECT * FROM Empresas "
    strSQL = strSQL & "WHERE Empresa=[Usu]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataEM" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataEM")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataEM", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Function GetDataID(strID As Long) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [IDE] Long;"
    strSQL = strSQL & "SELECT Empresa FROM Empresas "
    strSQL = strSQL & "WHERE ID=[IDE]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataEMID" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataEMID")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataEMID", strSQL)
        End If
    End With
    qdfDummy.Parameters("IDE") = strID
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataID = rst
End Function

Public Sub ChangeName(strEmp As String, strCha As String)
    Dim rst As Recordset
    Set rst = GetData(strEmp)
    With rst
        If .EOF And .BOF Then
        Else
            .Edit
            !Empresa = strCha
            .Update
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Save(strEmp As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strEmp)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !Empresa = Empresa '35
        Else
            .Edit
        End If
        !Rubro = Rubro ' 30
        !CUIT = CUIT ' 13
        !Calle = Calle ' 20
        !Numero = Numero ' 5
        !Piso = Piso ' 3
        !Localidad = Localidad ' 20
        !CodPos = CodPos ' 8
        !Oficina = Oficina ' 10
        !Partido = Partido ' 20
        !Provincia = Provincia ' 20
        !Telefono = Telefono ' 25
        !Fax = Fax ' 12
        !E_Mail = E_Mail '30
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Import()
    Dim dbImp As Database
    Dim rst1 As Recordset
    Dim rst2 As Recordset
    Set dbImp = OpenDatabase(strPathEmp & strDataEmp)
    Set rst1 = dbImp.OpenRecordset("Empresas")
    Set rst2 = db.OpenRecordset("Empresas")
    With rst2
        If .EOF And .BOF Then
        
        Else
            Do Until .EOF
                .Delete
                .MoveNext
            Loop
        End If
    End With
    With rst1
        If .EOF And .BOF Then
        
        Else
            Do Until .EOF
                If !Asp = True Then
                    rst2.AddNew
                    rst2!Empresa = !Empresa
                    rst2!Planta = !Planta
                    rst2!Rubro = !Rubro
                    rst2!CUIT = !CUIT
                    rst2!Calle = !Calle
                    rst2!Numero = !Numero
                    rst2!Piso = !Piso
                    rst2!Localidad = !Localidad
                    rst2!CodPos = !CodPos
                    rst2!Oficina = !Oficina
                    rst2!Partido = !Partido
                    rst2!Provincia = !Provincia
                    rst2!Telefono = !Telefono
                    rst2!Fax = !Fax
                    rst2!E_Mail = !E_Mail
                    rst2!IndusNro = !IndusNro
                    rst2!Expediente = !Expediente
                    rst2!Asp = !Asp
                    rst2.Update
                End If
                .MoveNext
            Loop
        End If
    End With
    rst1.Close
    Set rst1 = Nothing
    rst2.Close
    Set rst2 = Nothing
End Sub

Public Sub Delete(strEmp As String)
    Dim rst As Recordset
    Set rst = GetData(strEmp)
    With rst
        If .EOF And .BOF Then
        
        Else
            .Delete
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub
Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub
