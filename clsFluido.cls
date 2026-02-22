VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsFluido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strNom As String
Private sngM As Single
Private sngk As Single
Private sngSGG As Single
Private sngSGL As Single
Private sngZ As Single
Private lngInf As Long
Private lngEbu As Long
Private sngDen As Single

Public Property Get Nombre() As String
    Nombre = strNom
End Property

Public Property Let Nombre(ByVal strValue As String)
    strNom = strValue
End Property

Public Property Get M() As Single
    M = sngM
End Property

Public Property Let M(ByVal sngValue As Single)
    sngM = sngValue
End Property

Public Property Get k() As Single
    k = sngk
End Property

Public Property Let k(ByVal sngValue As Single)
    sngk = sngValue
End Property

Public Property Get SGG() As Single
    SGG = sngSGG
End Property

Public Property Let SGG(ByVal sngValue As Single)
    sngSGG = sngValue
End Property

Public Property Get SGL() As Single
    SGL = sngSGL
End Property

Public Property Let SGL(ByVal sngValue As Single)
    sngSGL = sngValue
End Property

Public Property Get Z() As Single
    Z = sngZ
End Property

Public Property Let Z(ByVal sngValue As Single)
    sngZ = sngValue
End Property

Public Property Get PuntoInf() As Long
    PuntoInf = lngInf
End Property

Public Property Let PuntoInf(ByVal lngValue As Long)
    lngInf = lngValue
End Property

Public Property Get PuntoEbul() As Long
    PuntoEbul = lngEbu
End Property

Public Property Let PuntoEbul(ByVal lngValue As Long)
    lngEbu = lngValue
End Property

Public Property Get Densidad() As Single
    Densidad = sngDen
End Property

Public Property Let Densidad(ByVal sngValue As Single)
    sngDen = sngValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetList() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    strSQL = "SELECT Nombre From Fluidos"
    Set rst = db.OpenRecordset(strSQL)
    Set GetList = rst
End Function

Public Function GetData(strNom As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [Nom] String;"
    strSQL = strSQL & "SELECT * FROM Fluidos "
    strSQL = strSQL & "WHERE Nombre=[Nom]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataFL" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataFL")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataFL", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nom") = strNom
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

'Public Sub Save(strUsu As String)
'    Dim rst As Recordset
'    Set rst = GetDataUS(strUsu)
'    With rst
'        If .EOF And .BOF Then
'            .AddNew
'            ! =
'        Else
'            .Edit
'        End If
'        !Clase = Clase
'        !MarcaEst = MarcaEst
'        !RubroEst = RubroEst
'        !DireccionEst = DireccionEst
'        !NumeroEst = NumeroEst
'        !TelefonoEst = TelefonoEst
'        !CodPosEst = CodPosEst
'        !CiudadEst = CiudadEst
'        !PartidoEst = PartidoEst
'        !ProvinciaEst = ProvinciaEst
'        !EMailEst = EMailEst
'        !ContactoEst = ContactoEst
'        .Update
'    End With
'    rst.Close
'    Set rst = Nothing
'End Sub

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

