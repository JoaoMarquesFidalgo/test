VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datNTZona"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "soap.datNTZona"


Public Function rsSelect(strcdzona As String) As String

102 On Error GoTo rsSelectErr
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTZona)
108     rsSelect = RST2XML(objMTS.rsSelect(strcdzona))
110     Exit Function
    
114 rsSelectErr:
116     TrataErrRaise cstrCLASSE, "rsSelect"
End Function
Public Function rsSelectCdZona(strzona As String) As String

102 On Error GoTo rsSelectCdZonaErr
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTZona)
108     rsSelectCdZona = RST2XML(objMTS.rsSelectCdZona(strzona))
110 Exit Function
    
114 rsSelectCdZonaErr:
116     TrataErrRaise cstrCLASSE, "rsSelectCdZona"
End Function

Public Function rsSelectAll() As String
100     On Error GoTo rsSelectAllErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatNTZona)
106     rsSelectAll = RST2XML(objMTS.rsSelectAll())
    
110     Exit Function
    
114 rsSelectAllErr:
116     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

Public Function rsSelectDetZona(DeterZona As String) As String
100   On Error GoTo rsSelectDetZonaErr
    
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTZona)
108     rsSelectDetZona = RST2XML(objMTS.rsSelectDetZona(DeterZona))
    
112   Exit Function
  
116 rsSelectDetZonaErr:
118   TrataErrRaise cstrCLASSE, "rsSelectDetZona"
End Function





Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

