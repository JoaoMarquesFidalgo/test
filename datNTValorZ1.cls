VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datNTValorZ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "soap.DatNTvalorZ"


Public Function rsSelect(ByVal dtmDdtinicio As Date) As String
100   On Error GoTo SelectValZErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatNTValorZ)
106     rsSelect = RST2XML(objMTS.rsSelect(dtmDdtinicio))
    
110   Exit Function
  
114 SelectValZErr:
116   TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As String
100   On Error GoTo SelectAllValZErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatNTValorZ)
106     rsSelectAll = RST2XML(objMTS.rsSelectAll())
108   Exit Function
  
112 SelectAllValZErr:
114   TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function
Public Function MaxDateValorZ() As String
100   On Error GoTo MaxDateValZErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatNTValorZ)
106     MaxDateValorZ = RST2XML(objMTS.MaxDateValorZ())
108   Exit Function
  
112 MaxDateValZErr:
114   TrataErrRaise cstrCLASSE, "MaxDateValorZ"
End Function



Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

