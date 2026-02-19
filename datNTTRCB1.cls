VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datNTTRCB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "soap.datNTTRCB"

Public Function rsSelect(ByVal dtmDtinicio As Date) As String

102   On Error GoTo SelectTRCBErr
  
106     Dim objMTS As Object
108     Set objMTS = iiCreateObject(CdatNTTRCB)
110     rsSelect = RST2XML(objMTS.rsSelect(dtmDtinicio))
    
114   Exit Function
  
118 SelectTRCBErr:
120     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As String
100   On Error GoTo SelectAllTRCBErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatNTTRCB)
106     rsSelectAll = RST2XML(objMTS.rsSelectAll())
108   Exit Function
  
112 SelectAllTRCBErr:
114   TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function


Public Function MaxDateTRCB() As String
100   On Error GoTo MaxDateTRCBErr
  
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTTRCB)
108     MaxDateTRCB = RST2XML(objMTS.MaxDateTRCB())
110   Exit Function

114 MaxDateTRCBErr:
116   TrataErrRaise cstrCLASSE, "MaxDateTRCB"
End Function




Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

