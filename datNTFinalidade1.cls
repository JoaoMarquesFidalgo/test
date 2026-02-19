VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datNTFinalidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "soap.datNTFinalidade"

Public Function rsSelect(strCdFinalidade As String) As String
100   On Error GoTo rsSelectErr
  
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTFinalidade)
108     rsSelect = RST2XML(objMTS.rsSelect(strCdFinalidade))
110   Exit Function
  
114 rsSelectErr:
116     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As String
100   On Error GoTo rsSelectAllErr
    
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTFinalidade)
108     rsSelectAll = RST2XML(objMTS.rsSelectAll())
  
112   Exit Function
    
116 rsSelectAllErr:
118     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function


Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

