VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datNTRegime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "soap.datNTRegime"


Public Function rsSelect(strCdRegime) As String
100     On Error GoTo rsSelectErr
    
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTRegime)
108     rsSelect = RST2XML(objMTS.rsSelect(strCdRegime))
    
112     Exit Function

116 rsSelectErr:
118     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As String
100     On Error GoTo rsSelectAllErr
    
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTRegime)
108     rsSelectAll = RST2XML(objMTS.rsSelectAll())
    
112     Exit Function
    
116 rsSelectAllErr:
118     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

Public Function rsSelectBonific() As String
100   On Error GoTo rsSelectBonificErr
  
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTRegime)
108     rsSelectBonific = RST2XML(objMTS.rsSelectBonific())
  
112   Exit Function
  
116 rsSelectBonificErr:
118   TrataErrRaise cstrCLASSE, "rsSelectBonific"
End Function


Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

