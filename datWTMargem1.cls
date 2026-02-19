VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datWTMargem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "soap.datWTMargem"


Public Function intUpdate(CdSistema As String, _
                          ValMinEuro As Double, _
                          ValMaxEuro As Double, _
                          strUserID As String) As Integer
100   On Error GoTo UpdateMargemErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatWTMargem)
106     intUpdate = (objMTS.intUpdate(CdSistema, ValMinEuro, _
                                      ValMaxEuro, strUserID))
110   Exit Function
  
114 UpdateMargemErr:
116     TrataErrRaise cstrCLASSE, "intUpdate"
End Function

Public Function rsSelectMargem(CdSistema As String) As String
100   On Error GoTo rsMargemDefaultErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatWTMargem)
106     rsSelectMargem = RST2XML(objMTS.rsSelectMargem(CdSistema))
108   Exit Function

112 rsMargemDefaultErr:
114     TrataErrRaise cstrCLASSE, "rsSelectMargem"
End Function
Public Function rsSelectAll() As String
100   On Error GoTo rsMargemDefaultErr
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CdatWTMargem)
106     rsSelectAll = RST2XML(objMTS.rsSelectAll())
108   Exit Function

112 rsMargemDefaultErr:
114     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function





Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

