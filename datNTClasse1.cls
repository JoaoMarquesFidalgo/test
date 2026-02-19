VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datNTClasse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "soap.datNTClasse"

Public Function rsSelect(strClBonifica As String) As String
   
102     On Error GoTo rsSelectErr
   
106     Dim objdatNtBanco As Object
108     Set objdatNtBanco = iiCreateObject(CdatNTClasse)
110     rsSelect = RST2XML(objdatNtBanco.rsSelect(strClBonifica))
    
114     Exit Function
    
118 rsSelectErr:
120     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As String
    
102     On Error GoTo rsSelectAllErr
104     Dim objdatNtBanco As Object
106     Set objdatNtBanco = iiCreateObject(CdatNTClasse)
108     rsSelectAll = RST2XML(objdatNtBanco.rsSelectAll())
    
112     Exit Function

116 rsSelectAllErr:
118 TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function


Public Function intGetClasse(ByVal intAno As Integer, _
                             ByVal dblRABC As Double, _
                             ByVal strSistema As String) As Integer

102 On Error GoTo ErrorHandler
104     Dim objdatNtBanco As Object
106     Set objdatNtBanco = iiCreateObject(CdatNTClasse)
108     intGetClasse = (objdatNtBanco.intGetClasse(intAno, dblRABC, strSistema))
110     Exit Function
    
114 ErrorHandler:
116     TrataErrRaise cstrCLASSE, "intGetClasse"
End Function


Public Function rsSelectAllClasseLimite() As String
    
102     On Error GoTo rsSelectAllErr
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTClasse)
108     rsSelectAllClasseLimite = RST2XML(objMTS.rsSelectAllClasseLimite())
    
112     Exit Function

116 rsSelectAllErr:
118 TrataErrRaise cstrCLASSE, "rsSelectAllClasseLimite"
End Function
Public Function rsGetClasseAno(ByVal intAno As Integer, _
                               ByVal strClBonifica As String, _
                               ByVal strSistema As String) As String
    
102     On Error GoTo rsSelectAllErr
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTClasse)
108     rsGetClasseAno = RST2XML(objMTS.rsGetClasseAno(intAno, strClBonifica, strSistema))
    
112     Exit Function

116 rsSelectAllErr:
118 TrataErrRaise cstrCLASSE, "rsGetClasseAno"
End Function
Public Function rsSelectClasseLimitebySistema(ByVal strSistema As String) As String
    
102     On Error GoTo rsSelectAllErr
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTClasse)
108     rsSelectClasseLimitebySistema = RST2XML(objMTS.rsSelectClasseLimitebySistema(strSistema))
    
112     Exit Function

116 rsSelectAllErr:
118 TrataErrRaise cstrCLASSE, "rsGetClasseAno"
End Function


Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

