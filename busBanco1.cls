VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "busBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "soap.busBanco"

'##ModelId=3B1662CD0239
Public Function strInsert(ByVal strCdBanco As String, _
                          ByVal strdsbanco As String, _
                          ByVal strdabanco As String, _
                          ByVal strendbanco As String, _
                          ByVal strlocbanco As String, _
                          ByVal strCdPostal As String, _
                          ByVal strtrfbanco As String, _
                          ByVal strMetodoCalc As String, _
                          ByVal strUserID As String) As String
100     On Error GoTo ErrorHandler
102     Dim objMTS As Object
104     Set objMTS = iiCreateObject(CbusBanco)
106     strInsert = (objMTS.strInsert(strCdBanco, strdsbanco, strdabanco, _
                                      strendbanco, strlocbanco, strCdPostal, _
                                      strtrfbanco, strMetodoCalc, strUserID))
    
114     Exit Function
116 ErrorHandler:
118     TrataErrRaise cstrCLASSE, "strInsert"

End Function

Public Function strUpdate(ByVal strCdBanco As String, _
                          ByVal strdsbanco As String, _
                          ByVal strdabanco As String, _
                          ByVal strendbanco As String, _
                          ByVal strlocbanco As String, _
                          ByVal strCdPostal As String, _
                          ByVal strtrfbanco As String, _
                          ByVal strMetodoCalc As String, _
                          ByVal strUserID As String) As String

102     On Error GoTo ErrorHandler
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CbusBanco)
108     strUpdate = (objMTS.strUpdate(strCdBanco, strdsbanco, strdabanco, _
                                      strendbanco, strlocbanco, strCdPostal, _
                                      strtrfbanco, strMetodoCalc, strUserID))
    
116     Exit Function
118 ErrorHandler:
120     TrataErrRaise cstrCLASSE, "strUpdate"

End Function

Public Function strDelete(strCdBanco As String) As String
    
102     On Error GoTo ErrorHandler
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CbusBanco)
108     strDelete = (objMTS.strDelete(strCdBanco))
    
112     Exit Function

116 ErrorHandler:
118     TrataErrRaise cstrCLASSE, "strDelete"

End Function

Public Function strCheckBanco(ByVal strCodBanco As String, _
                              ByVal strXmlTabelaBanco As String) As String
    
102     On Error GoTo ErrorHandler
    
106     Dim objMTS As Object
108     Set objMTS = iiCreateObject(CbusBanco)
110     strCheckBanco = (objMTS.strCheckBanco(strCodBanco, strXmlTabelaBanco))
   
114     Exit Function
116 ErrorHandler:
118     TrataErrRaise cstrCLASSE, "strCheckBanco"
    
End Function

Public Function strValidarBanco(ByVal strCodBanco As String, _
                                ByVal strCodBancoNomeExterno As String, _
                                ByVal strXmlTabelaBanco As String) As String

102 On Error GoTo ErrorHandler
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CbusBanco)
108     strValidarBanco = (objMTS.strValidarBanco(strCodBanco, strCodBancoNomeExterno, strXmlTabelaBanco))
    
112     Exit Function

116 ErrorHandler:
118     TrataErrRaise cstrCLASSE, "strValidarBanco"
    
End Function

Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

