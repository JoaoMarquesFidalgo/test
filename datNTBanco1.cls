VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datNTBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "soap.datNTBanco"


Public Function rsSelect(strCdBanco As String) As String
100     On Error GoTo SelectBancoErr
    
104     Dim objdatNtBanco As Object
106     Set objdatNtBanco = iiCreateObject(CdatNTBanco)
    
110     rsSelect = RST2XML(objdatNtBanco.rsSelect(strCdBanco))
        
114     Exit Function

118 SelectBancoErr:
120     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsFindBanco(strdsbanco As String) As String
100     On Error GoTo FindBancoErr
    
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTBanco)
    
110     rsFindBanco = RST2XML(objMTS.rsFindBanco(strdsbanco))
    
    
116     Exit Function
    
120 FindBancoErr:
122     TrataErrRaise cstrCLASSE, "rsFindBanco"
End Function

'##ModelId=3B1662CF00C9
Function rsSelectBancosBalcoes() As String
100     On Error GoTo SelectBancosBalcoesErr
    
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTBanco)
    
110     rsSelectBancosBalcoes = RST2XML(objMTS.rsSelectBancosBalcoes())

114     Exit Function
    
118 SelectBancosBalcoesErr:
120     TrataErrRaise cstrCLASSE, "rsSelectBancosBalcoes"
End Function

'##ModelId=3B1662CF00DD
Public Function rsSelectAll() As String
100     On Error GoTo SelectAllErr
    
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTBanco)
    
110     rsSelectAll = RST2XML(objMTS.rsSelectAll())

114     Exit Function

118 SelectAllErr:
120     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function
Public Function rsSelectTblMapas_by_Code(ByVal strcode As String) As String

102   On Error GoTo rsSelectTblMapas_by_CodeErr
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatNTBanco)
    
110     rsSelectTblMapas_by_Code = RST2XML(objMTS.rsSelectTblMapas_by_Code(strcode))
  
114     Exit Function
    
118 rsSelectTblMapas_by_CodeErr:
120     TrataErrRaise cstrCLASSE, "rsSelectTblMapas_by_Code"
End Function






Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

