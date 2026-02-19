VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "busBanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "RVB_UniqueId" ,"378507E300CC"
Attribute VB_Ext_KEY = "RVB_ModelStereotype" ,"Class Module"
Option Explicit

Private Const cstrCLASSE = "busBanco"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property

'##ModelId=3B1662CD02CF
Public Function strCheckBanco(ByVal strCodBanco As String, _
                     Optional ByVal strXmlTabelaBanco As String = "") As String

100     Dim objDatNTBanco As schdatnt.datntbanco
102     Dim rs As Recordset
    
106     On Error GoTo ErrorHandler
    
110     If strXmlTabelaBanco <> "" Then
112         Set rs = XML2RST(strXmlTabelaBanco)
114         rs.Find "cdbanco='" & strCodBanco & "'"
116     Else
118       Set objDatNTBanco = iiCreateObject(CdatNTBanco)
120         Set rs = objDatNTBanco.rsSelect(strCodBanco)
122     End If
    
126     If rs.EOF = True Then
128         strCheckBanco = "2004"
130     End If
    
        Set objDatNTBanco = Nothing
138     iiSetComplete
140     Exit Function
142 ErrorHandler:
144     iiSetAbort
    
148     TrataErrRaise cstrCLASSE, "strCheckBanco"
    
End Function

Public Function strValidarBanco(ByVal strCodBanco As String, _
                       Optional ByVal strCodBancoNomeExterno As String = "", _
                       Optional ByVal strXmlTabelaBanco As String = "") As String

106 Dim strErro As String

110 On Error GoTo ErrorHandler

    
116     If IsNull(strCodBanco) = True Or strCodBanco = "" Then
118         strErro = "2001"
120     Else
122         If IsNumeric(strCodBanco) = False Then
124             strErro = "2002"
126         Else
128             If Len(Trim(strCodBanco)) > 4 Then
130                 strErro = "2003"
132             Else
134                 strErro = strCheckBanco(strCodBanco, strXmlTabelaBanco)
136                 If strErro = "" Then
                        'No caso de termos passado o código de banco do nome externo, então os dois códigos devem ser iguais
140                     If strCodBanco <> strCodBancoNomeExterno And strCodBancoNomeExterno <> "" Then
142                         strErro = "2005"
144                     End If
146                 End If
148             End If
150         End If
152     End If
154     strValidarBanco = strErro
156     iiSetComplete
    
160     Exit Function
162 ErrorHandler:
164     iiSetAbort
    
168     TrataErrRaise cstrCLASSE, "strValidarBanco"
    
End Function
