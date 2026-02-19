VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "busFicheiro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "busFicheiro"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property

Public Function dblSelectNextFileNumber(ByVal strTipoFicheiro As String) As Double
                               
100     On Error GoTo ErrorHandler
102     Dim objDatWTFicheiro As schdatwt.datWTFicheiro
    
106     Set objDatWTFicheiro = iiCreateObject(CdatWTFicheiro)
108     dblSelectNextFileNumber = objDatWTFicheiro.dblSelectContadoresNextFileNumber(strTipoFicheiro)
109     Set objDatWTFicheiro = Nothing
    
         
'Comentário em 18-06-2008
'Foram comentadas as linhas de código seguintes.
      
    
'        'Para que é que isto serve?
'        'Resposta: os números sequenciais vão de 1 a 999
'        'Quando chega a 1000 deve voltar a 1
'        'Como para efeitos de BD guardamos o número todo,
'        'e para efeitos de ficheiro só os 3 últimos dígitos,
'        'não podemos permitir números acabados em 000
'
'110     strZeros = "000000000000000000000000000000000000000000"
'
'126     If Right(CStr(dblSelectNextFileNumber), lngTamanhoNumero) = Left(strZeros, lngTamanhoNumero) Then
'128         dblSelectNextFileNumber = dblSelectNextFileNumber + 1
'130     End If
    
134     iiSetComplete
    ' CSErrorHandler begin - please do not modify or remove this line
138 Exit Function
140 ErrorHandler:
    
144     iiSetAbort
146     TrataErrRaise cstrCLASSE, "dblSelectNextFileNumber"
End Function

Public Function intSelectLastErrorFile(strCdbanco As String) As Integer
    ' Devolve o próximo número sequencial de uma ficheiro de erros
102     On Error GoTo ErrorHandler
104     Dim cls As schDATNT.datNTFicheiro
    
108     Set cls = iiCreateObject(CdatNTFicheiro)
110     intSelectLastErrorFile = cls.intSelectLastErrorFile(strCdbanco)
    
114     iiSetComplete
    ' CSErrorHandler begin - please do not modify or remove this line
118 Exit Function
120 ErrorHandler:
    
124     iiSetAbort
126     TrataErrRaise cstrCLASSE, "intSelectLastErrorFile"
End Function


Public Function strSelectDataCriacao(strCodBanco As String) As String
    ' Devolve a data/hora de criação do último ficheiro da IC
102     On Error GoTo ErrorHandler
    
106     Dim clsFich As schDATNT.datNTFicheiro
    
110     Set clsFich = iiCreateObject(CdatNTFicheiro)
112     strSelectDataCriacao = clsFich.strSelectDataCriacao(strCodBanco)
    
116     iiSetComplete
    
    
    
    ' CSErrorHandler begin - please do not modify or remove this line
126 Exit Function
128 ErrorHandler:
130     TrataErrRaise cstrCLASSE, "strSelectDataCriacao"
End Function
