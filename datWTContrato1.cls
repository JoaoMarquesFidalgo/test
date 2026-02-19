VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "datWTContrato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "soap.datWTContrato"
Public Function booInsertContrato(ByVal strBanco As String, ByVal strBalcao As String, _
                                  ByVal strContrato As String, ByVal strFase As String, _
                                  ByVal strFinalidade As String, ByVal dtDataForma As Date, _
                                  ByVal dblMontante As Double, ByVal strzona As String, _
                                  ByVal strStatus As String, _
                                  ByVal strSistema As String, ByVal strRegime As String, _
                                  ByVal strClasse As String, ByVal dtFim As Date, _
                                  ByVal strPeriodicidade As String, ByVal dtValJust As Date, _
                                  ByVal strBanco_ant As String, ByVal strBalcao_ant As String, _
                                  ByVal strContrato_ant As String, ByVal dtFormaInicial As Date, _
                                  ByVal strUsername As String, ByVal bytCdFaseCalculo, _
                                  ByVal dblNumProcessamento As Double, ByVal bytAnosSomaCalc As Byte, _
                                  ByVal dtEntradaSistema As Date, _
                                  ByVal strSituacao As String) As Boolean


104 On Error GoTo ErrorHandler
106     Dim objMTS As Object
108     Set objMTS = iiCreateObject(CdatWTContrato)
110     booInsertContrato = (objMTS.booInsertContrato(strBanco, strBalcao, _
                                                    strContrato, strFase, _
                                                    strFinalidade, dtDataForma, _
                                                    dblMontante, strzona, _
                                                    strStatus, _
                                                    strSistema, strRegime, _
                                                    strClasse, dtFim, _
                                                    strPeriodicidade, dtValJust, _
                                                    strBanco_ant, strBalcao_ant, _
                                                    strContrato_ant, dtFormaInicial, _
                                                    strUsername, bytCdFaseCalculo, _
                                                    dblNumProcessamento, bytAnosSomaCalc, _
                                                    dtEntradaSistema, _
                                                    strSituacao))
138     Exit Function
140 ErrorHandler:
142     booInsertContrato = False
144     TrataErrRaise cstrCLASSE, "booInsertContrato"
End Function


Public Function booUpdateAlteraveis(ByVal strBanco As String, _
                                    ByVal strBalcao As String, _
                                    ByVal strContrato As String, _
                                    ByVal strRegime As String, _
                                    ByVal dtmDtTermo As Date, _
                                    ByVal strPeriodicidade As String, _
                                    ByVal strClasse As String, _
                                    ByVal strSistema As String, _
                                    ByVal strFase As String, _
                                    ByVal strUsername As String, _
                                    ByVal dblcapitalCalcIni As Double, _
                                    ByVal dtmDataCalcIni As Date, _
                                    ByVal dblBonifIniIC As Double) As Boolean



106 On Error GoTo ErrorHandler
108     Dim objMTS As Object
110     Set objMTS = iiCreateObject(CdatWTContrato)
112     booUpdateAlteraveis = (objMTS.booUpdateAlteraveis(strBanco, _
                                                        strBalcao, _
                                                        strContrato, _
                                                        strRegime, _
                                                        dtmDtTermo, _
                                                        strPeriodicidade, _
                                                        strClasse, _
                                                        strSistema, _
                                                        strFase, _
                                                        strUsername, _
                                                        dblcapitalCalcIni, _
                                                        dtmDataCalcIni, _
                                                        dblBonifIniIC))
138     Exit Function
    
142 ErrorHandler:
144     TrataErrRaise cstrCLASSE, "booUpdateAlteraveis"
End Function

Public Function booInsertCondicional(ByVal cdBanco As String, _
                                     ByVal cdBalcao As String, _
                                     ByVal numContrato As String, _
                                     ByVal cdSituacao As String, _
                                     ByVal cdBancoDep As String, _
                                     ByVal cdBalcaoDep As String, _
                                     ByVal numContratoDep As String) As Boolean



106 On Error GoTo ErrorHandler
108     Dim objMTS As Object
110     Set objMTS = iiCreateObject(CdatWTContrato)
112     booInsertCondicional = (objMTS.booInsertCondicional(cdBanco, _
                                                        cdBalcao, _
                                                        numContrato, _
                                                        cdSituacao, _
                                                        cdBancoDep, _
                                                        cdBalcaoDep, _
                                                        numContratoDep))

128     Exit Function
        
132 ErrorHandler:
134     booInsertCondicional = False
136     TrataErrRaise cstrCLASSE, "booInsertCondicional"
End Function

Public Function booDeleteCondicional(ByVal id As Double) As Boolean
100 On Error GoTo ErrorHandler
    
104     Exit Function
        
108 ErrorHandler:
110     TrataErrRaise cstrCLASSE, "booDeleteCondicional"
End Function




Public Function booUpdateJustificativo(ByVal strBanco As String, _
                                        ByVal strBalcao As String, _
                                        ByVal strContrato As String, _
                                        ByVal dtmDtJust As Date, _
                                        ByVal strClasse As String, _
                                        ByVal strUsername As String) As Boolean
                                    

104 On Error GoTo ErrorHandler
106     Dim objMTS As Object
108     Set objMTS = iiCreateObject(CdatWTContrato)
110     booUpdateJustificativo = (objMTS.booUpdateJustificativo(strBanco, _
                                                         strBalcao, _
                                                         strContrato, _
                                                         dtmDtJust, _
                                                         strClasse, _
                                                         strUsername))
                                                   
    
126     Exit Function
        
130 ErrorHandler:
132     booUpdateJustificativo = False
134     TrataErrRaise cstrCLASSE, "booUpdateJustificativo"
End Function

Public Function booUpdateFaseEmprestimo(ByVal strBanco As String, _
                                        ByVal strBalcao As String, _
                                        ByVal strContrato As String, _
                                        ByVal strCdFase As String) As Boolean

102 On Error GoTo ErrorHandler
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatWTContrato)
108     booUpdateFaseEmprestimo = (objMTS.booUpdateFaseEmprestimo(strBanco, _
                                                                    strBalcao, _
                                                                    strContrato, _
                                                                    strCdFase))
116     Exit Function
    
120 ErrorHandler:

124     TrataErrRaise cstrCLASSE, "booUpdateFaseEmprestimo"
End Function



Public Function booUpdateStContrato(ByVal strBanco As String, _
                                    ByVal strBalcao As String, _
                                    ByVal strContrato As String, _
                                    ByVal strStContrato As String, _
                                    ByVal strUsername As String, _
                                    ByVal strDtAcesso As String) As Boolean


104 On Error GoTo ErrorHandler
106     Dim objMTS As Object
108     Set objMTS = iiCreateObject(CdatWTContrato)
110     booUpdateStContrato = (objMTS.booUpdateStContrato(strBanco, _
                                                         strBalcao, _
                                                         strContrato, _
                                                         strStContrato, _
                                                         strUsername, _
                                                         strDtAcesso))
122     Exit Function
    
126 ErrorHandler:
128     TrataErrRaise cstrCLASSE, "booUpdateStContrato"
End Function

Public Function booDeleteContrato(ByVal strBanco As String, _
                                  ByVal strBalcao As String, _
                                  ByVal strContrato As String) As Boolean

102 On Error GoTo ErrorHandler
    
106     Dim objMTS As Object
108     Set objMTS = iiCreateObject(CdatWTContrato)
110     booDeleteContrato = (objMTS.booDeleteContrato(strBanco, _
                                                    strBalcao, _
                                                    strContrato))
116     Exit Function
    
120 ErrorHandler:
122     TrataErrRaise cstrCLASSE, "booDeleteContrato"
End Function

Public Function booReporHistorico(ByVal strBanco As String, _
                                  ByVal strBalcao As String, _
                                  ByVal strContrato As String, _
                                  ByVal strUsername As String, _
                                  ByVal dblNumSeqMinimo As Double) As Boolean


104 On Error GoTo ErrorHandler
106     Dim objMTS As Object
108     Set objMTS = iiCreateObject(CdatWTContrato)
110     booReporHistorico = (objMTS.booReporHistorico(strBanco, _
                                                    strBalcao, _
                                                    strContrato, _
                                                    strUsername, _
                                                    dblNumSeqMinimo))
120     Exit Function
    
124 ErrorHandler:
126     TrataErrRaise cstrCLASSE, "booReporHistorico"
End Function

Public Function booUpdateSituacaoContrato(ByVal strBanco As String, _
                                          ByVal strBalcao As String, _
                                          ByVal strContrato As String) As Boolean

102 On Error GoTo ErrorHandler
104     Dim objMTS As Object
106     Set objMTS = iiCreateObject(CdatWTContrato)
108     booUpdateSituacaoContrato = (objMTS.booUpdateSituacaoContrato(strBanco, _
                                                            strBalcao, _
                                                            strContrato))
                                                
116     Exit Function
    
120 ErrorHandler:
122     TrataErrRaise cstrCLASSE, "booUpdateSituacaoContrato"
End Function



Private Sub Class_Initialize()
100      Dim objCN As busCS
102      Set objCN = CreateObject("SCHSOAP.busCS")
End Sub

