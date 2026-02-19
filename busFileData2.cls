VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 4  'RequiresNewTransaction
END
Attribute VB_Name = "busFileData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "busfileData"


Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


'Validação de linha de header do ficheiro

Public Function strValidarHeader(ByVal strLinha As String, _
                                 ByVal strFilename As String, _
                                 ByVal in_dtmDataSistema As Date, _
                        Optional ByVal strXmlTabelaBanco As String = "") As String

102 Dim strErro As String
104 Dim strArr() As String
106 Dim oCls As schBUS.busBanco

110 On Error GoTo ErrorHandler
    
    
116     strErro = ""
    
    
122     Set oCls = iiCreateObject(CbusBanco)
    
126     strArr = Split(strLinha, "|")
    
130     If blnValFieldSize(strErro, _
                           strLinha, _
                           strSizeHeader, _
                           strIniErroHeader) Then
                     
            'Validação banco
142         strErro = strComposeErro(strErro, _
            oCls.strValidarBanco(strArr(1), Left(Right(strFilename, 8), 4), strXmlTabelaBanco))
            Set oCls = Nothing
            
            'Validação Nº sequência
148         strErro = strComposeErro(strErro, _
            strValNumSeqFicheiro(strArr(3), Right(strFilename, 3)))
            'Validação Data e Hora e Ano Mês
154         strErro = strComposeErro(strErro, _
            strValDataHora(strArr(4), strArr(5), in_dtmDataSistema))
            'Validação do tipo de ficheiro
160         strErro = strComposeErro(strErro, _
            strValTipoFile(strArr(6), True))
164     End If
    
168     strValidarHeader = strErro
    
172     iiSetComplete
174     Exit Function
    
178 ErrorHandler:
180     iiSetAbort
    
    
    
188     TrataErrRaise cstrCLASSE, "strValidarHeader"
End Function



'Validar trailer de ficheiro
'Parametros:
'strLinha -> Conteudo da linha de trailer
'lngValorObtido() -> array com total de registos do ficheiro, e que foi sendo incrementado,
'                    pelo programa de validação, ao longo do processamento
'                    Este array tem 5 elementos:
'                          0 - Total de registos do ficheiro
'                          1 - Total de registos do ficheiro, do tipo 1 (dados fixos do contrato)
'                          2 - Total de registos do ficheiro, do tipo 2 (dados alteráveis do contrato)
'                          3 - Total de registos do ficheiro, do tipo 3 (dados do agregado familiar)
'                          4 - Total de registos do ficheiro, do tipo 4 (dados da execução mensal)
'strCodBanco      -> Código de banco indicado no header do ficheiro
'strNumSeq        -> Número de sequência do ficheiro indicado no header do ficheiro

Public Function strValidarTrailler(ByVal strLinha As String, _
                                   ByRef lngValorObtido() As Long, _
                                   ByVal strCodBanco As String, _
                                   ByVal strNumSeq As String, _
                          Optional ByVal strXmlTabelaBanco As String = "") As String

102 Dim strErro As String
104 Dim strArr() As String
106 Dim oCls As schBUS.busBanco

110 Dim i As Integer
112 On Error GoTo ErrorHandler
    
116     strErro = ""
    
120     Set oCls = iiCreateObject(CbusBanco)
    
124     strArr = Split(strLinha, "|")
        'Validar o nº de campos

130     If blnValFieldSize(strErro, _
                            ByVal strLinha, _
                            strSizeTrailer, _
                            strIniErroTrailer) Then
            'Validar o código do banco
140         strErro = oCls.strValidarBanco(strArr(1), strCodBanco, strXmlTabelaBanco)
        
            'Validar o nº de sequência
146         strErro = strComposeErro(strErro, _
            strValNumSeqFicheiro(strArr(2), strNumSeq))
        
        
154         For i = 3 To 7
            
                'Validar se o total indicado no trailer é igual ao total que foi obtido ao longo
                'do processamento
162             strErro = strComposeErro(strErro, _
                                         strValTotal(strArr(i), _
                                                     lngValorObtido(i - 3), _
                                                     50 + i + 2)) ' Os códigos de erro começam por 55, 56, 57, 58, 59
170         Next
172     End If
    
176     strValidarTrailler = strErro
    
        If Not oCls Is Nothing Then
            Set oCls = Nothing
        End If
    
180     Exit Function
    
184 ErrorHandler:
    
188     TrataErrRaise cstrCLASSE, "strValidarTrailler"
End Function


'Validar se o valor em strValor é igual ao valor de lngValorObtido
            
Private Function strValTotal(ByVal strValor As String, _
                             ByVal lngValorObtido As Long, _
                             ByVal intErroInicial As Integer) As String
100     On Error GoTo ErrorHandler
    
104     Dim strInicio As String
106     strInicio = Format(intErroInicial, "00")
108     If schCDbl(strValor) <> lngValorObtido Then
110         strValTotal = strInicio & "04"
112     Else
114         strValTotal = ""
116     End If

    ' CSErrorHandler begin - please do not modify or remove this line
122 Exit Function
124 ErrorHandler:
126     iiSetAbort
    
130     TrataErrRaise cstrCLASSE, "strValTotal"
End Function

Private Function strValNumSeqFicheiro(ByVal strNumero As String, _
                                      ByVal strNumExternoFicheiro As String) As String
100 Dim strErro As String



108 On Error GoTo ErrorHandler
110     strErro = ""
    
    
        'O nº sequencial deve estar preenchido, ...
118     If strNumero & "" = "" Or strNumExternoFicheiro & "" = "" Then
120         strErro = "3001"
122     Else
124         If schIsNumeric(strNumero) = False Or schIsNumeric(strNumExternoFicheiro) = False Then ' ... deve ser um número,  ...
126             strErro = "3002"
128         Else
                'A validação que verifica se este nº sequencial de ficheiro é o que estamos à espera,
                'foi efectuada na função booVAlNomeFicheiro do módulo tratarficheiro.bas
134             If CLng(strNumExternoFicheiro) <> CLng(strNumero) Then ' ... mas podemos verificar se é igual ao nº externo.
136                 strErro = "3004"
138             End If
140         End If
142     End If
144     strValNumSeqFicheiro = strErro
146     iiSetComplete
148     Exit Function


154 ErrorHandler:
156     iiSetAbort
    

162     TrataErrRaise cstrCLASSE, "strValNumSeqFicheiro"
End Function

Private Function strValDataHora(ByVal strDataHoraCriacaoFicheiro As String, _
                                ByVal strAnoMes As String, _
                                ByVal in_dtmDataSistema As Date, _
                       Optional ByVal ValidaAnoMes As String = "S") As String
                   
100 Dim strErro As String

106 Dim booErro As Boolean
108 Dim dblAno As Double
110 Dim dblMes As Double


116 On Error GoTo ErrorHandler
118     strErro = ""
120     booErro = False
    
    
126     If strDataHoraCriacaoFicheiro & "" = "" Then
128         strErro = "4001"
130     Else
132         If schIsDateTime(strDataHoraCriacaoFicheiro) = False Then
134             strErro = "4002"
136         Else
138             If schCDateTime(strDataHoraCriacaoFicheiro) > in_dtmDataSistema Then
140                 strErro = "4004"
142             End If
144         End If
146     End If
    
150     booErro = (IsNull(strErro))
    
            If ValidaAnoMes = "S" Then
154             If strAnoMes & "" = "" Then
156                 strErro = strComposeErro(strErro, "5001")
158             Else
160                 If schIsNumeric(strAnoMes) = False Then
162                     strErro = strComposeErro(strErro, "5002")
164                 Else
166                     If Len(Trim(strAnoMes)) <> 6 Then
168                         strErro = strComposeErro(strErro, "5003")
170                     Else
172                         If booErro = True Then
174                             strErro = strComposeErro(strErro, "5004")
176                         Else
178                             dblAno = Val(Left(Trim(strAnoMes), 4))
180                             dblMes = Val(Right(Trim(strAnoMes), 2))
182                             If (dblAno * 100 + dblMes) > (Year(schCDateTime(strDataHoraCriacaoFicheiro)) * 100 + Month(schCDateTime(strDataHoraCriacaoFicheiro))) Then
184                                 strErro = strComposeErro(strErro, "5005")
186                             Else
                        
190                                 If (dblMes > Month(schCDateTime(strDataHoraCriacaoFicheiro)) And _
                                        dblAno = Year(schCDateTime(strDataHoraCriacaoFicheiro))) Or _
                                       (dblMes < 1 Or dblMes > 12) Or _
                                       DateSerial(dblAno, dblMes, 1) < VB_DATAMIN _
                                    Then
200                                     strErro = strComposeErro(strErro, "5006")
202                                 End If
204                             End If
206                         End If
208                     End If
210                 End If
            
214             End If

        End If
    
218     strValDataHora = strErro
220     iiSetComplete
222     Exit Function


228 ErrorHandler:
230     iiSetAbort
    

236     TrataErrRaise cstrCLASSE, "strValDataHora"
End Function


Private Function strValTipoFile(ByVal strTipo As String, _
                       Optional ByVal booCaseSensitive As Boolean = False, _
                       Optional ByVal TipoFicheiro As String = "TDCH", _
                       Optional ByVal TipoFicheiroTeste As String = "TDCW") As String
100 Dim strErro As String

108 On Error GoTo ErrorHandler
110     strErro = ""
    
114     If strTipo & "" = "" Then
116         strErro = "1301"
118     Else
120         If booCaseSensitive Then
122             If strTipo <> TipoFicheiro And strTipo <> TipoFicheiroTeste Then
124                 strErro = "1304"
126             End If
128         Else
130             If UCase(strTipo) <> TipoFicheiro And UCase(strTipo) <> TipoFicheiroTeste Then
132                 strErro = "1304"
134             End If
136         End If
138     End If
140     strValTipoFile = strErro
142     iiSetComplete
144     Exit Function


150 ErrorHandler:
152     iiSetAbort
    

158     TrataErrRaise cstrCLASSE, "strValTipoFile"
End Function


'Verifica se um tipo de operação é válido
Private Sub strValTipoOperacao(ByRef strLinhaErro As String, _
                               ByVal strTipo As String)

102 Dim strErro
104 On Error GoTo ErrorHandler
    
108     strErro = ""
110     If strTipo & "" = "" Then
112         strErro = "1101"
114     Else
116         If schIsNumeric(strTipo) = False Then
118             strErro = "1102"
120         Else
122             If strTipo <> VB_TIPOOP_EMCURSO _
                And strTipo <> VB_TIPOOP_TRANSFERENCIA _
                And strTipo <> VB_TIPOOP_SUBSTITUICAO _
                And strTipo <> VB_TIPOOP_FIMCONTRATO Then
130                 strErro = "1104"
132             End If
134         End If
136     End If
    
140     strLinhaErro = strComposeErro(strLinhaErro, strErro)
    
144     iiSetComplete
146     Exit Sub
    
150 ErrorHandler:
152     strLinhaErro = strComposeErro(strLinhaErro, strErro)
154     iiSetAbort
    
158     TrataErrRaise cstrCLASSE, "strValTipoOperacao"
End Sub




'Valida os dados referente ao tipo de registo
Private Function blnValTipoReg(ByRef strErro As String, _
                               ByVal strValor As String) As Boolean




108 Dim strErroLocal As String


114 On Error GoTo ErrorHandler
    
118     strErroLocal = ""
120     If strValor & "" = "" Then
122         strErroLocal = "0101"
124     Else
126         If schIsNumeric(strValor) = False Then
128             strErroLocal = "0102"
130         Else
132             If Len(strValor) > 1 Then
134                 strErroLocal = "0103"
136             Else
138                 If (strValor < "1" Or strValor > "4") Then
140                     strErroLocal = "0104"
142                 End If
144             End If
146         End If
148     End If
    
152     blnValTipoReg = blnTrataErro(strErro, strErroLocal)
    
156     iiSetComplete
158     Exit Function
    
162 ErrorHandler:
164     blnValTipoReg = blnTrataErro(strErro, strErroLocal)
166     iiSetAbort
    
170     TrataErrRaise cstrCLASSE, "blnValTipoReg"
End Function


Public Function blnValNumSeqReg(ByRef strLinhaErro As String, _
                                 ByVal strValor As String, _
                        Optional ByVal lngNumSequencia As Long = -9999) As Boolean


104 Dim strErro As String
106 On Error GoTo ErrorHandler
    
110     strErro = ""
    
114     If strValor & "" = "" Then
116         strErro = "1201"
118     Else
120         If schIsNumeric(strValor) = False Then
122             strErro = "1202"
124         Else
126             If (strValor < "1" And strValor > "4") Then
128                 strErro = "1203"
130             End If
132         End If
134     End If
    
138     If lngNumSequencia <> -9999 And strErro = "" Then
140         If Val(lngNumSequencia) <> Val(strValor) Then
142             strErro = "1204"
144         End If
146     End If
    
150     blnValNumSeqReg = blnTrataErro(strLinhaErro, strErro)
152     iiSetComplete
154     Exit Function
    
158 ErrorHandler:
160     blnValNumSeqReg = blnTrataErro(strLinhaErro, strErro)
162     iiSetAbort
    
166     TrataErrRaise cstrCLASSE, "blnValNumSeqReg"
End Function


'Dada uma determinada strLinha com os vários campos
'e strSize com a indicação do tamanho dos campos,
'e strInitErro com o código incial de erro a dar,
'verifica se os campos em strLinha estão correctos.
Private Function blnValFieldSize(ByRef strLinhaErro As String, _
                                 ByVal strLinha As String, _
                                 ByVal strSize As String, _
                                 ByVal strVariosInitErro As String) As Boolean


104 Dim arrFields() As String
106 Dim arrSize() As String
108 Dim arrInicioErro() As String
110 Dim arrTamanhoInteiroDecimal() As String 'Na primeira posição guarda o tamanho máximo da parte inteira de um número
                                             'Na segunda posição guarda o tamanho máximo da parte decimal de um número

116 Dim strInteiro As String
118 Dim strDecimal As String
120 Dim strTipoDados As String
122 Dim strInitErro As String
123 Dim bytPosicaoDaVirgula As Byte

126 Dim strErro As String
128 Dim i As Integer

132 On Error GoTo ErrorHandler

    
    
140     strErro = ""
142     arrSize = Split(strSize, ",")
144     arrFields = Split(strLinha, "|")
146     arrInicioErro = Split(strVariosInitErro, ",")
    
        'Verificar se tem o número de campos definido
152     If UBound(arrFields) <> UBound(arrSize) Then
            'Nos dados alteráveis, não é necessário vir o último campo, respeitante à situação de emprego
153         If Left(strLinha, 2) = "2|" Then
154             If UBound(arrFields) <> UBound(arrSize) - 1 Then
155                 strErro = strComposeErro(strErro, "7003")
                End If
            Else
156             strErro = strComposeErro(strErro, "7003")
            End If
157     End If
        
158     If strErro = "" Then
159         For i = 0 To UBound(arrFields)
            
162             strTipoDados = Left(arrSize(i), 1)
            
166             strInitErro = schFormatNumber(arrInicioErro(i), "00")
            
170             blnValFieldSize = True
            
            
                'Se o campo é obrigatório, verifica se está preenchido
178             If strTipoDados = "N" _
                Or strTipoDados = "X" _
                Or strTipoDados = "D" _
                Or strTipoDados = "H" Then
            
                    'Se erro, ...
190                 If Trim(arrFields(i)) = "" Then
192                     strErro = strComposeErro(strErro, _
                                                 strInitErro & "01")
196                     blnValFieldSize = False
198                 End If
200             End If
            
                'Se for numérico o tamanho é mais complicado de ver pois temos de ter
                'em conta a parte inteira e a parte decimal
208             If blnValFieldSize Then
210                 If UCase(strTipoDados) = "N" _
                    Or UCase(strTipoDados) = "G" Then 'Numérico
                    
                        If UCase(strTipoDados) = "N" Then
214                         If Not (strTipoDados = "n" And Len(arrFields(i)) = 0) Then
                            
218                             If schIsNumeric(arrFields(i)) Then
220                                 arrTamanhoInteiroDecimal = Split(Mid(arrSize(i), 2), ".")
                                

226                                 bytPosicaoDaVirgula = InStr(1, arrFields(i), ",")
                                
230                                 If bytPosicaoDaVirgula = 0 Then
232                                     strInteiro = arrFields(i)
234                                     strDecimal = ""
236                                 Else
238                                     strInteiro = Left(arrFields(i), bytPosicaoDaVirgula - 1)
240                                     strDecimal = Mid(arrFields(i), bytPosicaoDaVirgula + 1)
242                                 End If
                                
                                    'Verificar o tamanho da parte inteira  ...
248                                 If Len(strInteiro) > arrTamanhoInteiroDecimal(0) Then
250                                     blnValFieldSize = False
252                                 Else ' ... e da parte decimal
254                                     If Len(strDecimal) > arrTamanhoInteiroDecimal(1) Then
256                                         blnValFieldSize = False
258                                     End If
260                                 End If
262                             End If
264                         Else
266                             blnValFieldSize = True
268                         End If
                        Else
                            If Not (strTipoDados = "g" And Len(arrFields(i)) = 0) Then
                            
                                If schIsNumeric(arrFields(i)) Then
                                    arrTamanhoInteiroDecimal = Split(Mid(arrSize(i), 2), ".")
                                
                                    bytPosicaoDaVirgula = InStr(1, arrFields(i), ",")
                                
                                    If bytPosicaoDaVirgula = 0 Then
                                        strInteiro = arrFields(i)
                                        strDecimal = ""
                                    Else
                                        strInteiro = Left(arrFields(i), bytPosicaoDaVirgula - 1)
                                        strDecimal = Mid(arrFields(i), bytPosicaoDaVirgula + 1)
                                    End If
                                
                                    'Verificar o tamanho da parte inteira  ...
                                    If Len(strInteiro) > arrTamanhoInteiroDecimal(0) Then
                                        'O sinal não conta para o tamanho da parte inteira definido na constante do tipo de registo (módulo basfiledata.bas)
                                        If Not (Len(strInteiro) = arrTamanhoInteiroDecimal(0) + 1 _
                                        And (Left(strInteiro, 1) = "-" Or Left(strInteiro, 1) = "+")) Then
                                            blnValFieldSize = False
                                        End If
                                    End If
                                    
                                    ' ... e da parte decimal
                                    If Len(strDecimal) > arrTamanhoInteiroDecimal(1) Then
                                        blnValFieldSize = False
                                    End If
                                End If
                            Else
                                blnValFieldSize = True
                            End If
                        End If
270                 Else 'Todos os tamanhos de campos que não sejam numéricos
                        'Verifica se o tamanho de cada campo não é superior ao definido
274                     If (Len(Trim(arrFields(i))) > Val(Mid(arrSize(i), 2))) Then
276                         blnValFieldSize = False
278                     End If
280                 End If
                
                    'Em caso de erro
286                 If Not blnValFieldSize Then
288                     strErro = strComposeErro(strErro, _
                        strInitErro & "03")
292                 End If
294             End If
            
298             If blnValFieldSize Then
                    'Valida o tipo de dados
302                 If arrFields(i) <> "" Then
304                     Select Case UCase(strTipoDados)
                        Case "N", "G" 'Numérico
308                             If schIsNumeric(arrFields(i)) Then
310                                 If arrFields(i) < 0 Then
                                        If UCase(strTipoDados) = "N" Then
312                                         blnValFieldSize = False
                                        End If
314                                 End If
316                             Else
318                                 blnValFieldSize = False
320                             End If
322                     Case "D" 'Data no formato YYYY/MM/DD
324                             If schIsDate(arrFields(i), False) Then
326                                 If Not ((Mid(arrFields(i), 5, 1) = "/" And Mid(arrFields(i), 8, 1) = "/") _
                                    Or (Mid(arrFields(i), 5, 1) = "-" And Mid(arrFields(i), 8, 1) = "-")) Then
                                    
332                                     blnValFieldSize = False
334                                 End If
336                             Else
                                    If Trim(arrFields(i)) = "" Then
                                        blnValFieldSize = True
                                    Else
338                                     blnValFieldSize = False
                                    End If
340                             End If
342                     Case "H"
344                         If schIsDateTime(arrFields(i)) Then
346                             If Not ((Mid(arrFields(i), 5, 1) = "/" And Mid(arrFields(i), 8, 1) = "/") _
                                Or (Mid(arrFields(i), 5, 1) = "-" And Mid(arrFields(i), 8, 1) = "-")) Then
                                
352                                 blnValFieldSize = False
354                             Else
356                                 If Not (Mid(arrFields(i), 14, 1) = ":" And Mid(arrFields(i), 17, 1) = ":") Then
358                                     blnValFieldSize = False
360                                 End If
362                             End If
364                         Else
366                             blnValFieldSize = False
368                         End If
370                     End Select
                        
                        'Em caso de erro
376                     If Not blnValFieldSize Then
378                         strErro = strComposeErro(strErro, _
                            strInitErro & "02")
382                     End If
384                 End If
386             End If
388         Next
390     End If
    
394     If strErro = "" Then
396         blnValFieldSize = True
398     Else
400         blnValFieldSize = False
402     End If
    
406     strLinhaErro = strErro
    
410     iiSetComplete
412     Exit Function
414 ErrorHandler:
416     iiSetAbort
    
    
422     TrataErrRaise cstrCLASSE, "blnValFieldSize"
End Function
            
'Verificar se os campos do ficheiro estão correctamente preenchidos
'(tamanho, tipo de dados, preenchimento de campos obrigatórios),
'bem como da validação do banco, balcão e contrato

Public Function strValidarDetalhe(ByVal strLinha As String, _
                         Optional ByVal strXmlTabelaBanco As String = "", _
                         Optional ByRef strXmlTabelaBalcao As String = "", _
                         Optional ByRef strLastBalcaoChecked As String = "") As String
100     On Error GoTo ErrorHandler

104     Dim oClsContrato As schBUS.BusContrato
106     Dim strErro As String
107     Dim strErroBalcao As String
108     Dim arrFields() As String
110     Dim strSizeRegisto  As String
112     Dim strIniErro As String
        Dim booCheckBalcao As Boolean
        
116     arrFields = Split(strLinha, "|")
    
120     If UBound(arrFields) < 4 Then
122         strErro = "7003"
124     Else
            'Validação do tipo de registo
128         If blnValTipoReg(strErro, arrFields(0)) Then
                'Validações específicas, em função do tipo de registo
132             Select Case arrFields(0)
                Case "1" 'Dados fixos
136                 strSizeRegisto = strSizeFixos
138                 strIniErro = strIniErroFixos
140             Case "2" 'Dados alteráveis
142                 strSizeRegisto = strSizeAlter
144                 strIniErro = strIniErroAlter
146             Case "3" 'Dados agregado familiar
148                 strSizeRegisto = strSizeAgreg
150                 strIniErro = strIniErroAgreg
152             Case "4" 'Dados mensais
154                 strSizeRegisto = strSizeMovim
156                 strIniErro = strIniErroMovim
158             Case ""
160                 strErro = "0101"
162             Case Else
164                 If Len(arrFields(0)) > 1 Then
166                     strErro = "0103"
168                 Else
170                     strErro = "0104"
172                 End If
174             End Select
            
                'Valições de cada um dos campos
180             If blnValFieldSize(strErro, _
                                   strLinha, _
                                   strSizeRegisto, _
                                   strIniErro) Then
                
                    'Verificação dos valores de preenchimento de campos
192                 strValTipoOperacao strErro, _
                                       arrFields(5)
            
                
200             End If
        
                'Validação do código do banco, balcão e contrato
206             If strErro = "" Then
                    If strLastBalcaoChecked <> arrFields(2) Then
                        strLastBalcaoChecked = arrFields(2)
                    End If

208                 Set oClsContrato = iiCreateObject(CbusContrato)
210                 strErroBalcao = oClsContrato.strValContratoId(arrFields(1), _
                                                     arrFields(2), _
                                                     arrFields(3), _
                                                     , _
                                                     , _
                                                     strXmlTabelaBanco, _
                                                     strXmlTabelaBalcao, _
                                                     False)
                    'Se deu erro na validação do balcao ou afim, vamos validar o registo seguinte sempre pois
                    'caso contrário não retornaria erro de balcao no registo seguinte
                    If strErroBalcao <> "" Then
                        strLastBalcaoChecked = ""
                    End If
                    
                    strErro = strComposeErro(strErro, strErroBalcao)
           
240                 Set oClsContrato = Nothing
242             End If
244         End If
246     End If
    
    
252     strValidarDetalhe = strErro
  
    ' CSErrorHandler begin - please do not modify or remove this line
258 Exit Function
260 ErrorHandler:
262     iiSetAbort
    
266     TrataErrRaise cstrCLASSE, "strValidarDetalhe"
End Function



'Validar e tratar uma operação de um determinado contrato
'É neste método que se incia todo o prcessamento transaccional de um contrato
'Parâmetros:
'strXMl        -> string XML com os dados do contrato
'strUserName   -> Utilizador activo
'dtmDataActual -> Data e hora actuais

Public Function booTratarContrato(ByRef objXmlContrato As schXML.schxmlContrato) As Boolean


1020 Dim objClsOp01 As schBUS.busOp01
1030 Dim objClsOp02 As schBUS.busOp02
1040 Dim objClsOp50 As schBUS.busOp50
1050 Dim objClsOp99 As schBUS.busOp99
    
1090 Dim n As Integer
    
1110 On Error GoTo ErrorHandler

1130     booTratarContrato = True
        
1150     For n = 1 To objXmlContrato.Comum_SubOpIdTotal

1170         objXmlContrato.Comum_SubOpId = n
             objXmlContrato.Mov_MoveFirst
            
             'Se existirem erros, não efectua mais validações
1200         If objXmlContrato.booExistemErros Or (Not booTratarContrato) Then
1210             If objXmlContrato.alt_NumRegistos <> 0 Then
1220                 objXmlContrato.Erros_AddNew "7102", VB_ALT
1230             End If
                
1250             If objXmlContrato.Agr_NumRegistos <> 0 Then
1260                 objXmlContrato.agr_MoveFirst
1270                 While Not (objXmlContrato.Agr_EOF)
1280                     objXmlContrato.Erros_AddNew "7102", VB_AGR
1290                     objXmlContrato.agr_MoveNext
1300                 Wend
1310             End If
            
1330             If objXmlContrato.Mov_NumRegistos <> 0 Then
1340                 objXmlContrato.Mov_MoveFirst
1350                 While Not (objXmlContrato.Mov_EOF)
1360                     objXmlContrato.Erros_AddNew "7102", VB_MOV
1370                     objXmlContrato.Mov_MoveNext
1380                 Wend
1390             End If
            
1410         Else
                 'É em função do tipo de operação e do tipo de registo
                 'que vem no primeiro registo que assumimos em que situação nos encontramos
1440             Select Case objXmlContrato.Comum_tipoOp
                     '----------------------------------------------------------------------------------------
                     ' Contrato em Curso
                     '----------------------------------------------------------------------------------------
                     Case VB_TIPOOP_EMCURSO
1490                     Set objClsOp01 = iiCreateObject(CbusOp01)
1500                     booTratarContrato = objClsOp01.booTrataOperacao_EmCurso(objXmlContrato)
1510                     Set objClsOp01 = Nothing
                     '----------------------------------------------------------------------------------------
                     ' Transferência dentro do regime bonificado entre IC
                     '----------------------------------------------------------------------------------------
1550                 Case VB_TIPOOP_TRANSFERENCIA
1560                     Set objClsOp02 = iiCreateObject(CbusOp02)
1570                     booTratarContrato = objClsOp02.booTrataOperacao_Trf(objXmlContrato)
1580                     Set objClsOp02 = Nothing
                                                          
                     '----------------------------------------------------------------------------------------
                     ' Substituição
                     '----------------------------------------------------------------------------------------
1630                 Case VB_TIPOOP_SUBSTITUICAO    ' Substituição
1640                     Set objClsOp50 = iiCreateObject(CbusOp50)
1650                     booTratarContrato = objClsOp50.booTrataOperacao_Substituicao(objXmlContrato)
1660                     Set objClsOp50 = Nothing
                     '----------------------------------------------------------------------------------------
                     ' Fim de Contrato
                     '----------------------------------------------------------------------------------------
1700                 Case VB_TIPOOP_FIMCONTRATO ' Fim de Contrato
1710                     Set objClsOp99 = iiCreateObject(CbusOp99)
1720                     booTratarContrato = objClsOp99.booTrata_FimContrato(objXmlContrato)
1730                     Set objClsOp99 = Nothing
1740             End Select
1750         End If
1760     Next
    

         'Se tudo correu bem, vamos efectuar o commit, caso contrário, efectuar o roolback
1800     If objXmlContrato.booExistemErros Or (Not booTratarContrato) Then
1810         booTratarContrato = False
1820         iiSetAbort
1830     Else
             'Actualizar os dados na tblLogFile
1860         UpdateUltChaveProcessadaDtBulk objXmlContrato.Comum_ChaveTblLogFile, _
                                            objXmlContrato.Comum_ChaveTblTMP, _
                                            objXmlContrato.Comum_numTransaccao, _
                                            "", _
                                            0, _
                                            0

1950         iiSetComplete
1960     End If

1980     Exit Function
    
    
2010 ErrorHandler:
        
2030     iiSetAbort

2050     TrataErrRaise cstrCLASSE, "booTratarContrato"
End Function







'Validação de linha de header do ficheiro TDAG

Public Function strValidarHeaderTDAG(ByVal strLinha As String, _
                                     ByVal strFilename As String, _
                                     ByVal in_dtmDataSistema As Date, _
                            Optional ByVal strXmlTabelaBanco As String = "") As String

102 Dim strErro As String
104 Dim strArr() As String
106 Dim oCls As schBUS.busBanco

110 On Error GoTo ErrorHandler
    
    
116     strErro = ""
    
    
122     Set oCls = iiCreateObject(CbusBanco)
    
126     strArr = Split(strLinha, "|")
    
130     If blnValFieldSize(strErro, _
                                    strLinha, _
                                    strSizeHeaderTDAG, _
                                    strIniErroAgrHeaderTDAG) Then
                     
            'Validação banco
142         strErro = strComposeErro(strErro, _
            oCls.strValidarBanco(strArr(1), Left(Right(strFilename, 9), 4), strXmlTabelaBanco))
            Set oCls = Nothing
            
            'Validação Nº sequência
148         strErro = strComposeErro(strErro, _
            strValNumSeqFicheiro(strArr(3), Right(strFilename, 4)))
            'Validação Data e Hora e Ano Mês
154         strErro = strComposeErro(strErro, _
            strValDataHora(strArr(4), "", in_dtmDataSistema, "N"))
            'Validação do tipo de ficheiro
160         strErro = strComposeErro(strErro, _
            strValTipoFile(strArr(5), True, VB_FIC_DADOS_AGREGADO, VB_FIC_DADOS_AGREGADO_TESTE))
164     End If
    
168     strValidarHeaderTDAG = strErro
    
172     iiSetComplete
174     Exit Function
    
178 ErrorHandler:
180     iiSetAbort
    
    
    
188     TrataErrRaise cstrCLASSE, "strValidarHeaderTDAG"
End Function

            
'Verificar se os campos do ficheiro estão correctamente preenchidos
'(tamanho, tipo de dados, preenchimento de campos obrigatórios),
'bem como da validação do banco, balcão e contrato

Public Function strValidarDetalheTDAG(ByVal strLinha As String, _
                             Optional ByRef strLastBalcaoChecked As String = "") As String
100     On Error GoTo ErrorHandler

104     Dim oClsContrato As schBUS.BusContrato
106     Dim strErro As String
107     Dim strErroBalcao As String
108     Dim arrFields() As String
110     Dim strSizeRegisto  As String
112     Dim strIniErro As String
        
116     arrFields = Split(strLinha, "|")
    
120     If UBound(arrFields) < 4 Then
122         strErro = "7003"
124     Else
            'Validação do tipo de registo
128         If blnValTipoReg(strErro, arrFields(0)) Then
                'Validações específicas, em função do tipo de registo
132             Select Case arrFields(0)
                Case "1" 'Header do Agregado
136                 strSizeRegisto = strSizeAgrHeaderTDAG
138                 strIniErro = strIniErroAgrTipo1TDAG
140             Case "2" 'Dados do Agregado
142                 strSizeRegisto = strSizeAgrTDAG
144                 strIniErro = strIniErroAgrTipo2TDAG
146             Case ""
160                 strErro = "0101"
162             Case Else
164                 If Len(arrFields(0)) > 1 Then
166                     strErro = "0103"
168                 Else
170                     strErro = "0104"
172                 End If
174             End Select
            
                'Valições de cada um dos campos
180             If blnValFieldSize(strErro, _
                                   strLinha, _
                                   strSizeRegisto, _
                                   strIniErro) Then
200             End If
        
                'Validação do código do banco, balcão e contrato
206             If strErro = "" Then

                    If strLastBalcaoChecked <> arrFields(2) Then
                        strLastBalcaoChecked = arrFields(2)
                    End If
                
                    
                    'Se deu erro na validação do balcao ou afim, vamos validar o registo seguinte sempre pois
                    'caso contrário não retornaria erro de balcao no registo seguinte
                    If strErroBalcao <> "" Then
                        strLastBalcaoChecked = ""
                    End If
                    
                    strErro = strComposeErro(strErro, strErroBalcao)
           
240                 Set oClsContrato = Nothing
242             End If
244         End If
246     End If
    
    
252     strValidarDetalheTDAG = strErro
  
    ' CSErrorHandler begin - please do not modify or remove this line
258 Exit Function
260 ErrorHandler:
262     iiSetAbort
    
266     TrataErrRaise cstrCLASSE, "strValidarDetalheTDAG"
End Function



Public Function strValidarTraillerTDAG(ByVal strLinha As String, _
                                         ByRef lngValorObtido() As Long, _
                                         ByVal intErroInicial As Integer, _
                                         ByVal strCodBanco As String, _
                                         ByVal strNumSeq As String, _
                                Optional ByVal strXmlTabelaBanco As String = "") As String

102 Dim strErro As String
104 Dim strArr() As String
106 Dim oCls As schBUS.busBanco

110 Dim i As Integer
112 On Error GoTo ErrorHandler
    
116     strErro = ""
    
120     Set oCls = iiCreateObject(CbusBanco)
    
124     strArr = Split(strLinha, "|")
        'Validar o nº de campos

130     If blnValFieldSize(strErro, _
                            ByVal strLinha, _
                            strSizeTrailerTDAG, _
                            strIniErroTrailer) Then
            'Validar o código do banco
140         strErro = oCls.strValidarBanco(strArr(1), strCodBanco, strXmlTabelaBanco)
        
            'Validar o nº de sequência
146         strErro = strComposeErro(strErro, _
            strValNumSeqFicheiro(strArr(2), strNumSeq))
        
        
154         For i = 3 To 5
            
                'Validar se o total indicado no trailer é igual ao total que foi obtido ao longo
                'do processamento
162             strErro = strComposeErro(strErro, _
                                         strValTotal(strArr(i), _
                                                     lngValorObtido(i - 3), _
                                                     50 + i + 2)) ' Os códigos de erro começam por 55, 56, 57, 58, 59
170         Next
172     End If
    
176     strValidarTraillerTDAG = strErro
    
        If Not oCls Is Nothing Then
            Set oCls = Nothing
        End If
    
180     Exit Function
    
184 ErrorHandler:
    
188     TrataErrRaise cstrCLASSE, "strValidarTrailler"
End Function



'Actualização (nova transacção caso esta classe esteja a ser chamada de fora
'da tblLogfile

Public Sub UpdateUltChaveProcessadaDtBulk(ByVal lngChave As Long, _
                                          ByVal UltChaveProcessada As Long, _
                                          ByVal ultNumProcessamento As Double, _
                                          ByVal strUltContratoComErro As String, _
                                          ByVal lngNumContratosCertosAIncrementar As Long, _
                                 Optional ByVal lngNumContratosErradosAIncrementar As Long = 0)
    
    Dim objWTLogFile As schdatwt.datWTLogFile
    
    On Error GoTo UpdateUltChaveProcessadaDtBulkErr

    Set objWTLogFile = iiCreateObject(CdatWTLogFile)
    objWTLogFile.UpdateUltChaveProcessadaDtBulk lngChave, _
                                                UltChaveProcessada, _
                                                ultNumProcessamento, _
                                                strUltContratoComErro, _
                                                lngNumContratosCertosAIncrementar, _
                                                lngNumContratosErradosAIncrementar
                                                      
    Set objWTLogFile = Nothing

    iiSetComplete
    
    Exit Sub
    
UpdateUltChaveProcessadaDtBulkErr:
    iiSetAbort
    
    TrataErrRaise cstrCLASSE, "UpdateUltChaveProcessadaDtBulk"
End Sub
