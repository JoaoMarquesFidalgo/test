VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTRegime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "datNTRegime"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property



Public Function rsSelect(strCdRegime) As Recordset
100     On Error GoTo rsSelectErr

104     Dim strSQL As String
106     Dim Conn As Connection
    
110     strSQL = "dbo.usp_SelectTblRegimeByKey '" & strCdRegime & "'"
112     Set Conn = New Connection
114     Conn.Open GetConnString()
    
118     Set rsSelect = Conn.Execute(strSQL)

        
    
126     Exit Function

130 rsSelectErr:
        
134     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As Recordset
100     On Error GoTo rsSelectAllErr
    
104     Dim Conn As Connection
    
108     Set Conn = New Connection
110     Conn.Open GetConnString()
  
114     Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblRegime")
        
    
120     Exit Function
    
124 rsSelectAllErr:
        
128     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

    
