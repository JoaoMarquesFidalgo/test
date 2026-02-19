VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTParentesco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "datNTParentesco"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


Public Function rsSelectAll() As Recordset
100     On Error GoTo rsSelectAllErr
102     Dim Conn As Connection
    
106     Set Conn = New Connection
108     Conn.Open GetConnString()
  
112     Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblParentesco")
    
        
118     Exit Function
    
122 rsSelectAllErr:
    
        
128     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

Public Function rsSelect(strCdParente As String) As Recordset
100     On Error GoTo rsSelectErr
102     Dim Conn As Connection
    
106     Set Conn = New Connection
108     Conn.Open GetConnString()
    
112     Set rsSelect = Conn.Execute("dbo.usp_SelectTblParentescoByKey '" & strCdParente & "'")
    
        
118     Exit Function
    
122 rsSelectErr:

        
128     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

