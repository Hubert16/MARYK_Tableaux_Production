Option Strict Off
Option Explicit On
Module modVar
    Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Short)

    Public gstrDBName As String
    Public gstrSql, gstrCompany_Short As String
    Public gstrLocal_Path, gstrNetwork_Path, gstrRtfPath As String
    Public gstrComputerName, gstrLang, gstrLogg, gstrUserName As String

    Public gstrIdPF, gstrNS_Classe As String
    Public glngSeqCond As Integer

    Public gcnnADODB As ADODB.Connection

End Module
