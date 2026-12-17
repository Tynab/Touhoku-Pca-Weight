Imports System.Environment
Imports System.Environment.SpecialFolder

Friend Module Constant
    Friend ReadOnly FILE_SETUP_NAME As String = $"{My.Resources.app_name} Setup.msi"
    Friend ReadOnly BACK_PATH As String = GetFolderPath(ApplicationData)
    Friend ReadOnly FRNT_PATH As String = $"{BACK_PATH}\{My.Resources.co_name}"
    Friend ReadOnly FILE_SETUP_ADR As String = $"{FRNT_PATH}\{FILE_SETUP_NAME}"
End Module
