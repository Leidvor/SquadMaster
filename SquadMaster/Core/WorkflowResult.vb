Option Strict On
Option Explicit On
Option Infer On

Public NotInheritable Class WorkflowResult
    Public Property Success As Boolean
    Public Property UserMessage As String = String.Empty
    Public Property AffectedCount As Integer

    Public Shared Function Ok(Optional message As String = "", Optional count As Integer = 0) As WorkflowResult
        Return New WorkflowResult With {.Success = True, .UserMessage = message, .AffectedCount = count}
    End Function

    Public Shared Function [Fail](message As String) As WorkflowResult
        Return New WorkflowResult With {.Success = False, .UserMessage = message, .AffectedCount = 0}
    End Function
End Class
