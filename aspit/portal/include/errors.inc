<%

' Prototypes -
' Sub DisplayError( strMessage, intErrorType, intOption, blnClear )
' Sub OutputLog(strMessage, intErrorType)

' Error Types
Const ERROR_WARNING = 1
Const ERROR_FATAL = 2
Const ERROR_INFORMATION = 3

' Form options
Const OPT_RETURN_TOP = &H1
Const OPT_RETURN_PRE = &H2

' FileSystemObjectの引数
Const ForReading = 1
Const ForWriting = 2
Const ForAppending = 8

Const TristateTrue = -1
Const TristateFalse = 0

' 機能 : エラー画面を出力する。
' 引数 : strMessage   : 表示するエラーメッセージ
'      : intErrorTyep : エラー種別
'                     : ERROR_WARNING     : 通常のエラー
'                     : ERROR_FATAL       : 致命的エラー
'                     : ERROR_INFORMATION : 情報表示
'      : intOption    : 表示するアンカーオプション
'                     : OPT_RETURN_TOP : トップページへのアンカーを表示する。
'                     : OPT_RETURN_PRE : 前のページへのアンカーを表示する。
'      : blnClear     : 既に表示した画面をクリアするかどうかのフラグ
'                     : True  : 画面をクリアしエラー画面を表示する。
'                     : False : 画面をクリアせず、エラー画面を付加する。
'                     : ※ Trueにするには、Response.Buffer=Trueを行っていることが必要。
' 戻り値 : なし
Sub DisplayError( strMessage, intErrorType, intOption, blnClear )

    If intErrorType = ERROR_FATAL Or intErrorType = ERROR_WARNING Then
        Call OutputLog(strMessage, intErrorType)
    End If
    ' ヘッダの出力
    If blnClear Then
        Response.Clear
        Response.Write "<!DOCTYPE HTML PUBLIC ""-//W3C//DTD HTML 3.2//EN"">" & vbCrLf
        Response.Write "<HTML>" & vbCrLf
        Response.Write "<HEAD>" & vbCrLf
        Response.Write "<META HTTP-EQUIV=""Content-Type"" NAME="""" CONTENT=""text/html; charset=x-sjis"">" & vbCrLf
        Response.Write "<TITLE>Error</TITLE>" & vbCrLf
        Response.Write "</HEAD>" & vbCrLf
    End If

    ' 本文の出力
    Response.Write "<CENTER>" & vbCrLf
    Response.Write "<BR>" & strMessage & "<BR>" & vbCrLf
    Response.Write "<H1>" & vbCrLf
    Select Case intErrorType
        Case ERROR_WARNING
            Response.Write ""
        Case ERROR_FATAL
            Response.Write "管理者に連絡してください。<BR>" & vbCrLf
        Case ERROR_INFORMATION
            Response.Write "情報"
    End Select
    Response.Write "</H1><CENTER>" & vbCrLf

    ' アンカーの出力
    If intOption <> 0 Then
        Response.Write "<CENTER>" & vbCrLf
        Response.Write "<TABLE>" & vbCrLf
        If (intOption And OPT_RETURN_TOP) <> 0 Then
            Response.Write "<TD>&nbsp;<A HREF=""" & Application("TopPage") & """>トップページに戻る</A>&nbsp;</TD>" & vbCrLf
        End If
        If (intOption And OPT_RETURN_PRE) <> 0 Then
            Response.Write "<TD>&nbsp;<A HREF=""javascript:void(0);"" onClick=""history.back();return false;"">前のページに戻る</A>&nbsp;</TD>" & vbCrLf
        End If
        Response.Write "</TABLE>" & vbCrLf
        Response.Write "</CENTER>" & vbCrLf
    End If

    ' フッタの出力
    If blnClear Then
        Response.Write "</BODY>" & vbCrLf
        Response.Write "</HTML>" & vbCrLf
        Response.Flush
        Response.End
    End If

End Sub

Sub OutputLog(strMessage, intErrorType)

    On Error Resume Next

    Const LOG_FILE_NAME = ".log"

    Dim strFileDate
    Dim strFilePath
    Dim objFileSystem
    Dim objTextStream
    Dim strDate
    Dim strClient
    Dim strErrorType
    Dim strErrorSource

    ' エラー時の情報を作成
    If intErrorType = ERROR_WARNING Then
        strErrorType = "WARNING"
    Else
        strErrorType = "FATAL"
    End If
    strDate = Now()
    strClient = Request.ServerVariables("REMOTE_ADDR")
    strErrorSource = Request.ServerVariables("SCRIPT_NAME") & ":" & _
                     Err.Source & "#" & Err.Description & "(" & CStr(Err.Number) & ")"

    Set objFileSystem = Server.CreateObject("Scripting.FileSystemObject")

    ' ファイルのフルパス名を生成
    strFilePath = Server.MapPath("logs/")
    strFileDate = Right(CStr(10000 + Year(Now())), 4) & _
                  Right(CStr(100 + Month(Now())), 2) & _
                  Right(CStr(100 + Day(Now())), 2)
    If Right(strFilePath, 1) = "\" Then
        strFilePath = strFilePath & strFileDate & LOG_FILE_NAME
    Else
        strFilePath = strFilePath & "\" & strFileDate & LOG_FILE_NAME
    End If

    Application.Lock
    Set objTextStream = objFileSystem.OpenTextFile(strFilePath, ForAppending, True, 0)
    objTextStream.WriteLine strErrorType & ":" & strDate & " : " & strClient & ":" & strErrorSource & vbCrLf & _
                            strMessage & vbCrLf
    Application.Unlock

    objTextStream.Close
    Set objTextStream = Nothing
    Set objFileSystem = Nothing

End Sub

%>
