<%Option Explicit%>
<%Response.Buffer = True%>
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="login_main.asp"-->
<%
Response.Clear()

If CHK_URL <> "" Then
    '証明書チェックＵＲＬへ転送
    Dim xUrl
    xUrl = "client_check.asp"
    If Trim(CStr(Request("kuValue"))) <> "" Then
        xUrl = xUrl & "?kuValue=" & Trim(CStr(Request("kuValue"))) & "&strPath=" & Trim(CStr(Request("strPath")))
    End If
    Response.Redirect xUrl
End If
        
'新ポータルへリダイレクト
If Request("kuValue") Then
	'パラメータ付きで遷移
	Response.Redirect LOAD_MAPPATH_2 & "/logon/index?kuValue=" + Trim(CStr(Request("kuValue"))) + "&strPath=" + Trim(CStr(Request("strPath")))
Else
	'パラメータ無しで遷移
	Response.Redirect LOAD_MAPPATH_2 & "/logon/index"
End If

%>
