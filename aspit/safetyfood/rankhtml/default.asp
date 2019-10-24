<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 11.6.17 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 食の安心情報ポータル：ﾗﾝｷﾝｸﾞHTML表示用
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
</head>
<div class="divResult">
<%
Dim xHtmlFile
xHtmlFile = Trim(CStr(Request("HtmlFile")))
On Error Resume Next
Server.Execute(xHtmlFile)
If Err.Number <> 0 Then
	Response.Write "<br/><br/><div style=""text-align:center""><span class=""forMessage"">ﾗﾝｷﾝｸﾞ集計には時間を要しますので<br>いましばらくお待ちください</span></div>"
End If
Err.Clear
On Error Goto 0
%>
</div>
