<!-- message.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: message.asp
'*	機能概要		: メッセージ画面のHTML作成
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
Dim xDetailBlock
	xDetailBlock = ""
	If apstrDetail <> "" Then
		If apblnDegugMode Then
			xDetailBlock = "<tr><td><textarea style='width:100%;height:200px;'>" & apstrDetail & "</textarea></td></tr>"
		Else
			xDetailBlock = "<!--" & apstrDetail & "-->"
		End if
	End If
%>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = apstrMessage %></span>
			<% = xDetailBlock %>
		</td>
	</tr>
	</table>
