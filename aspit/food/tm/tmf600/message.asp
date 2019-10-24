<!-- message -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: message.asp
'*	版数			: 001
'*	機能概要		: メッセージ画面のHTML作成
'*	備考			:
'*	更新履歴		: 2012/03/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
Dim xDetailBlock
	xDetailBlock = ""
	If agstrDetail <> "" Then
		If agblnDegugMode Then
			xDetailBlock = "<tr><td><textarea style='width:100%;height:200px;'>" & agstrDetail & "</textarea></td></tr>"
		Else
			xDetailBlock = "<!--" & agstrDetail & "-->"
		End if
	End If
%>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = agstrMessage %></span>
			<% = xDetailBlock %>
		</td>
	</tr>
	</table>
