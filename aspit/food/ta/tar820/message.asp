<!-- message -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: message.asp
'*	機能概要		: メッセージ画面
'*	備考			: 
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************

Sub asMake_MessageHtml()
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
%>
<div>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span class="forMessage"><% = apstrMessage %></span>
			<%
				If apstrDetail <> "" And apblnDegugMode Then
					Response.Write "<tr><td><textarea style='width:100%;height:200px;'>" & apstrDetail & "</textarea></td></tr>"
				End If
			%>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
