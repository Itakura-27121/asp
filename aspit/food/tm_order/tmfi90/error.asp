<!--
'************************************************************************
'*  ファイル名	: error.asp
'*  機能概要	: エラー画面のHTML
'*  備考		: 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 15.4.2 部門のエラーメッセージを削除 by 佐藤
'************************************************************************
-->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<span style="color:red;font-weight: bold;">
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case 2
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case 4
						Response.Write(Replace(MSG_INF005, "{0}", "科目"))
					Case 5
						Response.Write(Replace(MSG_INF005, "{0}", "振替目的"))
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		</span>
	</td>
</tr>
</table>
