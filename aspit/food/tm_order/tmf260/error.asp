<!-- error.asp -->

<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case P_CON_ERROR_HACCHU
						Response.Write(Replace(MSG_INF005, "{0}", "発注分類"))
					Case P_CON_ERROR_GYOTAI
						Response.Write(Replace(MSG_INF005, "{0}", "業態"))
					Case P_CON_ERROR_TENPO
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case P_CON_ERROR_DAIBUNRUI
						Response.Write(Replace(MSG_INF005, "{0}", "大分類"))
					Case P_CON_ERROR_CHUBUNRUI
						Response.Write(Replace(MSG_INF005, "{0}", "中分類"))
					Case P_CON_ERROR_SHIIRE
						Response.Write(Replace(MSG_INF005, "{0}", "仕入先"))
					Case P_CON_ERROR_KIGYO
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case 9
						Response.Write("オーダーブックをメンテナンス可能な企業がありません。")
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
