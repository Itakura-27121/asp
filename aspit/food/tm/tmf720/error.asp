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
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "発注先営業所"))
					Case 2
						Response.Write(Replace(MSG_ERR025, "{0}", "仕入先情報"))
					Case 3
						Response.Write(Replace(MSG_ERR025, "{0}", "詳細データ"))
					Case 4
						Response.Write(Replace(MSG_ERR025, "{0}", "マスタデータ"))
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
