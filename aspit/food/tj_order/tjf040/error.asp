<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<span style="color:red;"><strong>
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case 2
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case 3
						Response.Write(Replace(MSG_INF005, "{0}", "科目"))
					Case 4
						Response.Write(Replace(MSG_INF005, "{0}", "配送パターン"))
					Case 5
						Response.Write(MSG_INF009)
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></span>
	</td>
</tr>
</table>
