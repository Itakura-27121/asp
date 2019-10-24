<!-- Rev11.10.7 error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case agintDefault_ErrCd
				Case 1
					Response.Write(Replace(MSG_INF005, "{0}", "出力パターン"))
				Case 10
					Response.Write(MSG_INF007)
				Case 20
					Response.Write(MSG_INF017)
				Case Else
					Response.Write(MSG_ERR001)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
</table>