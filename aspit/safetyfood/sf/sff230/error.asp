<!-- Rev12.11.6 error.asp -->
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
					Response.Write("シングルサインオンしなおして下さい")
				Case 2
					Response.Write(Replace(MSG_INF005, "{0}", "会計単位"))
				Case Else
					Response.Write(MSG_ERR001)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
</table>