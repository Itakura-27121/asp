<!-- Rev11.7.24 error.asp -->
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
					Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
				Case 2
					Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
				Case 3
					Response.Write(Replace(MSG_INF005, "{0}", "‹Î‘ÓŠî–{"))
				Case 10
					Response.Write(Replace(MSG_INF005, "{0}", "‹‹—^˜AŒgƒpƒ^[ƒ“"))
				Case Else
					Response.Write(MSG_ERR001)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
</table>