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
					Case P_CON_NO_EXIST_KIGYO
						Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
					Case P_CON_NO_EXIST_TENPO
						Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
					Case P_CON_NO_EXIST_BUMON
						Response.Write(Replace(MSG_INF005, "{0}", "•”–å"))
					Case P_CON_NO_EXIST_DAIBUNRUI
						Response.Write(Replace(MSG_INF005, "{0}", "‘å•ª—Þ"))
					Case P_CON_NO_EXIST_CHUBUNRUI
						Response.Write(Replace(MSG_INF005, "{0}", "’†•ª—Þ"))
					Case P_CON_NO_EXIST_KAMOKU
						Response.Write(Replace(MSG_INF005, "{0}", "‰È–Ú"))
					Case SQL_DATA_NONE
						Response.Write(MSG_INF007)
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>