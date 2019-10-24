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
					Case P_CON_ERR_CODE_KIGYO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
					Case P_CON_ERR_CODE_TENPO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
					Case P_CON_ERR_CODE_GYOTAI_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "‹Æ‘Ô"))
					Case P_CON_ERR_CODE_KESSAN_FAILED
						Response.Write(MSG_INF009)
					Case P_CON_ERR_CODE_ERROR_ELSE
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
