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
					Case P_CON_ERROR_CODE_JUCHUKIHON_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "Žó’Šî–{"))
					Case P_CON_ERROR_CODE_KIGYO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
					Case P_CON_ERROR_CODE_SHIIRESAKI_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "Žd“üæ"))
					Case P_CON_ERROR_CODE_TENPO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
					Case P_CON_ERROR_CODE_KAMOKU_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "‰È–Ú"))
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
