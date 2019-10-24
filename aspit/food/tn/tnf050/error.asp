<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td class="forMessage" style="text-align:center;">
		<%
		If apintDefault_ErrCd <> 0 Then
			Select Case apintDefault_ErrCd
			Case P_CON_ERROR_CODE_JUCHUKIHON_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "Žó’Šî–{"))
			Case P_CON_ERROR_CODE_KIGYO_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
			Case P_CON_ERROR_CODE_HACCHUSAKI_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "”­’æ‰c‹ÆŠ"))
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
