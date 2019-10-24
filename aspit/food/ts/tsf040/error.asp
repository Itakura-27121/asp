<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<span class="forMessage">
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
					Case 2
						Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
					Case 3
						Response.Write(Replace(MSG_INF005, "{0}", "•”–å"))
					Case 4
						Response.Write(MSG_INF009)
					Case 5
						Response.Write(Replace(MSG_INF005, "{0}", "Žd“üæ"))
					Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
						Response.Write(MSG_ERR001)
					Case Else
						Response.Write(MSG_ERR057)
				End Select
			End If
			%>
        </span>
	</td>
</tr>
</table>
