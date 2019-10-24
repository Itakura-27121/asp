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
			Case 1
				Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
			Case 2
				Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
			Case 3
				Response.Write(Replace(MSG_INF005, "{0}", "•”–å"))
			Case 4
				Response.Write(Replace(MSG_INF005, "{0}", "‘å•ª—Þ"))
			Case 5
				Response.Write(Replace(MSG_INF005, "{0}", "’†•ª—Þ"))
			Case 6
				Response.Write(Replace(MSG_INF005, "{0}", "”­’•ª—Þ"))
			Case 7
				Response.Write(Replace(MSG_INF005, "{0}", "ÝŒÉŠî–{"))
			Case G_CON_RESULT_CODE_NG
				Response.Write(MSG_ERR057)
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
