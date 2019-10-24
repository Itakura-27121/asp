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
				Response.Write(Replace(MSG_INF005, "{0}", "Žd“üæ‰c‹ÆŠ"))
			Case 4
				Response.Write(Replace(MSG_INF005, "{0}", "Žd“üæ"))
			Case 5
				Response.Write(Replace(MSG_INF005, "{0}", "‹Æ‘Ô"))
			Case 6
				Response.Write(Replace(MSG_INF005, "{0}", "’n‹æ"))
			Case 7
				Response.Write("ŽæˆøÝ’è‚Ì‚ ‚éŽd“üæ‰c‹ÆŠ‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñB")
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
