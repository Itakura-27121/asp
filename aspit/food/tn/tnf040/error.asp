<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table style="width:900px; margin-top:150px; margin-bottom:150px;">
<tr>
	<td class="forMessage" style="text-align:center;">
		<%
		If apintDefault_ErrCd <> 0 Then
			Select Case apintDefault_ErrCd
			Case P_CON_ERROR_CODE_JUCHUKIHON_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "Žó’Šî–{"))
			Case P_CON_ERROR_CODE_KIGYO_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
			Case P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "Žd“üæŠÖ˜A•t‚¯"))
			Case P_CON_ERROR_CODE_EIGYOSHO_KANREN_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "‰c‹ÆŠŠÖ˜A•t‚¯"))
			Case P_CON_ERROR_CODE_HACCHUSAKI_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "”­’‰c‹ÆŠ‘I‘ð"))
			Case P_CON_ERROR_CODE_DENPYOKANRI_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "”ƒŠ|“`•[”Ô†ŠÇ—"))
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
