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
					Case P_CON_ERROR_CODE_KIGYO_NONE,P_CON_ERROR_CODE_ZAIKOKIHON_NONE
						Response.Write(MSG_INF030)
					Case P_CON_ERROR_CODE_TENPO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
					Case P_CON_ERROR_CODE_SHIIRE_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "Šé‹ÆŽd“üæ"))
					Case P_CON_ERROR_CODE_DAIBUNRUI_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "‘å•ª—Þ"))
					Case P_CON_ERROR_CODE_KESSAN_FAILED
						Response.Write(MSG_INF009)
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
	</td>
</tr>
</table>