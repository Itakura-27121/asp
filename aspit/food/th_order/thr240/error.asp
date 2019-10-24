<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			If apintDefault_ErrCd <> P_CON_ERR_CODE_SUCCESS Then
				Select Case apintDefault_ErrCd
					Case P_CON_ERR_CODE_KIGYO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case P_CON_ERR_CODE_TENPO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case P_CON_ERR_CODE_HAISOUBUMON_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "配送部門"))
					Case P_CON_ERR_CODE_KAMOKU_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "科目"))
					Case P_CON_ERR_CODE_CHIKU_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "地区"))
					Case P_CON_ERR_CODE_KESSAN_FAILED
						Response.Write(MSG_INF009)
					Case P_CON_ERR_CODE_NOT_HAISOU
					    Response.Write("本部または配送センター以外は利用できません。")
					Case P_CON_ERR_CODE_ERROR_ELSE
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
