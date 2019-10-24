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
				Response.Write(Replace(MSG_INF005, "{0}", "受注基本"))
			Case P_CON_ERROR_CODE_KIGYO_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "企業"))
			Case P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE
			    Response.Write(Replace(MSG_INF005, "{0}", "仕入先関連付け"))
			Case P_CON_ERROR_CODE_EIGYOSHO_KANREN_NONE
			    Response.Write(Replace(MSG_INF005, "{0}", "営業所関連付け"))
			Case P_CON_ERROR_CODE_HACCHUSAKI_NONE
				Response.Write(Replace(MSG_INF005, "{0}", "発注営業所選択"))
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
