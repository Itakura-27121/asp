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
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case 2
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case 3
						Response.Write(Replace(MSG_INF005, "{0}", "業態"))
					Case 4
						Response.Write(Replace(MSG_INF005, "{0}", "企業仕入先"))
					Case 5
						Response.Write(Replace(MSG_INF005, "{0}", "地区"))
					Case 6
						Response.Write(Replace(MSG_INF005, "{0}", "科目"))
					Case 7
						Response.Write(Replace(MSG_INF005, "{0}", "振替目的"))
					Case 8
						Response.Write(Replace(MSG_INF005, "{0}", "部門"))
				    Case 9
				        Response.Write("処理がタイムアウトになりました。時間をおいて再度実行してください。")
				    Case 10
				    	Response.Write(Replace(MSG_INF005, "{0}", "在庫基本"))
					Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
						Response.Write(MSG_ERR001)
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
