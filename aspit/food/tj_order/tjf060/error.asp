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
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case 2
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case 3
						Response.Write("マスタに必要なデータが存在しませんでした。")
					Case 4
						Response.Write("対象の伝票は出荷確定されています。")
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
