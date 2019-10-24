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
						Response.Write(Replace(MSG_INF005, "{0}", "業態"))
					Case 3
						Response.Write(Replace(MSG_INF005, "{0}", "中間企業管理"))
					Case 4
					    Response.Write(Replace(MSG_INF005, "{0}", "発注分類"))
					Case 5
					    Response.Write(Replace(MSG_INF005, "{0}", "在庫基本"))
					Case 6
					    Response.Write("在庫管理対象期間は、" & cfFormatDateNengappi(apstrTougetsuStartDay) & "～" & cfFormatDateNengappi(apstrYokugetsuEndDay) & "です。<br>在庫締めを行ってください。")
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
