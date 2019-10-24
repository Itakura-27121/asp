<!-- Rev 12.10.16 error.asp -->

<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="100%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case apintPortal_ErrorCd
				'小口現金基本マスタが存在しない
				Case 1
					Response.Write(Replace(MSG_INF005, "{0}", "小口現金基本"))
				'店舗マスタが存在しない
				Case 2
					Response.Write(Replace(MSG_INF006, "{0}", "店舗マスタ"))
				'異常時
				Case Else
					Response.Write(MSG_ERR001)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
</table>