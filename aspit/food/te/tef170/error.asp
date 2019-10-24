<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="100px" width="95%">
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
				Response.Write(MSG_INF009)
			Case 7
				Response.Write(Replace(MSG_INF006,"{0}","店舗マスタ"))
			Case 8
				Response.Write(Replace(MSG_INF006,"{0}","勤怠基本マスタ"))
			Case 9
				Response.Write(MSG_ERR030)
			Case 10
				Response.Write(Replace(MSG_INF006,"{0}","部署マスタ"))
            Case 11
				Response.Write(Replace(MSG_INF006,"{0}","店舗部署設定マスタ"))
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
