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
				Response.Write(Replace(MSG_INF005, "{0}", "配送部門"))
			Case 4
				Response.Write("本部または配送センター以外は利用できません")
			Case 5
				Response.Write(Replace(MSG_INF005, "{0}", "地区"))
			Case 6
				Response.Write("配送基本設定が登録されていません。")
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
