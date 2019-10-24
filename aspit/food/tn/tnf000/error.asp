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
				Response.Write(Replace(MSG_INF005, "{0}", "仕入先関連付け"))
			Case 2
				Response.Write(Replace(MSG_INF005, "{0}", "営業所関連付け"))
			Case 3
				Response.Write(Replace(MSG_INF005, "{0}", "仕入先営業所設定"))
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
