<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
		<span class="forMessage"><strong>
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "•\Ž¦‰Â”\€–Ú"))
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></span>
	</td>
</tr>
</table>
