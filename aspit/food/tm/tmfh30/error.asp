<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td class="cell_center" align="center">
		<span class="forMessage">
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case 1
						Response.Write(MSG_ERR040)
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		</span>
	</td>
</tr>
</table>
