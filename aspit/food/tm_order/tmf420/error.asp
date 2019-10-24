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
				Response.Write(afGetMessage(apintDefault_ErrCd))
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
