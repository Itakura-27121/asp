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
					Case P_CON_NO_EXIST_KIGYO
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case P_CON_NO_EXIST_ZAIKO
						Response.Write(Replace(MSG_INF005, "{0}", "在庫基本マスタ"))
					Case P_CON_NO_SIME_ZAIKO
						Response.Write("在庫基本マスタに締日が設定されていません。")
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></strong></font>
	</td>
</tr>
</table>
