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
			Case P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA
				Response.Write(Replace(MSG_INF005, "{0}", "”­’Šî–{"))
            Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Response.Write(MSG_ERR001)
            Case G_CON_RESULT_CODE_NG
                Response.Write(MSG_ERR057)
			Case Else
				Response.Write(MSG_ERR001)
			End Select
		End If
		%>
	</td>
</tr>
</table>
