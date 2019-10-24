<!-- Rev 14.10.27 error.asp -->

<%
Response.Charset = "Shift_JIS"
%>

<table height="200px" width="90%">
<tr>
	<td align="center">
		<span style="color:red;"><strong>
			<%
			Select Case apintPortal_ErrorCd
				Case 1
					Response.Write(Replace(MSG_INF005, "{0}", "Šé‹Æ"))
				Case 2
					Response.Write(Replace(MSG_INF005, "{0}", "“X•Ü"))
				Case 3
					Response.Write(Replace(MSG_INF005, "{0}", "‹Î‘Ó‘JˆÚæ"))
				Case 10
					Response.Write(MSG_INF005_1)
				Case 11
					Response.Write(MSG_INF005_2)
				Case 22
					Response.Write(MSG_INF002)
				Case 23
					Response.Write(MSG_INF003)
				Case 42
					xMessage = Replace(MSG_ERR042,"{0}","ƒpƒ^[ƒ“")
      				xMessage = Replace(xMessage,"{1}",Trim(CStr(request("hidPatternCd_Warn"))))
					Response.Write(xMessage)
				Case 92
					Response.Write(MSG_ERR002)
				Case Else
					Response.Write(MSG_ERR001)
			End Select
			%>
		<br></strong></span>
	</td>
</tr>
</table>

<script Language="JavaScript">
<!--

	//-- ŒxðŒÝ’èƒ{ƒ^ƒ“•\Ž¦§Œä
	<% if Trim(CStr(request("hidConfig_WarningFlg"))) = "1" then %>
		$("#imgConfigWarning").toggle(true)
		$("#imgConfigWarningDetails").toggle(true)
		$("#imgConfigWarningDetailsSelect").toggle(true)
		$("#hidConfig_WarningFlg").val(<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>);
	<% end if %>

-->
</script>
