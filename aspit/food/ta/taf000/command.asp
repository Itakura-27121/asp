<!-- Rev 11.5.6 command.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<div class="divImageBox">
	<%'【左側】%>
	<!--
	<a href="#"><img src="<%= G_CON_IMG_CMD_INPUT_JYOKEN%>" border="0" class="img_left" onclick="frmReload.hidShoriMode.value=1;frmReload.submit();"></a>
	-->
	
	<%'【右側】%>
	<%
	'共通ボタン
	Call csCommonCommandButton("売上管理ポータル", 1,SYS_PORTAL_ID_URIAGE)
	
	If apintPortal_ErrorCd = 0 Then
		Select Case apintPortal_DispMode
			Case 0, 2	'★ データ表示の場合 ⇒ 設定ポタン表示 （本部(ｻﾞｰは除くRev 13.4.1)・PCログオン時のみ）
				If (cfEqDeviceType(G_CON_DEVICE_PC) = True) And (Trim(CStr(Session("wk_ComType"))) = "3" and apintPortal_FcMode <> 2) Then 
				%>
				<a href="#"><img src="<%= G_CON_IMG_CMD_CONFIG%>" alt="環境設定" border="0" class="img_right" onclick="frmReload.hidDispMode.value=1;frmReload.submit();"></a>
				<%
				End If
			Case 1	'★ 設定画面の場合 ⇒ 更新ボタン表示
				%>
				<a href="#"><img src="<%= G_CON_IMG_CMD_UPDATE%>" alt="更新" border="0" class="img_right" onclick="afClickUpdate();"></a>
				<%
		End Select
	End If
	%>
</div>

<!-- 再読込み -->
<form name="frmReload" action="portal.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidDispMode"       value="0">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>

