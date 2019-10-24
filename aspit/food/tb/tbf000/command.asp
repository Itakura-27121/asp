<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  機能概要	: 勤怠ポータル（コマンド部）
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*          	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'*              : Rev 14.10.27 警告詳細選択 追加（勤怠シフト４次） by 藤本
'*              : Rev 18.07.05 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
%>
<div class="divImageBox">
	<%
	'【左側】
	select case apintPortal_DispMode
	case 1,3,5,6,7,8,9,10,11
		If (cfEqDeviceType(G_CON_DEVICE_PC) = True) And (Trim(CStr(Session("wk_ComType"))) = "3") Then 
		%>
			<a href="#"><img src="<%=G_CON_IMG_CMD_CONF_BASE%>"	id="imgConfigBase" alt="基本設定" class="img_left img_button"
				onclick="frmReload.hidDispMode.value=1;frmReload.submit();">
			</a>
            <%If CStr(aplngKintaiUseKubun) = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then%>
                <%'勤怠使用区分：勤怠2018以前の場合のみ表示%>
			    <a href="#"><img src="<%=G_CON_IMG_CMD_SECURITY_CONFIG%>" id="imgConfigSecurity" alt="ｾｷｭﾘﾃｨ設定" class="img_left img_button"
				    onclick="frmReload.hidDispMode.value=9;$('#hidSearchMode').val(3);frmReload.submit();">
			    </a>
			    <a href="#"><img src="<%=G_CON_IMG_CMD_WARN_CONFIG%>" id="imgConfigWarning" alt="警告設定" class="img_left img_button img_nodisp"
				    onclick="frmReload.hidDispMode.value=5;$('#hidSearchMode').val(5);frmReload.submit();">
			    </a>
			    <a href="#"><img src="<%=G_CON_IMG_CMD_WARNDETAOLS_CONFIG%>" id="imgConfigWarningDetails" alt="警告詳細設定" class="img_left img_button img_nodisp"
				    onclick="frmReload.hidDispMode.value=10;$('#hidSearchMode').val(7);frmReload.submit();">
			    </a>
			    <a href="#"><img src="<%=G_CON_IMG_CMD_WARNDETAILS_SELECT%>" id="imgConfigWarningDetailsSelect" alt="警告詳細選択" class="img_left img_button img_nodisp"
				    onclick="frmReload.hidDispMode.value=11;$('#hidSearchMode').val(7);frmReload.submit();"">
			    </a>
            <%End If%>
		<%
		End If
	end select
	
	'【右側】
	'--共通ボタン
	Call csCommonCommandButton("勤怠管理ポータル", 1,SYS_PORTAL_ID_KINTAI)
	
	If apintPortal_ErrorCd = 0 Then
		Select Case apintPortal_DispMode
			Case 0, 2, 4	'★ データ表示の場合 ⇒ 設定ポタン表示 （本部・PCログオン時のみ）
				If (cfEqDeviceType(G_CON_DEVICE_PC) = True) And (Trim(CStr(Session("wk_ComType"))) = "3") Then 
				%>
				<a href="#"><img src="<%= G_CON_IMG_CMD_CONFIG%>" alt="環境設定" border="0" class="img_right" onclick="frmReload.hidDispMode.value=1;frmReload.submit();"></a>
				<%
				End If
			Case 1, 3, 5, 11 '★ 設定画面の場合 ⇒ 更新ボタン表示
				%>
				<a href="#"><img src="<%= G_CON_IMG_CMD_UPDATE%>" name="imgCmdUpdate" alt="更新" border="0" class="img_right" onclick="afClickUpdate();"></a>
				<%
			Case 7 '★ 設定画面の場合 ⇒ 更新ボタン表示
				If Trim(Request("hidWarningDetailSelectToConfigSenniFlag")) = "1" Then %>
					<a href="#"><img src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>" alt="戻る" id="imgReturn" border="0" class="img_right" onclick="frmWarningDetailSelectSenni.submit();"></a>
				<%
				Else
				%>
					<a href="#"><img src="<%= G_CON_IMG_CMD_DELETE%>" alt="削除" id="imgDelete" border="0" class="img_right" onclick="afClickDelete();"></a>
					<a href="#"><img src="<%= G_CON_IMG_CMD_UPDATE%>" name="imgCmdUpdate" alt="更新" border="0" class="img_right" onclick="afClickUpdate();"></a>
				<%
				End If
		End Select
	End If
	%>
</div>

<!-- 再読込み -->
<form name="frmReload" action="portal.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidDispMode"		id="hidDispMode"		value="0">
	<input type="hidden" name="hidKitenDay"		id="hidKitenDay"		value="<%= apstrMeisai_KitenDay %>">
	<input type="hidden" name="hidNendoStartDay"id="hidNendoStartDay"	value="<%= apstrNendoStartDay %>">
	
	<input type="hidden" name="hidConfig_WarningFlg" id="hidConfig_WarningFlg">
	
	<%
	'-- 検索画面関連のhidden項目
	%>
	<input type="hidden" name="hidSearchMode"	id="hidSearchMode">
	<input type="hidden" name="hidKigyoCd"		id="hidKigyoCd">
	<input type="hidden" name="hidName"			id="hidName">
	
	<%
	'-- 設定店舗検索画面関連のhidden項目
	%>
	<input type="hidden" name="hidTenpoCd"		id="hidTenpoCd">
	<input type="hidden" name="hidConfigFlg"	id="hidConfigFlg">
	<%
	'-- 設定ﾊﾟﾀｰﾝ検索画面関連のhidden項目
	%>
	<input type="hidden" name="hidPatternCD"	id="hidPatternCD">
	<input type="hidden" name="hidShoriMode"	id="hidShoriMode">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>

