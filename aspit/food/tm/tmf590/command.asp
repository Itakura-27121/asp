<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	版数			: 001
'*	機能概要		: タイトル画面表示
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: Rev 11.12.14 新勤怠管理対応 by 高木
'*					: Rev 14.10.17 勤怠シフト時間別設定コマンド追加 by 藤本
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<a href="default.asp?hidStartMode=<% = Request("hidStartMode") %>"><img src="<% = G_CON_IMG_CMD_CONF_BASE %>" id="imgConfigBase"
	 alt="基本設定" border="0" class="img_left img_button" /></a>
	<a href="config_timezone.asp?hidStartMode=<% = Request("hidStartMode") %>"><img src="<% = G_CON_IMG_CMD_CONF_TIME_ZONE %>" id="imgTimeZone"
	 alt="単価時間帯設定" border="0" class="img_left img_nodisp img_button" /></a>
	<a href="config_work_kbn.asp?hidStartMode=<% = Request("hidStartMode") %>"><img src="<% = G_CON_IMG_CMD_CONF_KINMU_KBN %>" id="imgWorkKbn"
	 alt="勤務区分設定" border="0" class="img_left img_nodisp img_button" /></a>
	<a href="config_inputctrl_list.asp?hidStartMode=<% = Request("hidStartMode") %>&hidHyojiKensu=<%= csLoadCookie("SelKensu_inputCtrl",10) %>">
		<img src="<% = G_CON_IMG_CMD_KINTAI_INPUTCTRL %>" id="imgInputCtrlKbn" alt="勤怠入力制御設定" border="0" class="img_left img_nodisp img_button" />
	</a>
	<a href="config_timeinputctrl_list.asp?hidStartMode=<% = Request("hidStartMode") %>&hidHyojiKensu=<%= csLoadCookie("SelKensu_timeInputCtrl",10) %>">
		<img src="<% = G_CON_IMG_CMD_TIMEREC_INPUTCTRL %>" id="imgTimeInputCtrlKbn" alt="ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定" border="0" class="img_left img_nodisp img_button" />
	</a>
	 <a href="config_work_shift_time.asp?hidStartMode=<% = Request("hidStartMode") %>"><img src="<% = P_CON_IMG_CMD_SHIFT_TIME_ZONE %>" id="imgWorkShiftTime"
	 alt="勤怠・シフト時間帯設定" border="0" class="img_left img_button" /></a>
	<%'【右側】%>
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"), SYS_PORTAL_ID_KINTAI) %>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" />
</div>

