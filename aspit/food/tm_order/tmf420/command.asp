<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.12.25 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(実行履歴ボタンの追加・ボタン位置の変更) by 藤本
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	 alt="検索実行"	title="検索実行"	src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdRecord"	 alt="承認履歴検索"	title="承認履歴検索"	src="<% = G_CON_IMG_CMD_APPROVE_HISTORY_SEARCH %>">
	<img class="img_left img_button CommandButton" name="imgCmdApprove" alt="承認"	title="承認"		src="<% = G_CON_IMG_CMD_APPROVE %>">
	<img class="img_left img_button CommandButton" name="imgCmdAllApprove" alt="一括承認"	title="一括承認"		src="<% = G_CON_IMG_CMD_APPROVE_ALL %>">
	<img class="img_left img_button CommandButton" name="imgCmdCheck" alt="確認"	title="確認"		src="<% = G_CON_IMG_CMD_KAKUNIN %>">
	<img class="img_left img_button CommandButton" name="imgCmdAllCheck" alt="一括確認"	title="一括確認"		src="<% = G_CON_IMG_CMD_KAKUNIN_ALL %>">
	<%'【右側】%>
	<%	
	Call csCommonCommandButtonBySpecificInfo(Trim(Request("hidStartMode")), apSpec)
	%>

	<img class="img_right img_button CommandButton KigyoShokuzaiSearch" id="imgCmdKigyoShokuzaiSearch"	alt="空番・重複検索" title="空番・重複検索" src="<% = G_CON_IMG_CMD_BLANK_OVERLAP_CHECK %>">
    <img class="img_right img_button CommandButton" name="imgCmdEndDaySettei" alt="取扱終了設定" title="取扱終了設定"
     src="<% cwStr(G_CON_IMG_CMD_TENPO_ENDDAYSETTEI) %>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm" alt="設定状況確認" title="設定状況確認"
     src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>"   />
	<img class="img_right img_button CommandButton" name="imgCmdExecuteHistory"	 alt="承認実行履歴"	title="承認実行履歴"	src="<% = G_CON_IMG_CMD_APPROVE_EXECUTE_HISTORY %>">
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	    <img class="img_right img_button CommandButton" name="imgCmdDownLoad" alt="ダウンロード"	title="ダウンロード"	src="<% = G_CON_IMG_CMD_DOWNLOAD %>">
	<%End If %>
	<input type="hidden" id="imgCmdKigyoShokuzaiSearch_LayerTop" value="100">
	<input type="hidden" id="imgCmdKigyoShokuzaiSearch_LayerLeft" value="20">
	<input type="hidden" id="imgCmdKigyoShokuzaiSearch_StartUpFlg" value="1">
</div>
