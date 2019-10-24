<!-- command_sub.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : command_sub.asp
'*  機能概要    : コマンド部
'*  備考        : 
'*  更新履歴    : Rev 13.12.24 新規作成 by原田
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 17.3.13  コマンド部の横幅を修正 by 末永
'************************************************************************
%>
<%'※コマンドボタンを追加する際は、全ボタン表示時に二段とならないように横幅の調整を実施して下さい%>
<div class="divImageBox" style="width:1320px">
	<%'【左側】%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	    alt="検索実行"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdInsertGamen" alt="検索画面"		src="<% = G_CON_IMG_CMD_MOVE_SEARCH %>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"	    alt="新規登録"		src="<% = G_CON_IMG_CMD_INSERT %>">
	<img class="img_left img_button CommandButton" name="imgCmdKoumoku"     alt="表示項目設定"	src="<%= G_CON_IMG_CMD_KOUMOKU_SET %>">
	<img class="img_left img_button CommandButton" name="imgCmdKoumoku_DL" 	alt="ダウンロード出力項目設定"  src="<%= G_CON_IMG_CMD_KOUMOKU_SET_DL %>">
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdateHistory"  alt="アップロード履歴"  src="<%= G_CON_IMG_CMD_UPLOAD_HISTORY %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpload"	        alt="アップロード"	    src="<%= G_CON_IMG_CMD_UPLOAD %>">
	<img class="img_right img_button CommandButton" name="imgCmdDownload"	    alt="ダウンロード"	    src="<%= G_CON_IMG_CMD_DOWNLOAD %>">
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"	        alt="更新"  		    src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdOverwrite"	    alt="企業情報上書更新"  src="<%= G_CON_IMG_CMD_OVERWRITE %>">
    <img class="img_right img_button CommandButton" name="imgCmdEndDaySettei" alt="取扱終了設定" title="取扱終了設定"
     src="<% cwStr(G_CON_IMG_CMD_TENPO_ENDDAYSETTEI) %>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm" alt="設定状況確認" title="設定状況確認"
     src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>">
</div>
