<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<!--再検索ボタン-->
	<img src="<% = G_CON_IMG_CMD_SEARCH_AGAIN %>" id="imgSearch" name="imgSearch" alt="再検索" class="img_left img_button" style="display:none;" />
	<!--明細表示ボタン-->
	<img src="<% = G_CON_IMG_CMD_MEISAI %>" id="imgMeisai" name="imgMeisai" alt="明細表示" class="img_left img_button" style="display:none;" />
	<%'【右側】%>
	<% Call csCommonCommandButton("従業員ダウンロード", Trim(Cstr(Request("hidStartMode"))),SYS_PORTAL_ID_KINTAI) %>
	<!--アップロードボタン-->
	<img src="<% = G_CON_IMG_CMD_UPLOAD %>" id="imgUpload" name="imgUpload" alt="アップロード" class="img_right img_button" style="display:none;" />
	<!--ダウンロードボタン-->
	<img src="<% = G_CON_IMG_CMD_DOWNLOAD %>" id="imgDownload" name="imgDownload" alt="ダウンロード" class="img_right img_button" style="display:none;"
	 ondblclick="return false;" />
</div>
