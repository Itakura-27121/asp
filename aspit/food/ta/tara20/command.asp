<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】ボタンなし %>
	<img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearchExecute" alt="検索実行"   class="img_left img_button img_nodisp" />
	<img src="<% = G_CON_IMG_CMD_PREVIEW %>"       id="imgPreview"       alt="プレビュー" class="img_left img_button img_nodisp" />
	<%'【右側】%>
	<% Call csCommonCommandButton(apstrTitle, Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_URIAGE) %>
	<img src="<% = G_CON_IMG_CMD_PDF %>"           id="imgPdfBase"       alt="帳票設定"   class="img_right img_button img_nodisp" />
</div>
