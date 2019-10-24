<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev12.7.9 新規作成 by 佐藤
'************************************************************************

%>
<div class="divImageBox">
<%'【左側】%>
	<% if (aplngShiftMode = 0) then %>
	<%'PC/通常モード%>
		<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" class="img_left img_button" alt="プレビュー" onclick="asjPrepareExecute(1);">
	<% else %>
	<%'スマートフォン/通常モード、従業員固定モード%>
		<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" alt="検索実行" onclick="asjPrepareExecute(2);">
	<% end if %>

<%'【右側】%>
	<%'共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示%>
	<% if (aplngShiftMode = 0) or (aplngShiftMode = 1) then %>
	<%'PC/通常モード・スマートフォン/通常モード%>
	<%
		Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_SHIFT)
	%>
		<% if (aplngShiftMode = 0) then 
			'PC/通常モード
			'設定ﾎﾞﾀﾝ表示　%>
			<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
		<% end if %>
	<% end if %>

</div>
