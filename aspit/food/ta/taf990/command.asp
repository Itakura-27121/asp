<!-- commond.asp -->
<%
'************************************************************************
'*  ファイル名　　: commond.asp
'*  機能概要　　　: コマンドボタン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<a href="#"><img src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgKensaku" name="imgKensaku" alt="検索実行" border="0" class="img_button img_left" 
	 onclick="asKensakuClick();"></a>
	
	<%'【右側】%>
	<%
	'ヘルプ・メニューに戻る・閉じる ボタン
	Call csCommonCommandButton(P_CON_TITLE, apStrStartMode,SYS_PORTAL_ID_URIAGE)%>
	<a href="#"><img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" name="imgUpdate" alt="更新" class="img_right img_nodisp img_button"
	 onclick="asKoushinClick();"></a>
	<%
	'☆☆ 戻るボタン ☆☆
	Call csBackCommandButton("frmKensaku",apstrDispCount)
	%>
</div>