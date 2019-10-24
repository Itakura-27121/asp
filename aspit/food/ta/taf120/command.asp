<!-- commond.asp -->
<%
'************************************************************************
'*  ファイル名　　: commond.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.20 新規作成 by 神田
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<a href="#"><img src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgKensaku" name="imgKensaku" alt="検索実行" border="0" class="img_button img_left" 
	 onclick="asKensakuClick();"></a>
	
	<%'【右側】%>
	<%
	'ﾍﾙﾌﾟ・ﾒﾆｭｰに戻る・閉じる ﾎﾞﾀﾝ
	Call csCommonCommandButton(P_CON_TITLE, apStrStartMode,SYS_PORTAL_ID_URIAGE)%>
	<a href="#"><img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" name="imgUpdate" alt="更新" class="img_right img_nodisp img_button"
	 onclick="asKoushinClick();"></a>
	<%
	'☆☆ 戻るﾎﾞﾀﾝ ☆☆
	Call csBackCommandButton("frmKensaku",apstrDispCount)
	%>
</div>
