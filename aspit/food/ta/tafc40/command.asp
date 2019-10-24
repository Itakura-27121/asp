<!-- commond.asp -->
<%
'************************************************************************
'*  ファイル名　　: commond.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
%>
<div class="divImageBox">
	<%'【左側】%>
	<a href="#"><img src="<%cwStr(G_CON_IMG_CMD_SEARCHEXECUTE)%>" id="imgKensaku" name="imgKensaku" alt="検索実行" border="0" class="img_button img_left" 
	 onclick="asKensakuClick();"></a>
	
	<%'【右側】%>
	<%
	'ﾍﾙﾌﾟ・ﾒﾆｭｰに戻る・閉じる ﾎﾞﾀﾝ
	Call csCommonCommandButton(P_CON_TITLE, apStrStartMode,SYS_PORTAL_ID_URIAGE)%>
	<a href="#"><img src="<%cwStr(G_CON_IMG_CMD_UPDATE)%>" id="imgUpdate" name="imgUpdate" alt="更新" class="img_right img_nodisp img_button"
	 onclick="asKoushinClick();"></a>
</div>
