<!-- command.asp -->
<%
'************************************************************************
'*	ファイル名　: command.asp
'*  版数　　　　: 001
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
%>

<%
Sub asMakeHtml_Command()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Command()
'*  版数　　　: 001
'*  機能概要　: コマンド部メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*			  : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************
%>
<div class="divImageBox divImageBoxRed">
	<%'基本設定%>
	<img src="<%=G_CON_IMG_CMD_CONF_BASE%>" id="imgConfigBase" alt="基本設定" class="img_left img_button">
	<img src="<%=G_CON_IMG_CMD_CONF_THRESHOLD%>" id="imgConfigBase_s" alt="閾値設定" class="img_left img_button">
	<img src="<%=G_CON_IMG_CMD_CONF_SALE_PROMOTION%>" id="imgConfigBase_h" alt="販促設定" class="img_left img_button">
	<%'【右側】%>
	<%' 共通関数で閉じる(戻る)、ヘルプボタンを表示%>
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_URIAGE) %>
	<img src="<%=G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_button" />
	<img src="<%=G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="削除" class="img_right img_button img_hidden" />
</div>
<%
End Sub
%>
