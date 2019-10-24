<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名: command.asp
'*  機能概要　: コマンド画面を表示
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
	'画面表示カウントを取得
	Dim xCookieCount
	Dim xDispCount
	Call cfMoveCount(xCookieCount,xDispCount)	
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_NIKKEI_COMPARE%>" id="imgNikkei" class="img_left img_button" alt="日計比較" />
	<img src="<%=G_CON_IMG_CMD_JIKANTAI_COMPARE%>" id="imgJikantai" class="img_left img_button" alt="時間帯比較" />
	<img src="<%=G_CON_IMG_CMD_JIKAN_COMPARE%>" id="imgJikan" class="img_left img_button" alt="時間比較" />
	<img src="<%=G_CON_IMG_CMD_BUMON_COMPARE%>" id="imgBumon" class="img_left img_button" alt="部門比較" />
	<img src="<%=G_CON_IMG_CMD_MENU_COMPARE%>" id="imgMenu" class="img_left img_button" alt="メニュー比較" />
	<img src="<%=G_CON_IMG_CMD_DETAILANALYZE%>" id="imgDetail" class="img_left img_button" alt="詳細分析">

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_URIAGE) %>
	<%'戻るﾎﾞﾀﾝ表示
	Call csBackCommandButton("frmKensaku",xDispCount)
  %>
</div>
