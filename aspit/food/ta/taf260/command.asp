<!-- command.asp Rev 18.4.11 -->
<%
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*	更新履歴		: Rev 11.6.24 新規作成 by 橋本
'*	        		: Rev 18.4.11 No.17_016 売上データアップロード(s-582) by 矢俣
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./command_js.asp"-->
<%
'コマンド画面用Javascript作成
Call asCreateCommandJavascript()

'画面表示カウントを取得
Dim xDispCount
Dim xCookieCount
Call cfMoveCount(xCookieCount,xDispCount)

%>
<div class="divImageBox">
  <% '左側 %>
  <img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" alt="検索" class="img_left img_nodisp img_button" onclick="asjOnclickSearch()">

  <% '右側
	 Call csCommonCommandButton(P_CON_TITLE, apStrStartMode, SYS_PORTAL_ID_URIAGE) %>
  <img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" onclick="asjOnclickUpdate()">
  <% If apBlnGoToTAFC20Flg AND cfEqDeviceType(G_CON_DEVICE_PC) And apStrPhase <> "TAF240" And apStrPhase <> "TAF270" Then%>
    <img src="<% = G_CON_IMG_CMD_GOTO_URIAGE_UPLOAD %>" id="imgGotoTAFC20" alt="売上データアップロードへ" class="img_right img_nodisp img_button" onclick="asjOnclickGotoTAFC20()">
  <% End If %>
  <% Call csBackCommandButton("frmSearch",xDispCount) %>
</div>
