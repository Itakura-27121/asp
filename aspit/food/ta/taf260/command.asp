<!-- command.asp Rev 11.6.24 -->
<%
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*	更新履歴		: Rev 11.6.24 新規作成 by 橋本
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
  <% If cfEqDeviceType(G_CON_DEVICE_PC) And Session("Wk_ComType") = 3  And apStrPhase <> "TAF240" And apStrPhase <> "TAF270" Then
     '左側 %>
  <img src="<% = G_CON_IMG_CMD_SEARCH_AGAIN %>" id="imgSearchAgain" alt="再検索" class="img_left img_nodisp img_button" onclick="asjOnclickSearchAgain()">
  <img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" alt="検索" class="img_left img_nodisp img_button" onclick="asjOnclickSearch()">
  <img src="<% = G_CON_IMG_CMD_FILEDOWNLOAD %>" id="imgFileDL" alt="ファイルレイアウトDL" class="img_left img_nodisp img_button" onclick="asjOnclickDownLoad()">

  <% '右側
	 Call csCommonCommandButton(P_CON_TITLE, apStrStartMode, SYS_PORTAL_ID_URIAGE) %>
  <img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" onclick="asjOnclickUpdate()">
  <img src="<% = G_CON_IMG_CMD_UPLOAD %>" id="imgUpLoad" alt="アップロード" class="img_right img_nodisp img_button" onclick="asjOnclickUpLoad()">
  <% Else
     '左側 %>
  <img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" alt="検索" class="img_left img_nodisp img_button" onclick="asjOnclickSearch()">
  <% '右側
	 Call csCommonCommandButton(P_CON_TITLE, apStrStartMode, SYS_PORTAL_ID_URIAGE) %>
  <img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" onclick="asjOnclickUpdate()">
  <% End If %>
  <% Call csBackCommandButton("frmSearch",xDispCount) %>
</div>
