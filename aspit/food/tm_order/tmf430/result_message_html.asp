<!-- result_message_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_ResultMessage()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessage()
'*  機能概要    : 結果メッセージ画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.5.20  承認遷移からの新規時は食材仕入先設定への画面遷移ボタンを表示するように修正 by 吉村
'*              : Rev 14.6.13  仕入先設定ボタンはPCのみ表示 by 江崎
'************************************************************************
	Dim xIdx
%>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_CreateMessageHtml(apstrMessage)
%>

<% If False Then '★★★一次リリースでは隠す★★★ If apblnShowBtnOrderBookMaster And cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<form name="frmGotoOrderBookMaster" action="<% = P_CON_ORDER_BOOK_MASTER_URL %>" method="POST" target="_self" onsubmit="return false">
<div style="width:900px;text-align:center;">
	<img src="<% = P_CON_IMG_BTN_GOTO_ORDERBOOK_MST %>" name="imgBtnOrderBookMaster" alt="オーダーブックマスタ（食材指定）へ" class="img_button" />
	<input type="hidden" name="hidFromGMF210" value="true" />
	<input type="hidden" name="hidKSyokuzaiCd" value="<% = apstrKigyoShokuzaiCd %>" />
	<input type="hidden" name="hidKSyokuzaiNm" value="<% = apstrKigyoShokuzaiName %>" />
	<input type="hidden" name="hidKigyoCd" value="<% = aplngLogonKigyoCd %>" />
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</div>
</form>
<% End If %>
<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<% If apblnShowBtnSettingShiiresaki Then %>
<form name="frmOpenSettingShiiresaki" action="<% = P_CON_SETTING_SHIIRESAKI_URL %>" method="POST" target="WindowConfig" onsubmit="return false">
<div style="width:900px;text-align:center;">
	<img src="<% = P_CON_IMG_BTN_SETTING_SHIIRESAKI %>" name="imgBtnSettingShiiresaki" alt="食材仕入先設定へ" class="img_button" />
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidSyokuzaiCD" value="<% = apstrKigyoShokuzaiCd %>" />
	<input type="hidden" name="hidSyokuzaiID" value="<% = aplngShokuzaiId %>" />
</div>
</form>
<% End If %>
<% End If %>

<%
End Sub
%>
