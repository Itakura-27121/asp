<!-- result_message_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_ResultMessage()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessage()
'*  機能概要    : 結果メッセージ画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.04.24 gmfa20→tmfa20 by樋野
'************************************************************************
	Dim xIdx
%>


<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_CreateMessageHtml(apstrMessage)
%>

<% If apstrCommandName = "imgCmdApply" Then %>
<div style="width:900px;text-align:center;">
	<img src="<% = P_CON_IMG_BTN_GOTO_ORDERBOOK_MST %>" name="imgBtnOrderBookMaster" alt="オーダーブックマスタ（食材指定）へ" class="img_button img_nodisp" />
	<img src="<% = P_CON_IMG_BTN_GOTO_ORDERBOOK_MST_DIS %>" name="imgBtnOrderBookMaster_Disabled" class="img_nodisp" />
</div>
<form name="frmGotoOrderBookMaster" action="<%=P_CON_URL_GOTO_ORDERBOOK_MST %>" method="POST" target="_self" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type ="hidden"  name = "hidFromGMF210" value ="true"  />
	<input type ="hidden"  name = "hidKSyokuzaiCd" value ="<%= apstrKigyoShokuzaiCd %>"  />
	<input type ="hidden"  name = "hidKSyokuzaiNm" value ="<%= apstrKigyoShokuzaiName %>"  />
	<input type ="hidden"  name = "hidKigyoCd" value ="<%= aplngKigyoCd %>"  />
	<input type ="hidden"  name = "hidOB_KigyoCd" value ="<%= aplngKigyoCd %>"  />
	<input type ="hidden"  name = "hidOB_KSyokuzaiCd" value ="<%= apstrKigyoShokuzaiCd %>"  />
</form>
<%  End If
    'ｵｰﾀﾞｰﾌﾞｯｸへ遷移できない場合はメッセージを表示 
    If apstrMessage_Hosoku <> "" Then
        Call asCreateHtml_CreateMessageHtml(apstrMessage_Hosoku)
    End If

%>


<%
End Sub
%>
