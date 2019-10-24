<!-- Rev11.10.11 layer_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_KomokuExplainLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_KomokuExplainLayer() 
'*  版数		: 001
'*  機能概要	: レイヤーのHTMLを出力する(項目説明画面)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'************************************************************************
%>
<div id="idKomokuLayer" class="PopupWrapper" style="width:500px; top:600px; left:600px; padding:20px; background-color:white;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div id="idKomokuExplainLayer">
	</div>
</div>
<%
End Sub
%>
