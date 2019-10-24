<!-- Rev11.10.11 common_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Common_AjaxWait()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Common_AjaxWait() 
'*  機能概要	: Ajax処理待ち画像のHTMLを生成する
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>
<iframe src="../../../food/common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>
<%	
End Sub
%>

<%
Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Common_Message() 
'*  機能概要	: メッセージ表示用のHTMLを生成する
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'************************************************************************
%>
<div id="idJyokenMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<span class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;">
	</span>
</div>
<%	
End Sub
%>
