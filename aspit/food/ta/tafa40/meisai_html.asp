<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>
<div>
	<iframe src="upload_iframe_vbs.asp?hidPhase=<%= P_CON_SHORI_MODE_MEISAI %>" name="ifra_Upload" 
			scrolling="no" frameborder="0" width="600px" height="auto" marginheight=0 marginwidth=0 framespacing=0>
		<input type="hidden" name="hidPhase" id="hidPhase" value="0">
	</iframe>
	<form id="idUpLoadProgress" name="frmUpLoadProgress" action="uploadhistory_ajax_search.asp" method="post">
		<input type="hidden" name="hidPhase" id="hidPhase" value="1">
		<input type="hidden" name="hidSyoriMode" id="hidSyoriMode" value="1">
	</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisaiView" style="height:auto;">
</div>
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idULHistLayer" class="PopupWrapper">
</div>


<%
End Sub
%>
