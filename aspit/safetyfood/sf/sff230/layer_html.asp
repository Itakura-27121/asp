<!-- Rev12.11.6 layer_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>


<%
Sub asCreateHtml_UploadLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_UploadLayer()
'*  機能概要	: レイヤーのHTMLを出力する(アップロード)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="idUploadLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" id="idUploadLayerClose" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3" id="idCataloTitle">アップロード</div>
		</div>
	</div>
	<%'アップロードHTML用div%>
	<div id="idUploadLayerMeisai"></div>
	<%'アップロード用iFrame%>
	<iframe id="ifraUpload" name="ifraUpload" class="nodisp"></iframe>
	<%'処理率取得用div%>
	<div id="idUploadLayerForProgress" class="nodisp"></div>
	<%'処理率取得用form%>
	<form name="frmUploadForProgress">
		<input type="hidden" name="hidSessionId"    value="<%= Session.SessionID%>">
		<input type="hidden" name="hidWorkDateTime" value="<%= agstrDefault_WorkDateTime%>">
	</form>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_DownloadLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_DownloadLayer()
'*  機能概要	: レイヤーのHTMLを出力する(ダウンロード)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="idDownloadLayer" class="sff220PopupLayer PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">ダウンロード</div>
		</div>
	</div>
	<div id="idDownloadLayerMeisai">
	</div>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_PublishLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_PublishLayer()
'*  機能概要	: レイヤーのHTMLを出力する(見積書発行)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="idPrintEstimateLayer" class="sff220PopupLayer PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">見積書選択</div>
		</div>
	</div>
	<div id="idPrintEstimateLayerMeisai">
	</div>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_OutputAddressLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_OutputAddressLayer()
'*  機能概要	: レイヤーのHTMLを出力する(連絡票出力)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="idPrintRenrakuHyoLayer" class="sff220PopupLayer PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">連絡票出力</div>
		</div>
	</div>
	<div id="idPrintRenrakuHyoLayerMeisai">
	</div>
</div>
<%
End Sub
%>