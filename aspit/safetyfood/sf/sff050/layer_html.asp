<!-- Rev24.06.17 layer_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>


<%
Sub asCreateHtml_CatalogLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_CatalogLayer()
'*  機能概要	: レイヤーのHTMLを出力する(カタログ)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<div id="idCatalogLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3" id="idCataloTitle">カタログ出力</div>
		</div>
	</div>
	<div id="idCatalogLayerMeisai">
	</div>
</div>
<form name="frmCatalog" target="_self" method="POST" action="../sff050/file_download.asp">
	<input type="hidden" id="hidSessionId"     name="hidSessionId"    value="<%= Session.SessionID%>">
	<input type="hidden" id="hidWorkDateTime"  name="hidWorkDateTime" value="<%= agstrDefault_WorkDateTime%>">
	<input type="hidden" id="hidKickDateTime"  name="hidKickDateTime" value="">
	<input type="hidden" id="hidShoriMode"     name="hidShoriMode"    value="2">
	<input type="hidden" id="hidPatternId"     name="hidPatternId"    value="">
</form>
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
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'************************************************************************
%>
<div id="idDownloadLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">ダウンロード</div>
		</div>
	</div>
	<div id="idDownloadMeisaiArea">
	    <div id="idCatalogLayerMeisai" style="height:60px;">
	    </div>
	    <div id="idDownloadLayerMeisai" style="height:60px;">
	    </div>
	    <div id="idDownloadLayerMessage">
	    </div>
	</div>
	
</div>
<form name="frmDownload" target="_self" method="POST" action="../sff050/file_download.asp">
	<input type="hidden" id="hidDownloadSessionId"     name="hidSessionId"    value="<%= Session.SessionID%>">
	<input type="hidden" id="hidDownloadWorkDateTime"  name="hidWorkDateTime" value="<%= agstrDefault_WorkDateTime%>">
	<input type="hidden" id="hidDownloadShoriMode"     name="hidShoriMode"    value="1">
	<input type="hidden" id="hidDownloadPatternId"     name="hidPatternId"    value="">
</form>

<form name="frmCatalog" target="_self" method="POST" action="../sff050/file_download.asp">
	<input type="hidden" id="hidCatalogSessionId"     name="hidSessionId"    value="<%= Session.SessionID%>">
	<input type="hidden" id="hidCatalogWorkDateTime"  name="hidWorkDateTime" value="<%= agstrDefault_WorkDateTime%>">
	<input type="hidden" id="hidCatalogKickDateTime"  name="hidKickDateTime" value="">
	<input type="hidden" id="hidCatalogShoriMode"     name="hidShoriMode"    value="2">
	<input type="hidden" id="hidCatalogPatternId"     name="hidPatternId"    value="">
</form>

<%
End Sub
%>

<%
Sub asCreateHtml_SelectDownloadLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_SelectDownloadLayer()
'*  機能概要	: レイヤーのHTMLを出力する(項目選択ダウンロード)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev13.9.24 新規作成 by 成尾
'*  			: Rev 17.11.27 No.17_065 商品情報検索システム改修_2次 by 矢俣
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************
%>
<div id="idSelectDownloadLayer" class="PopupWrapper" style="width:auto;">
    

    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>"  alt="閉じる" class="img_button PopupCloser" style="float:right; margin-top:2px; margin-left:20px;">
    
    <img src="<%= G_CON_IMG_BTN_SUB_OUTPUT%>" id="SelectdownloadOutputButtomUpper" alt="CSV出力" class="img_button SelectDownloadOutputButton" onclick="afAjax_ExecuteSearch_SelectDownload($('#selDownloadPattern').val());" style="float:right;">

    <img src="<%= G_CON_IMG_BTN_SENTAKU_IKKATSU_KAIJO%>" id="Sentakuikkatsukaijo" alt="選択一括解除" class="img_button" onclick="afAjax_SentakuIkkatsuKaijo();" style="float:right;">    
    <div id="idSentakuKoumokusu" style="float:right; margin-right:20px; margin-top:5px;">選択項目数：0</div>
	
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">項目選択ダウンロード</div>
		</div>
	</div>
	<div id="idSelectDownloadLayerMeisai">
	</div>
	<div id="idSelectDownloadFooter" style="margin-top:10px;">
	    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="SelectdownloadCloseButtomlower"  alt="閉じる" class="img_button PopupCloser" style="float:right; margin-top:2px; margin-left:20px;">
        <img src="<%= G_CON_IMG_BTN_SUB_OUTPUT%>" id="SelectdownloadOutputButtomlower" alt="CSV出力" class="img_button SelectDownloadOutputButton" onclick="afAjax_ExecuteSearch_SelectDownload($('#selDownloadPattern').val());" style="float:right;">
        <img src="<%= G_CON_IMG_BTN_SENTAKU_IKKATSU_KAIJO%>" id="Sentakuikkatsukaijolower" alt="選択一括解除" class="img_button " onclick="afAjax_SentakuIkkatsuKaijo();" style="float:right;">
    </div>
    <div id="idSelectDownloadLayerMessage"></div>
</div>

<%
End Sub
%>



<%
Sub asCreateHtml_HanbaiJissekiLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_HanbaiJissekiLayer()
'*  機能概要	: レイヤーのHTMLを出力する(販売実績)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<div id="idHanbaiJissekiLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">販売実績</div>
		</div>
	</div>
	<div id="idHanbaiJissekiLayerHeader">
	</div>
	<div id="idHanbaiJissekiLayerMeisai">
	</div>
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_ToriatsukaiInfoLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_ToriatsukaiInfoLayer()
'*  機能概要	: レイヤーのHTMLを出力する(取扱情報)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<div id="idToriInfoLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">取扱情報</div>
		</div>
	</div>
	<div id="idToriInfoLayerMeisai">
	</div>
</div>
<%
End Sub
%>


<%
Sub asCreateHtml_ShohinInfoLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_ShohinInfoLayer()
'*  機能概要	: レイヤーのHTMLを出力する(商品情報)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>
<div id="idShohinShosaiLayer" class="PopupWrapper">
	<table>
	<tr>
		<td>
			データカテゴリ
		</td>
		<td>
			<select>
				<option>商品情報</option>
				<option>ITF情報</option>
				<option>内訳情報</option>
				<option>画像情報</option>
			</select>
		</td>
	</tr>
	<tr>
		<td>
			項目カテゴリ
		</td>
		<td>
			<select>
				<option>商品基本</option>
				<option>調理方法</option>
				<option>表示</option>
				<option>品質一般</option>
				<option>品質詳細</option>
				<option>アレルゲン</option>
				<option>遺伝子組み換え</option>
				<option>計算用栄養成分</option>
				<option>表示用栄養成分</option>
				<option>酒類</option>
				<option>価格</option>
				<option>運用・管理用</option>
				<option>使用期間</option>
			</select>
		</td>
	</tr>
	</table>
	
	<table class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="200px">
		<col width="400px">
	</colgroup>
	<tr>
		<td class="cell_header">メーカーコード区分</td>
		<td class="cell_field">7桁JANメーカーコード</td>
	</tr>
	<tr>
		<td class="cell_header">メーカーコード</td>
		<td class="cell_field">09121110</td>
	</tr>
	<tr>
		<td class="cell_header">メーカープライベートコード</td>
		<td class="cell_field">prv000001</td>
	</tr>
	<tr>
		<td class="cell_header">共通商品コード</td>
		<td class="cell_field">0000000000000</td>
	</tr>
	<%For xIdx = 0 To 20%>
	<tr>
		<td class="cell_header forLinkText">NNNNNNNNNNNNNNNNNNN</td>
		<td class="cell_field"></td>
	</tr>
	<%Next%>
	</table>
</div>
<%
End Sub
%>
