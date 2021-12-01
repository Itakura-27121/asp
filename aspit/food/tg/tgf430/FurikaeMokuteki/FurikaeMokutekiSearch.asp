<!-- FurikaeMokutekiSearch.asp -->

<%
'************************************************************************
'*  ファイル名  : FurikaeMokutekiSearch.asp
'*  機能概要    : 振替目的検索レイヤー処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No17 by 吉村
'************************************************************************
'■定数（値の持ち方）
Const P_CON_FURIKAEMOKUTEKI_SEARCH_VALUE_TYPE_CODE			= 0		'振替目的CD4桁

'■定数（検索レイヤ表示タイプ）
Const P_CON_FURIKAEMOKUTEKI_SEARCH_DATA_TYPE_FURIKAEMOKUTEKI	= 1		'振替目的

%>
<%
Sub asCreateFurikaeMokutekiSearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub asCreateFurikaeMokutekiSearchLayerHtml_Param
'*  機能概要    : 振替目的検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No17 by 吉村
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idFurikaeMokutekiSearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:400px; min-height:250px;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">振替目的選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmFurikaeMokutekiSearch<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">振替目的検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" width="80px">
					表示件数
				</td>
				<td class="common_search_cell_field" width="*">
					<select id="idFurikaeMokutekiSearch<% = xSecond %>_selDispMaxCnt" class="selNum2" style="width:50px;">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idFurikaeMokutekiSearch<% = xSecond %>_txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idFurikaeMokutekiSearch<% = xSecond %>_txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idFurikaeMokutekiSearch<% = xSecond %>_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			</table>
			<input type="hidden" id="idFurikaeMokutekiSearch<% = xSecond %>_HaisouFurikaeTenpoFlg" value="<%= apHaisouFurikaeTenpoFlg%>" />
		</form>
	</div>
	<br />
	<%'明細部%>
	<div id="idFurikaeMokutekiSearchArea<% = xSecond %>_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idFurikaeMokutekiSearchArea<% = xSecond %>_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idFurikaeMokutekiSearchArea<% = xSecond %>_btnClear" alt="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idFurikaeMokutekiSearchArea<% = xSecond %>_btnSearch" alt="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>
<%

Sub csCreateFurikaeMokutekiSearchLayerHtml_NoFrame_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateFurikaeMokutekiSearchLayerHtml_NoFrame_Param
'*  機能概要    : 振替目的検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'************************************************************************
	Call csCreateFurikaeMokutekiSearchLayerHtml_Param(vblnIsSecond)
End Sub
%>