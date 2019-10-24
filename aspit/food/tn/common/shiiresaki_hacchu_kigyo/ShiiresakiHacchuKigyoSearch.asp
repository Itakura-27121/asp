<!-- ShiiresakiHacchuKigyoSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuKigyoSearch.asp
'*  機能概要        : 仕入先発注企業検索レイヤー(仕入先発注用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************

Sub csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN
'*  機能概要    : 仕入先発注企業検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idShiiresakiHacchuKigyoSearchArea<% = xSecond %>_TN" class="PopupWrapper<% = xSecond %> common_search_background" style="width:480px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left clsShiiresakiHacchuKigyoSearchTitle<% = xSecond %>_TN">仕入先発注企業検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmShiiresakiHacchuKigyoSearch<% = xSecond %>_TN" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header clsShiiresakiHacchuKigyoSearchTitle<% = xSecond %>_TN">仕入先発注企業検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idShiiresakiHacchuKigyoSearch<% = xSecond %>_TN_selDispMaxCnt" class="selNum2">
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
					<input type="text" id="idShiiresakiHacchuKigyoSearch<% = xSecond %>_TN_txtCodeFrom" maxlength="20" class="txtAlphabet" style="width:165px;">
					～
					<input type="text" id="idShiiresakiHacchuKigyoSearch<% = xSecond %>_TN_txtCodeTo" maxlength="20" class="txtAlphabet" style="width:165px;">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idShiiresakiHacchuKigyoSearch<% = xSecond %>_TN_txtName" maxlength="50" style="width:320px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idShiiresakiHacchuKigyoSearchArea<% = xSecond %>_TN_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idShiiresakiHacchuKigyoSearchArea<% = xSecond %>_TN_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idShiiresakiHacchuKigyoSearchArea<% = xSecond %>_TN_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idShiiresakiHacchuKigyoSearchArea<% = xSecond %>_TN_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub


Sub csCreateShiiresakiHacchuKigyoSearchLayerHtml_NoFrame_TN(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresakiHacchuKigyoSearchLayerHtml_NoFrame_TN
'*  機能概要    : 仕入先発注企業検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'************************************************************************
	Call csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(vblnIsSecond)
End Sub
%>
