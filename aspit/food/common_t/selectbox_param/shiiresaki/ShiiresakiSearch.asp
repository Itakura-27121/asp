<!-- ShiiresakiSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiSearch.asp
'*  機能概要        : 仕入先検索レイヤー共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************

Sub csCreateShiiresakiSearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresakiSearchLayerHtml_Param
'*  機能概要    : 仕入先検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idShiiresakiSearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">仕入先選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmShiiresakiSearch<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">仕入先検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idShiiresakiSearch<% = xSecond %>_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr id="idShiiresakiSearchArea<% = xSecond %>_trDataType" class="nodisp">
				<td class="common_search_cell_header">
					表示対象
				</td>
				<td class="common_search_cell_field">
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						 checked />仕入先
					</label>
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>"
						 />配送店舗
					</label>
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>"
						 />全て
					</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idShiiresakiSearch<% = xSecond %>_txtCodeFrom" maxlength="8" class="txtNum8">
					～
					<input type="text" id="idShiiresakiSearch<% = xSecond %>_txtCodeTo" maxlength="8" class="txtNum8">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idShiiresakiSearch<% = xSecond %>_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idShiiresakiSearchArea<% = xSecond %>_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idShiiresakiSearchArea<% = xSecond %>_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idShiiresakiSearchArea<% = xSecond %>_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idShiiresakiSearchArea<% = xSecond %>_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub


Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param
'*  機能概要    : 仕入先検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'************************************************************************
	Call csCreateShiiresakiSearchLayerHtml_Param(vblnIsSecond)
End Sub
%>
