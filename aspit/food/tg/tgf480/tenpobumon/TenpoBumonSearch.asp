<!-- TenpoSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : TenpoBumonSearch.asp
'*  機能概要        : 店舗部門検索レイヤー共通処理【在庫照会機能専用】
'*  備考            : 
'*  更新履歴        : Rev 15.2.19 新規作成 by末永
'************************************************************************

Sub asCreateTenpoBumonSearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub asCreateTenpoSearchLayerHtml_Param
'*  機能概要    : 店舗検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idTenpoBumonSearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:700px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">店舗部門検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<table style="width:100%; float:left;">	
		<tr>
			<td colspan="4" class="common_search_cell_header">店舗部門検索
				<img src="<% = G_CON_IMG_BTN_MAXIMIZE %>" id="idTenpoBumonSearchLayer<% = xSecond %>" class="img_button img_right SearchCloser<% = xSecond %>" alt="検索条件部の非表示" title="検索条件部の非表示">
			</td>
			
		</tr>	
	</table>
	<div id="divKensaku_TenpoBumonSearch<% = xSecond %>" style="width:100%; text-align:left;">
		<form id="frmTenpoBumonSearch<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="100px">
				<col width="250px">
				<col width="100px">
				<col width="*">
			</colgroup>

			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field" colspan="3">
					<select id="idTenpoBumonSearch<% = xSecond %>_selDispMaxCnt" class="selNum2">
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
					店舗コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idTenpoBumonSearch<% = xSecond %>_txtTenpoCodeTo" maxlength="4" class="txtNum4">
				</td>
				<td class="common_search_cell_header">
					部門コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idTenpoBumonSearch<% = xSecond %>_txtBumonCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idTenpoBumonSearch<% = xSecond %>_txtBumonCodeTo" maxlength="4" class="txtNum4">
				</td>				
			</tr>
			<tr>
				<td class="common_search_cell_header">
					店舗名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idTenpoBumonSearch<% = xSecond %>_txtTenpoName" maxlength="30" style="width:200px;">＊
				</td>
				<td class="common_search_cell_header">
					部門名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idTenpoBumonSearch<% = xSecond %>_txtBumonName" maxlength="30" style="width:200px;">＊
				</td>				
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idTenpoBumonSearchArea<% = xSecond %>_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idTenpoBumonSearchArea<% = xSecond %>_CommandWrapper" style="width:100%; height:50px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idTenpoBumonSearchArea<% = xSecond %>_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idTenpoBumonSearchArea<% = xSecond %>_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>