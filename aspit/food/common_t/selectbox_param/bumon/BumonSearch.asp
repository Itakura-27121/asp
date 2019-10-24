<!-- BumonSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : BumonSearch.asp
'*  機能概要        : 部門検索レイヤー共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.12.8  新規作成 by 末永
'*                  : Rev 15.1.29  バグ修正 by 吉村
'************************************************************************

Sub csCreateBumonSearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateBumonSearchLayerHtml_Param
'*  機能概要    : 部門検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 14.12.8  新規作成 by 末永
'*              : Rev 15.1.29  "選択店舗"のバグ修正 by 吉村
'*				: Rev 15.2.19  店舗セレクト連動時のみ選択店舗を表示 by 末永
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idBumonSearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">部門検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmBumonSearch<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">部門検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idBumonSearch<% = xSecond %>_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr id="idBumonSearch<% = xSecond %>_trTenpoSelect">
				<td class="common_search_cell_header">
					選択店舗
				</td>
				<td class="common_search_cell_field">
					<label id="idBumonSearch<% = xSecond %>_lblTenpoSelect" ></label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idBumonSearch<% = xSecond %>_txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idBumonSearch<% = xSecond %>_txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idBumonSearch<% = xSecond %>_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idBumonSearchArea<% = xSecond %>_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idBumonSearchArea<% = xSecond %>_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idBumonSearchArea<% = xSecond %>_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idBumonSearchArea<% = xSecond %>_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub

%>
