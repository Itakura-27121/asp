<!-- Tenpo_tmf410_Search.asp -->

<%
'************************************************************************
'*  モジュール名    : Tenpo_tmf410_Search.asp
'*  機能概要        : 店舗検索レイヤー共通処理
'*  備考            : ★★★★★★★★★★★★★★★★★★★
'*                  : 標準店舗セレクトのRev 13.12.18から分岐
'*                  : 業態CDによる絞り込みを実装した
'*                  : ★★★★★★★★★★★★★★★★★★★
'*  更新履歴        : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************

Sub csCreateTenpo_tmf410_SearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateTenpo_tmf410_SearchLayerHtml_Param
'*  機能概要    : 店舗検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idTenpo_tmf410_SearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">店舗検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmTenpo_tmf410_Search<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idTenpo_tmf410_Search<% = xSecond %>_selDispMaxCnt" class="selNum2">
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
					<input type="text" id="idTenpo_tmf410_Search<% = xSecond %>_txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idTenpo_tmf410_Search<% = xSecond %>_txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idTenpo_tmf410_Search<% = xSecond %>_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idTenpo_tmf410_SearchArea<% = xSecond %>_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idTenpo_tmf410_SearchArea<% = xSecond %>_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idTenpo_tmf410_SearchArea<% = xSecond %>_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idTenpo_tmf410_SearchArea<% = xSecond %>_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub


Sub csCreateTenpo_tmf410_SearchLayerHtml_NoFrame_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateTenpo_tmf410_SearchLayerHtml_NoFrame_Param
'*  機能概要    : 店舗検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idTenpo_tmf410_SearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:94%; height:auto; margin-left:3%; margin-right:3%;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">店舗検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%; text-align:left;">
		<form id="frmTenpo_tmf410_Search<% = xSecond %>" name="frmTenpo_tmf410_Search<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header" nowrap>店舗検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idTenpo_tmf410_Search<% = xSecond %>_selDispMaxCnt" class="selNum2">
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
					<input type="text" id="idTenpo_tmf410_Search<% = xSecond %>_txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" id="idTenpo_tmf410_Search<% = xSecond %>_txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					名称
				</td>
				<td class="common_search_cell_field">
					<table style="width:100%">
					<tr>
						<td>＊</td>
						<td><input type="text" id="idTenpo_tmf410_Search<% = xSecond %>_txtName"  maxlength="30" style="width:100%"></td>
						<td>＊</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idTenpo_tmf410_SearchArea<% = xSecond %>_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idTenpo_tmf410_SearchArea<% = xSecond %>_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idTenpo_tmf410_SearchArea<% = xSecond %>_btnClear" alt="クリア" title="クリア"  onclick="document.frmTenpo_tmf410_Search<% = xSecond %>.reset();"/>
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idTenpo_tmf410_SearchArea<% = xSecond %>_btnSearch2" alt="検索" title="検索"  onclick="if (cfValidateTenpo_tmf410_Search<% = xSecond %>()) {cfExecuteTenpo_tmf410_Search<% = xSecond %>(0, 0);}"/>
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>
