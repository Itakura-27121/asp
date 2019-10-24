<!-- TokuisakiSearch.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: TokuisakiSearch.asp
'*	機能概要		: 得意先検索レイヤー共通処理
'*	備考			: 
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asCreateTokuisakiSearchHtml()
'************************************************************************
'*	関数名			: Sub asCreateTokuisakiSearchHtml()
'*	機能概要		: 得意先検索画面のHTMLを作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xTitle
	xTitle = "得意先検索"
%>
<div id="idTokuisakiSearchArea" class="PopupWrapper common_search_background" style="width:500px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;"><% = xTitle %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;" alt="閉じる">
		<div style="clear:both;">
		</div>
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmTokuisakiListSearch" class="clearfix">
			<table class="TokuisakiSearchArea_SearchTable left" style="width:100%;">
			<tr class="conditionTokuisakiSearch">
				<td colspan="2" class="common_search_cell_header clearfix" style="height:30px">
					<div style="float:left;">得意先検索</div>
				</td>
			</tr>
			<tr class="conditionTokuisakiSearch">
				<td width="80px" class="common_search_cell_header">
					表示件数
				</td>
				<td width="*" class="common_search_cell_field">
					<select size="1" name="selDispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr class="conditionTokuisakiSearch">
				<td class="common_search_cell_header nodisp" id="tdTokuisakiSearchArea_RyohantenCdNothingOnly">
					量販店
					<img src="<% = G_CON_IMG_ICON_SEARCH_GLASS %>" class="img_button MultipleSelectSearchButton img_hidden" alt="検索">
				</td>
				<td class="common_search_cell_header RyohantenSecondSearchAreaOpener" id="tdTokuisakiSearchArea_RyohantenCdNormal">
					量販店
					<img src="<% = G_CON_IMG_ICON_SEARCH_GLASS %>" name="imgPopupRyohanten" class="img_button MultipleSelectSearchButton" alt="検索">
					<input type="hidden" class="ValueFieldId" value="txtTokuisakiSearchArea_RyohantenCd" />
					<input type="hidden" class="NameFieldId" value="idTokuisakiSearchArea_RyohantenName" />
				</td>
				<td class="common_search_cell_field">
					<table width="100%">
					<tr>
						<td class="cell_left">
							<input type="text" name="txtRyohantenCd" id="txtTokuisakiSearchArea_RyohantenCd" class="txtNum8" maxLength="4"
							 onblur="asjLoadRyohantenName('txtTokuisakiSearchArea_RyohantenCd', 'idTokuisakiSearchArea_RyohantenName')"
							 onkeypress="if (cfIsKeyPressEnter(event)) {asjLoadRyohantenName('txtTokuisakiSearchArea_RyohantenCd', 'idTokuisakiSearchArea_RyohantenName');}" />
							<span id="idTokuisakiSearchArea_RyohantenName"></span>
						</td>
						<td class="cell_right" width="100px" nowrap>
							<label for="chkTokuisakiSearchArea_NothingOnly">
								<input type="checkbox" name="chkNothingOnly" id="chkTokuisakiSearchArea_NothingOnly" value="1"
								onclick="afOnClickTokuisakiNothingOnly()" />設定無しのみ
							</label>
						</td>
					</tr>
					</table>
				</td>
			</tr>
			<tr class="conditionTokuisakiSearch">
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="8" class="txtNum8" value="">
					～
					<input type="text" name="txtCodeTo" maxlength="8" class="txtNum8" value="">
				</td>
			</tr>
			<tr class="conditionTokuisakiSearch">
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtName" maxlength="20" style="width:150px;">＊
				</td>
			</tr>
			<tr class="conditionTokuisakiSearch">
				<td class="common_search_cell_header">
					住所
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtAddress" maxlength="20" style="width:150px;">＊
				</td>
			</tr>
			<tr class="conditionTokuisakiSearch">
				<td class="common_search_cell_header">
					電話番号
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtTel" maxlength="15" class="txtTel" style="width:120px;">
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idTokuisakiSearchArea_MeisaiWrapper" style="width:100%;"></div>
	
	<%'コマンドボタン部%>
	<div id="idTokuisakiSearchArea_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" class="img_button btnTokuisakiSearch" onclick="afOnclick_TokuisakiClear();" alt="クリア">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" class="img_button btnTokuisakiSearch" onclick="afOnclick_TokuisakiSearch();" alt="検索">
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>
