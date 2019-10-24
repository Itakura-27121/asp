<!-- RyohantenSearch.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: RyohantenSearch.asp
'*	機能概要		: 量販店検索レイヤー共通処理
'*	備考			: 
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asCreateRyohantenSearchHtml()
'************************************************************************
'*	関数名			: Sub asCreateRyohantenSearchHtml()
'*	機能概要		: 量販店検索画面のHTMLを作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xTitle
	xTitle = "量販店検索"
%>
<div id="idRyohantenSearchArea" class="PopupWrapperSecond common_search_background" style="width:365px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;"><% = xTitle %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloserSecond" style="float:right;" alt="閉じる">
		<div style="clear:both;">
		</div>
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmRyohantenListSearch" class="clearfix">
			<table class="RyohantenSearchArea_SearchTable left" style="width:100%;">
			<tr class="conditionRyohantenSearch">
				<td colspan="2" class="common_search_cell_header clearfix" style="height:30px">
					<div style="float:left;">量販店検索</div>
				</td>
			</tr>
			<tr class="conditionRyohantenSearch">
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
			<tr class="conditionRyohantenSearch">
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="4" class="txtNum4" value="">
					～
					<input type="text" name="txtCodeTo" maxlength="4" class="txtNum4" value="">
				</td>
			</tr>
			<tr class="conditionRyohantenSearch">
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtName" maxlength="20" style="width:150px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idRyohantenSearchArea_MeisaiWrapper" style="width:100%;"></div>
	
	<%'コマンドボタン部%>
	<div id="idRyohantenSearchArea_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" class="img_button btnRyohantenSearch" onclick="afOnclick_RyohantenClear();" alt="クリア">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" class="img_button btnRyohantenSearch" onclick="afOnclick_RyohantenSearch();" alt="検索">
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>
