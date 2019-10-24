<!-- Rev 12.5.25 TenpoSearch.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoSearch.asp
'*  機能概要		: 店舗追加レイヤー共通処理
'*  備考			: 
'*  更新履歴		: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
%>

<%
Sub asCreateTenpoSearchHtml()
'************************************************************************
'*  関数名		: Sub asCreateTenpoSearchHtml()
'*  機能概要	: 店舗検索画面のHTMLを作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
%>
<div id="idTenpoSearchArea_C" class="PopupWrapper common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">店舗追加</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	<br>
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmTenpoListSearch_C">
			<table class="TenpoSearchArea_SearchTable_C" style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td width="80px" class="common_search_cell_header">
					表示件数
				</td>
				<td width="*" class="common_search_cell_field">
					<select size="1" id="idSelDispNum" name="selDispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td width="80px" class="common_search_cell_header">
					業態名
				</td>
				<td class="common_search_cell_field">
					<select name="selGyotaiList" id="idGyotaiSelector" class="sel_100per">
					</select>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					店舗CD
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" name="txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					店舗名
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtName" style="width:200px;">＊
				</td>
			</tr>
			</table>
			<div style="clear:both;">
			</div>
		</form>
		
		<%'Ajax待ち画像%>
		<div id="idAjaxWaitGif_C" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="idTenpoSearchArea_MeisaiWrapper_C" style="width:100%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idTenpoSearchArea_CommandWrapper_C" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="33%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" onclick="afInitializeTenpoSearchArea();$('#idBtnTenpoHanei').hide();">
			</td>
			<td width="34%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_HANEI%>" id="idBtnTenpoHanei" class="img_button img_nodisp" onclick="afOnclickTenpoHaneiBtn();">
			</td>
			<td width="33%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" onclick="if(afFcTenpoSelectInputCheck() == true){afExecuteTenpoSearch(0, 0);}">
			</td>
		</tr>
		</table>
	</div>
	
</div>
<%
End Sub
%>

