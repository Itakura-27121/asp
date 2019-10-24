<!-- Rev 12.5.25 MenuSearch.asp -->

<%
'************************************************************************
'*  モジュール名	: MenuSearch.asp
'*  機能概要		: メニュー検索レイヤー共通処理
'*  備考			: 
'*  更新履歴		: Rev 12.5.25 新規作成 by 佐藤
'************************************************************************
%>

<%
Sub asCreateMenuSearchHtml()
'************************************************************************
'*  関数名		: Sub asCreateMenuSearchHtml()
'*  機能概要	: メニュー検索画面のHTMLを作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.5.25 新規作成 by 佐藤
'************************************************************************
%>
<div id="idMenuSearchArea" class="PopupWrapper common_search_background" style="width:450px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">メニュー追加</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	<br>
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmMenuListSearch">
			<table class="TenpoSearchArea_SearchTable_C" style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">メニュー検索</td>
			</tr>
			<tr>
				<td width="100px" class="common_search_cell_header">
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
				<td width="100px" class="common_search_cell_header">
					メニュー部門名
				</td>
				<td class="common_search_cell_field">
					<select name="selMenuBumonList" id="idMenuBumonSelector" class="sel_100per">
					</select>
					<input type="hidden" id="idSelect_MenuBumon_InitValue" value="0">
					<input type="hidden" id="idSelect_MenuBumon_FlagNoSelect" value="1">
				</td>
			</tr>
			<tr>
				<td width="100px" class="common_search_cell_header">
					メニューCD
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="14" class="txtNum14">
					～
					<input type="text" name="txtCodeTo" maxlength="14" class="txtNum14">
				</td>
			</tr>
			<tr>
				<td width="100px" class="common_search_cell_header">
					メニュー名
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtName" style="width:90%;">＊
				</td>
			</tr>
			</table>
			<div style="clear:both;">
			</div>
		</form>
		
		<%'Ajax待ち画像%>
		<div id="idAjaxWaitGif_Menu" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="idMenuSearchArea_MeisaiWrapper" style="width:100%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idMenuSearchArea_CommandWrapper_C" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="33%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" onclick="afInitializeMenuSearchArea();$('#idBtnMenuHanei').hide();">
			</td>
			<td width="34%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_HANEI%>" id="idBtnMenuHanei" class="img_button img_nodisp" onclick="afOnclickMenuHaneiBtn();">
			</td>
			<td width="33%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" onclick="if(afMenuSelectInputCheck() == true){afExecuteMenuSearch(0, 0);}">
			</td>
		</tr>
		</table>
	</div>
	
</div>
<%
End Sub
%>

