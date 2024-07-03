<!-- Rev 11.6.20 TenpoPortalSearch.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoPortalSearch.asp
'*  機能概要		: 店舗検索レイヤー共通処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'*  				: Rev 24.7.2  V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
%>

<%
Sub csCreateTenpoPortalSearchHtml()
'************************************************************************
'*  関数名		: Sub csCreateTenpoPortalSearchHtml()
'*  機能概要	: ポータル向け店舗検索画面のHTMLを作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>
<div id="idTenpoPortalSearchArea" class="PopupWrapper common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">店舗選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
		
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmTenpoPortalListSearch">
			<table class="TenpoSearchArea_SearchTable" style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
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
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" name="txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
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
		<div id="idAjaxWaitGif" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="idTenpoPortalSearchArea_MeisaiWrapper" style="width:100%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idTenpoPortalSearchArea_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" onclick="document.frmTenpoPortalListSearch.reset();">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" onclick="if(cfTenpoPortalSearchInputCheck() == true){cfExecuteTenpoPortalSearch(0, 0);}">
			</td>
		</tr>
		</table>
	</div>
	
</div>
<%
End Sub
%>


<%
Sub csCreateTenpoPortalSearchHtml_NoFrame()
'************************************************************************
'*  関数名		: Sub csCreateTenpoPortalSearchHtml_NoFrame()
'*  機能概要	: ポータル向け店舗検索画面のHTMLを作成(フレーム無し)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>
<div id="idTenpoPortalSearchArea" class="PopupWrapper common_search_background">
	
	<%'タイトル部%>
	<div class="common_search_div_title" style="width:94%; margin-left:3%; margin-right:3%;">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">店舗選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%;">
		<form name="frmTenpoPortalListSearch">
			<table class="TenpoSearchArea_SearchTable" style="width:100%;">
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td width="60px" class="common_search_cell_header">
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
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
				<%'テキストボックスに値を入力するとテキストボックスが上にずれる現象が起きたので本来不要なテーブルタグを記載%>
					<table style="width:40%">
						<tr>
							<td style="width:36px"><input type="text" name="txtCodeFrom" maxlength="4" class="txtNum4"></td>
							<td style="text-align:center;">～</td>
							<td style="width:36px"><input type="text" name="txtCodeTo" maxlength="4" class="txtNum4"></td>
						</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					<table style="width:100%">
					<tr>
						<td>＊</td>
						<td><input type="text" name="txtName" class="txt_100per"></td>
						<td>＊</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</form>
				
		<%'Ajax待ち画像%>
		<table id="idAjaxWaitGif" style="position:absolute; top:90px; left:0px; width:100%; display:none;">
		<tr>
			<td class="cell_center">
				<table align="center" class="tbl_radius" style="background-color:white;">
				<tr>
					<td><img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>"></td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	
	<%'明細部%>
	<div id="idTenpoPortalSearchArea_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%;">
	</div>
	
	<%'コマンドボタン部%>
	<div id="idTenpoPortalSearchArea_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" onclick="document.frmTenpoPortalListSearch.reset();">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" onclick="if(cfTenpoPortalSearchInputCheck() == true){cfExecuteTenpoPortalSearch(0, 0);}">
			</td>
		</tr>
		</table>
	</div>
	
</table>
<%
End Sub
%>