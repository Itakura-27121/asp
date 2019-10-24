<!-- KigyoSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoSearch.asp
'*  機能概要        : 企業検索レイヤー(仕入先ログイン用)
'*  備考            : common_t\selectbox_shiiresakiを参考に変更
'*  更新履歴        : Rev 13.12.24 新規作成 by 森川  
'*  			    : Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************

Sub csCreateKigyoSearchLayerHtml_Shiiresaki_TMF490(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateKigyoSearchLayerHtml_Shiiresaki_TMF490
'*  機能概要    : 企業検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 13.12.24 新規作成 by 森川  
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idKigyoSearchArea<% = xSecond %>_Shiiresaki" class="PopupWrapper<% = xSecond %> common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">企業検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmKigyoSearch<% = xSecond %>_Shiiresaki" class="clearfix">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">企業検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" style="width:80px;">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idKigyoSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt" class="selNum2">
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
					<input type="text" id="idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom" maxlength="8" class="txtNum8">
					～
					<input type="text" id="idKigyoSearch<% = xSecond %>_Shiiresaki_txtCodeTo" maxlength="8" class="txtNum8">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idKigyoSearch<% = xSecond %>_Shiiresaki_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnClear" alt="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idKigyoSearchArea<% = xSecond %>_Shiiresaki_btnSearch" alt="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub


Sub csCreateKigyoSearchLayerHtml_NoFrame_Shiiresaki_TMF490(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateKigyoSearchLayerHtml_NoFrame_Shiiresaki_TMF490
'*  機能概要    : 企業検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'************************************************************************
	Call csCreateKigyoSearchLayerHtml_Shiiresaki_TMF490(vblnIsSecond)
End Sub
%>
