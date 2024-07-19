<!-- EigyoshoSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : EigyoshoSearch.asp
'*  機能概要        : 営業所検索レイヤー(仕入先ログイン用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.10.24 新規作成 by 吉村
'*                  : Rev 24.7.17 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************

Sub csCreateEigyoshoSearchLayerHtml_Shiiresaki(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateEigyoshoSearchLayerHtml_Shiiresaki
'*  機能概要    : 営業所検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 13.10.24 新規作成 by 吉村
'*              : Rev 24.7.17 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Dim xSecond
Dim xWidth
	xSecond = cfIIf(vblnIsSecond, "Second", "")

    xWidth = "width:400px;"
    If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE Then
        xWidth = ""
    End If
%>
<div id="idEigyoshoSearchArea<% = xSecond %>_Shiiresaki" class="PopupWrapper<% = xSecond %> common_search_background" style="<% = xWidth %> height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">営業所検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmEigyoshoSearch<% = xSecond %>_Shiiresaki" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">営業所検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idEigyoshoSearch<% = xSecond %>_Shiiresaki_selDispMaxCnt" class="selNum2">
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
					<input type="text" id="idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeFrom" maxlength="3" class="txtNum3">
					～
					<input type="text" id="idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtCodeTo" maxlength="3" class="txtNum3">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idEigyoshoSearch<% = xSecond %>_Shiiresaki_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idEigyoshoSearchArea<% = xSecond %>_Shiiresaki_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub


Sub csCreateEigyoshoSearchLayerHtml_NoFrame_Shiiresaki(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateEigyoshoSearchLayerHtml_NoFrame_Shiiresaki
'*  機能概要    : 営業所検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'************************************************************************
	Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(vblnIsSecond)
End Sub
%>
