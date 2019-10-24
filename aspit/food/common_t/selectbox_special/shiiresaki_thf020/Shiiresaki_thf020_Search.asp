<!-- Shiiresaki_thf020_Search.asp -->

<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf020_Search.asp
'*  機能概要        : 仕入先検索レイヤー共通処理
'*  備考            : 
'*  更新履歴        : Rev 13.12.26 新規作成 by 田坂
'************************************************************************

Sub csCreateShiiresaki_thf020_SearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresaki_thf020_SearchLayerHtml_Param
'*  機能概要    : 仕入先検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 13.12.26 新規作成 by 田坂
'************************************************************************
Dim xSecond
Dim xAllWidth
Dim xColWidth
	xSecond = cfIIf(vblnIsSecond, "Second", "")
	
 	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xAllWidth = "400px"
		xColWidth = "80px"
	else
		xAllWidth = "90%"
		xColWidth = "66px"
	End if
	
%>
<div id="idShiiresaki_thf020_SearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:<%=xAllWidth%>; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">仕入先選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmShiiresaki_thf020_Search<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="<%=xColWidth%>">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">仕入先検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idShiiresaki_thf020_Search<% = xSecond %>_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr id="idShiiresaki_thf020_SearchArea<% = xSecond %>_trDataType">
				<td class="common_search_cell_header">
					表示対象
				</td>
				<td class="common_search_cell_field">
					<input type="radio" name="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType"
						id="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						value="<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						/>
					<label for="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI%>">
                        仕入先
					</label>
					<input type="radio" name="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType"
						id="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU%>"
						value="<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU%>"
						/>
					<label for="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU%>">
                        配送店舗
					</label>
					<input type="radio" name="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType"
						id="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL%>"
						value="<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL%>"
						checked />
					<label for="rdoShiiresaki_thf020_Search<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL%>">
                        全て
					</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idShiiresaki_thf020_Search<% = xSecond %>_txtCodeFrom" maxlength="8" class="txtNum8">
					～
					<input type="text" id="idShiiresaki_thf020_Search<% = xSecond %>_txtCodeTo" maxlength="8" class="txtNum8">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idShiiresaki_thf020_Search<% = xSecond %>_txtName" maxlength="30" style="width:200px;">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idShiiresaki_thf020_SearchArea<% = xSecond %>_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idShiiresaki_thf020_SearchArea<% = xSecond %>_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idShiiresaki_thf020_SearchArea<% = xSecond %>_btnClear" alt="クリア" title="クリア"  style="cursor:pointer;"/>
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idShiiresaki_thf020_SearchArea<% = xSecond %>_btnSearch" alt="検索" title="検索"  style="cursor:pointer;"/>
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub


Sub csCreateShiiresaki_thf020_SearchLayerHtml_NoFrame_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresaki_thf020_SearchLayerHtml_NoFrame_Param
'*  機能概要    : 仕入先検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'************************************************************************
	Call csCreateShiiresaki_thf020_SearchLayerHtml_Param(vblnIsSecond)
End Sub
%>
