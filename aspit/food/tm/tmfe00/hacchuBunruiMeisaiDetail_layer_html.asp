<!-- hacchuBunruiMeisaiDetail_layer_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_HacchuBunruiMeisaiDetail_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuBunruiMeisaiDetail_layer() 
'*  機能概要    : オーダーブック反映詳細レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前ページボタン表示スタイル
Dim xVisibleBtnNext		'次ページボタン表示スタイル
Dim xTrClass
Dim xTdClass
Dim xEnabled
Dim xShokuzaiCode
Dim xShokuzaiName
Dim xIdx
	' 現在ページ
	xPage = aplngHacchuBunruiMeisaiDetailLayer_RcdNumber/apintHacchuBunruiMeisaiDetailLayer_MaxCount + 1
	' 総ページ数
	xPageMax = (apintHacchuBunruiMeisaiDetailLayer_RcdCount + apintHacchuBunruiMeisaiDetailLayer_MaxCount - 1) \ apintHacchuBunruiMeisaiDetailLayer_MaxCount
	If apintHacchuBunruiMeisaiDetailLayer_DataResult = BUTTON_BACK Or apintHacchuBunruiMeisaiDetailLayer_DataResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apintHacchuBunruiMeisaiDetailLayer_DataResult = BUTTON_NEXT Or apintHacchuBunruiMeisaiDetailLayer_DataResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div style="height:auto; padding: 5px; width:800px">
	<table>
	<tr>
		<td>
			<div id="divDisplayJyokenLayer">
				<table>
				<tr>
					<td width="250px">
						<% = apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpo %>
					</td>
					<td width="300px">
						<% = apintHacchuBunruiMeisaiDetailLayer_HacchuBunrui %>
					</td>
				</tr>
				</table>
			</div>
		</td>
		<td rowspan="2" width="190px">
			<table class="right">
			<tr height="16px">
				<td>
					<table height="16px"><tr><td class="cell_field cell_field_gray" style="width: 50px; height: 16px;">&nbsp;</td></tr></table>
				</td>
				<td>
					：削除対象食材
				</td>
			</tr>
			<tr height="16px">
				<td>
					<table height="16px"><tr><td class="cell_field cell_field_orange" style="width: 50px; height: 16px;">&nbsp;</td></tr></table>
				</td>
				<td>
					：追加対象食材
				</td>
			</tr>
			<tr height="16px">
				<td>
					<table height="16px"><tr><td class="cell_field" style="width: 50px; height: 16px;">&nbsp;</td></tr></table>
				</td>
				<td>
					：反映対象外食材
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td>
			<table>
			<tr>
				<td width="90px">
					<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgHacchuBunruiMeisaiDetailLayer_SelectAll" class="img_button" alt="全選択"
					 onclick="$('.chkHacchuBunruiMeisaiDetailLayer_Flg').attr('checked','checked');asOnChangeCheckbox_HacchuBunruiMeisaiDetailLayer();" />
				</td>
				<td width="90px">
					<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgHacchuBunruiMeisaiDetailLayer_SelectAllCancel" class="img_button" alt="全選択解除"
					 onclick="$('.chkHacchuBunruiMeisaiDetailLayer_Flg').removeAttr('checked');asOnChangeCheckbox_HacchuBunruiMeisaiDetailLayer();" />
				</td>
				<td width="45px">
					<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgHacchuBunruiMeisaiDetailLayer_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
					 onclick="asPageMove_HacchuBunruiMeisaiDetailLayer(this);" />
				</td>
				<td width="45px">
					<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgHacchuBunruiMeisaiDetailLayer_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
					 onclick="asPageMove_HacchuBunruiMeisaiDetailLayer(this);" />
				</td>
				<td width="140px" class="cell_right">
					<select id="selHacchuBunruiMeisaiDetailLayer_Page" class="selNum4" onchange="asPageMove_HacchuBunruiMeisaiDetailLayer(this);">
					<%	For xIdx = 1 To xPageMax %>
						<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
					<%	Next %>
					</select>
					/<% = xPageMax %>ページ
				</td>
				<td width="60px" class="cell_left">
					（<% = apintHacchuBunruiMeisaiDetailLayer_RcdCount %>件）
				</td>
				<td width="45px">
					<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgHacchuBunruiMeisaiDetailLayer_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
					 onclick="asPageMove_HacchuBunruiMeisaiDetailLayer(this);" />
				</td>
				<td width="45px">
					<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgHacchuBunruiMeisaiDetailLayer_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
					 onclick="asPageMove_HacchuBunruiMeisaiDetailLayer(this);" />
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_ShoriId"			value="<% = apintHacchuBunruiMeisaiDetailLayer_ShoriId %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_Idx"				value="<% = apstrHacchuBunruiMeisaiDetailLayer_Idx %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_GyotaiCd"			value="<% = apintHacchuBunruiMeisaiDetailLayer_GyotaiCd %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_TenpoCd"			value="<% = apintHacchuBunruiMeisaiDetailLayer_TenpoCd %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd"	value="<% = apintHacchuBunruiMeisaiDetailLayer_HacchuBunruiCd %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_CreateDate"		value="<% = apstrHacchuBunruiMeisaiDetailLayer_CreateDate %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_MaxCount"			value="<% = apintHacchuBunruiMeisaiDetailLayer_MaxCount %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_RcdNumber"		value="<% = aplngHacchuBunruiMeisaiDetailLayer_RcdNumber %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_Page"				value="<% = xPage %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_PageMax"			value="<% = xPageMax %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_GyotaiTenpo"		value="<% = apintHacchuBunruiMeisaiDetailLayer_GyotaiTenpo %>" />
	<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_HacchuBunrui"		value="<% = apintHacchuBunruiMeisaiDetailLayer_HacchuBunrui %>" />
</div>
<div style="height:auto; padding: 5px; width:800px">
	<table class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="30px">
		<col width="80px">
		<col width="90px">
		<col width="300px">
		<col width="60px">
		<col width="150px">
	</colgroup>
	<tr>
		<td class="sub_cell_header cell_center" nowrap>選択</td>
		<td class="sub_cell_header cell_center" nowrap>作成支援結果</td>
		<td class="sub_cell_header cell_center" nowrap>食材コード</td>
		<td class="sub_cell_header cell_center" nowrap>食材名称【規格】</td>
		<td class="sub_cell_header cell_center" nowrap>優先順位</td>
		<td class="sub_cell_header cell_center" nowrap>仕入先名称</td>
	</tr>
	<% For xIdx = 0 To UBound(aparrHacchuBunruiMeisaiDetailLayer_ListTbl, 2)
		Select Case CInt(aparrHacchuBunruiMeisaiDetailLayer_ListTbl(0, xIdx))
		Case 1
			xTrClass = "trHacchuBunruiMeisaiDetail_Add"
			xTdClass = "cell_field cell_field_orange"
			xEnabled = True
		Case 2
			xTrClass = "trHacchuBunruiMeisaiDetail_Delete"
			xTdClass = "cell_field cell_field_gray"
			xEnabled = True
		Case Else
			xTrClass = "trHacchuBunruiMeisaiDetail"
			xTdClass = "cell_field"
			xEnabled = False
		End Select
		xShokuzaiCode = aparrHacchuBunruiMeisaiDetailLayer_ListTbl(2, xIdx)
		If CStr(aparrHacchuBunruiMeisaiDetailLayer_ListTbl(4, xIdx)) = "" Then
			xShokuzaiName = aparrHacchuBunruiMeisaiDetailLayer_ListTbl(3, xIdx)
		Else
			xShokuzaiName = aparrHacchuBunruiMeisaiDetailLayer_ListTbl(3, xIdx) & "【" & aparrHacchuBunruiMeisaiDetailLayer_ListTbl(4, xIdx) & "】"
		End If
	%>
	<tr class="<% = xTrClass %>">
		<td class="<% = xTdClass %> cell_center" nowrap>
			<% If xEnabled Then %>
			<input type="checkbox" id="chkHacchuBunruiMeisaiDetailLayer_Flg_<% = xIdx %>" class="chkHacchuBunruiMeisaiDetailLayer_Flg"
			 value="<% = xIdx %>"
			 onclick="asOnChangeCheckbox_HacchuBunruiMeisaiDetailLayer()"
			 <% = cfCompareToChecked(CInt(aparrHacchuBunruiMeisaiDetailLayer_ListTbl(7, xIdx)), 1) %>
			 />
			<% Else %>
			<input type="checkbox" value="0" disabled checked />
			<% End If %>
		</td>
		<td class="<% = xTdClass %> cell_center" nowrap>
			<% = aparrHacchuBunruiMeisaiDetailLayer_ListTbl(1, xIdx) %>
		</td>
		<td class="<% = xTdClass %> cell_left" nowrap>
			<% = xShokuzaiCode %>
			<input type="hidden" id="hidHacchuBunruiMeisaiDetailLayer_ShokunzaiCd_<% = xIdx %>" value="<% = xShokuzaiCode %>" />
		</td>
		<td class="<% = xTdClass %> cell_left" nowrap>
			<% = xShokuzaiName %>
		</td>
		<%
		Select Case CInt(aparrHacchuBunruiMeisaiDetailLayer_ListTbl(0, xIdx))
		Case 1
			%>
		<td class="<% = xTdClass %> cell_center" nowrap>
			<input type="text" id="txtHacchuBunruiMeisaiDetailLayer_Priority_<% = xIdx %>" class="txtNum4 txt_100per txtHacchuBunruiMeisaiDetailLayer_Priority" maxlength="4"
			 value="<% = cfIIf(CInt(aparrHacchuBunruiMeisaiDetailLayer_ListTbl(5, xIdx)) = 9999, "", aparrHacchuBunruiMeisaiDetailLayer_ListTbl(5, xIdx)) %>"
			 onchange="asChangeHacchuBunruiMeisaiDetailLayer_Item();" />
		</td>
			<%
		Case 2
			%>
		<td class="<% = xTdClass %> cell_center" nowrap>
		</td>
			<%
		Case Else
			%>
		<td class="<% = xTdClass %> cell_right" nowrap>
			<% = cfIIf(CInt(aparrHacchuBunruiMeisaiDetailLayer_ListTbl(5, xIdx)) = 9999, "", aparrHacchuBunruiMeisaiDetailLayer_ListTbl(5, xIdx)) %>
		</td>
			<%
		End Select
		%>
		<td class="<% = xTdClass %> cell_left" nowrap>
			<% = aparrHacchuBunruiMeisaiDetailLayer_ListTbl(6, xIdx) %>
		</td>
	</tr>
	<% Next %>
	</table>
</div>
<div style="height:auto; padding: 5px; width:800px">
	<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" class="img_right img_button" alt="保存" onclick="asSave_HacchuBunruiMeisaiDetailLayer()" />
</div>
<%
End Sub
%>
