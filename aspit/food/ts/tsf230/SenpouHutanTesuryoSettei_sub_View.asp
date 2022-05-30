<!-- SenpouHutanTesuryoSettei_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: SenpouHutanTesuryoSettei_sub_View.asp
'*	機能概要		: 会計連携ダウンロード：先方負担手数料設定画面HTML
'*	備考			: 
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************

Sub asCreateSenpouHutanTesuryoSetteiSubHtml()
'************************************************************************
'*	関数名			: Sub asCreateSenpouHutanTesuryoSetteiSubHtml
'*	機能概要		: 先方負担手数料設定の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*                  : Rev 19.9.5   No.18_015 軽減税率対応(s-57) 区分値説明を追加 by 岩武
'************************************************************************
Dim xSelectCountSub
Dim xIdx
%>
<form name="frmSenpouHutanTesuryoSetteiSub">
	<div id="div_SenpouHutanTesuryoSettei_sub_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">先方負担手数料設定（明細）</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<div class="clearfix">
		<div class="left" style="width: 520px;">
			<div id="div_SenpouHutanTesuryoSettei_sub_main">
				<table width="500px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-left:12px; margin-right: 20px;">
				<tr>
					<td class="sub_cell_header" width="80px">変換区分</td>
					<td class="sub_cell_field cell_left"><% = apSenpouHutanTesuryoSetteiKbnName %></td>
				</tr>
				</table>
				
				<table width="500px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-left:12px; margin-right: 20px;">
				<tbody id="tbodySenpouHutanTesuryoSetteiSub">
				<tr>
					<td width="220px" class="sub_cell_header cell_center" nowrap>ASPITコード</td>
					<td width="200px" class="sub_cell_header cell_center" nowrap>会計側コード・名称</td>
					<td width="80px" class="sub_cell_header cell_center">削除</td>
				</tr>
<%
	If apSenpouHutanTesuryoSetteiSubDataCnt > 0 Then
		For xIdx = 0 To UBound(apSenpouHutanTesuryoSetteiSubDataTbl, 2)
%>
				<tr>
					<td class="sub_cell_field cell_left" nowrap>
						<input type="hidden" id="hidConverSubAspitCode_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiSubDataTbl(0, xIdx) %>" />
						<label id="txtConverSubAspitCode_<% = xIdx %>"><% = apSenpouHutanTesuryoSetteiSubDataTbl(0, xIdx) %></label>
					</td>
					<td class="sub_cell_field" nowrap>
						<input type="text" id="txtConverSubKaikeiCode_<% = xIdx %>" class="txt_100per" maxlength="30"
						 value="<% = apSenpouHutanTesuryoSetteiSubDataTbl(1, xIdx) %>" />
					</td>
					<td class="sub_cell_field cell_center" nowrap>
						<input type="checkbox" id="chkConverSubDelete_<% = xIdx %>" value="1" class="txt_left" />
					</td>
				</tr>
<%
		Next
		xSelectCountSub = UBound(apSenpouHutanTesuryoSetteiSubDataTbl, 2) + 1
	Else
		xSelectCountSub = 0
	End If
%>
				</tbody>
				</table>
			</div>
			<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBaseSub" style="display: none;">
			<tbody id="tbodyAddBaseSub">
			<tr>
				<td class="sub_cell_field" nowrap>
					<input type="text" class="txt_100per txtConverSubAspitCode" value="" maxlength="30" />
				</td>
				<td class="sub_cell_field" nowrap>
					<input type="text" class="txt_100per txtConverSubKaikeiCode" value="" maxlength="30" />
				</td>
				<td class="sub_cell_field">&nbsp;</td>
			</tr>
			</tbody>
			</table>
			<%'ボタン%>
			<div id="div_SenpouHutanTesuryoSettei_sub_button" style="width: 300px; margin-top:10px;">
				<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" alt="行追加" class="img_button img_right" onclick="asjAddRowSub();" />
			</div>
			<div id="div_SenpouHutanTesuryoSettei_sub_button2" class="right" style="width: 500px; margin-top:10px;">
				<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" id="imgSenpouHutanTesuryoSetteiSubSave" alt="保存" class="img_right img_button" onclick="asjSaveSub();" />
			</div>
		</div>
		<div class="left">
			<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-right: 20px;">
			<tr>
				<td class="sub_cell_header" nowrap>ASPITｺｰﾄﾞ補足</td>
			</tr>
			<tr>
				<td class="sub_cell_field cell_left" nowrap>
					●支払区分(仕入)<br />
					　0:買掛 1:現金<br />
					●支払方法<br />
					　0:振込 1:現金 2:小切手 3:手形 4:相殺 5:値引 6:手数料<br />
					●入金方法<br />
					　0:入金金額 1:振込手数料 2:調整金額<br />
					●消費税率区分<br />
					　0:軽減税率 1:標準税率
				</td>
			</tr>
			</tbody>
			</table>
		</div>
	</div>
	<input type="hidden" id="hidSenpouHutanTesuryoSetteiKbn" value="<% = apSenpouHutanTesuryoSetteiKbn %>" />
	<input type="hidden" id="hidSenpouHutanTesuryoSetteiKbnName" value="<% = apSenpouHutanTesuryoSetteiKbnName %>" />
	<input type="hidden" id="hidRowIndex" value="<% = apRowIndex %>" />
	<input type="hidden" id="hidAddFlg" value="<% = apAddFlg %>" />
	<input type="hidden" id="hidSelectCountSub" value="<% = xSelectCountSub %>" />
	<input type="hidden" id="hidAddCountSub" value="0" />
	<% '待ち画像 %>
	<%	Call csCommonAjaxWaitHtml() %>
</form>
<%
End Sub

Sub asMake_MessageHtmlSub(ByVal vMessage, ByVal vResultCount)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtmlSub
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage：メッセージ文字列
'*					: ByVal vResultCount：件数
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xSelectCountSub
Dim xIdx
%>
<form name="frmSenpouHutanTesuryoSetteiSub">
	<div id="div_SenpouHutanTesuryoSettei_sub_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">先方負担手数料設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<input type="hidden" id="hidResultCount" value="<% = vResultCount %>" />
<%
	Call asMake_MessageHtml(vMessage)
%>
</form>
<%
End Sub

%>
