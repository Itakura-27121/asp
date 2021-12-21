<!-- convert_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : convert_sub_View.asp
'*  機能概要    : 仕入データアップロード変換表設定画面HTML
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

Sub asCreateConvertSubHtml()
'************************************************************************
'*	関数名			: Sub asCreateConvertSubHtml
'*	機能概要		: 仕入データアップロード変換表設定の処理画面作成
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xSelectCountSub
Dim xIdx
%>
<form name="frmConvertSub">
	<div id="div_convert_sub_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">仕入データアップロード変換表設定（明細）</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<div class="clearfix">
		<div class="left" style="width: 760px;">
			<div class="right" style="margin-top:39px;">
				<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-right: 20px;">
				<tr>
					<td class="cell_header" nowrap>ASPITコード補足</td>
				</tr>
				<tr>
					<td class="cell_field cell_left" nowrap>
						●伝票区分<br />
					　		0：仕入　1：返品　2：消費税調整<br />
						●支払区分<br />
					　		0：買掛　1：現金<br />
					</td>
				</tr>
				</table>
			</div>
			<div id="div_convert_sub_main">
				<table width="500px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-left:12px; margin-right: 20px;">
				<tr>
					<td class="sub_cell_header" width="80px">変換区分</td>
					<td class="sub_cell_field cell_left"><% cwStr(apConvertKbnName) %></td>
				</tr>
				</table>
				
				<table width="500px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-left:12px; margin-right: 20px;">
				<colgroup>
					<col width="220px" />
					<col />
					<col width="50px" />
				</colgroup>
				<tbody id="tbodyConvertSub">
				<tr>
					<td class="sub_cell_header cell_center" nowrap>入力コード・名称</td>
					<td class="sub_cell_header cell_center" nowrap>ASPITコード</td>
                    <% If apConvertKbn <> "99999" Then %>
					<td class="sub_cell_header cell_center">削除</td>
                    <% End If %>
				</tr>
<%
	If apFormatDBResult.RecordCnt > 0 Then
		For xIdx = 0 To apFormatDBResult.RecordCnt - 1
%>
				<tr>
					<td class="sub_cell_field cell_left" nowrap>
						<input type="hidden" id="hidConvertSubInputCode_<% cwStr(xIdx) %>" value="<% cwStr(apFormatDBResult.RecordTbl(0, xIdx)) %>" />
						<label id="txtConvertSubInputCode_<% cwStr(xIdx) %>"><% cwStr(apFormatDBResult.RecordTbl(0, xIdx)) %></label>
					</td>
					<td class="sub_cell_field cell_left" nowrap>
                        <% If apConvertKbn = "99999" Then %>
                        <span id="txtConvertSubAspitCode_<% cwStr(xIdx) %>"><% cwStr(apFormatDBResult.RecordTbl(1, xIdx)) %></span>
                        <% Else %>
						<input type="text" id="txtConvertSubAspitCode_<% cwStr(xIdx) %>" class="txt_100per" maxlength="30"
						 value="<% cwStr(apFormatDBResult.RecordTbl(1, xIdx)) %>" />
                        <% End If %>
					</td>
                    <% If apConvertKbn <> "99999" Then %>
					<td class="sub_cell_field cell_center" nowrap>
						<input type="checkbox" id="chkConvertSubDelete_<% cwStr(xIdx) %>" value="1" class="txt_left" />
					</td>
                    <% End If %>
				</tr>
<%
		Next
		xSelectCountSub = apFormatDBResult.RecordCnt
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
					<input type="text" class="txt_100per txtConvertSubInputCode" value="" maxlength="30" />
				</td>
				<td class="sub_cell_field" nowrap>
					<input type="text" class="txt_100per txtConvertSubAspitCode" value="" maxlength="30" />
				</td>
				<td class="sub_cell_field">&nbsp;</td>
			</tr>
			</tbody>
			</table>

			<%'ボタン%>
            <% If apConvertKbn <> "99999" Then %>
			<div id="div_convert_sub_button" style="width: 350px; margin-top:10px;">
				<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" alt="行追加" class="img_button img_right" onclick="asAddRowSub();" />
			</div>
			<div id="div_convert_sub_button2" style="width: 500px; margin-top:40px;">
				<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" id="imgConvertSubSave" alt="保存" class="img_right img_button" onclick="asSaveSub();" />
			</div>
            <% End If %>

		</div>

	</div>
	<input type="hidden" id="hidConvertKbn" value="<% = apConvertKbn %>" />
	<input type="hidden" id="hidConvertKbnName" value="<% = apConvertKbnName %>" />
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
'*  関数名      : Sub asMake_MessageHtmlSub
'*  機能概要    : メッセージ画面のHTML作成
'*  引数        : ByVal vMessage：メッセージ文字列
'*              : ByVal vResultCount：件数
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xSelectCountSub
Dim xIdx
%>
<form name="frmConvertSub">
	<div id="div_convert_sub_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">仕入データアップロード変換表設定（明細）</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<input type="hidden" id="hidResultCount" value="<% = vResultCount %>" />
	<div style="height: 100%; display: flex; justify-content: center; align-items: center;">
	    <span class="forMessage"><% = vMessage %></span>
	</div>
</form>
<%
End Sub

%>
