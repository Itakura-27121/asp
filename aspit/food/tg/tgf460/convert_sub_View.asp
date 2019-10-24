<!-- convert_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_sub_View.asp
'*	機能概要		: 在庫データダウンロード：在庫データ変換表設定画面HTML
'*	備考			: 
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************

Sub asCreateConvertSubHtml()
'************************************************************************
'*	関数名			: Sub asCreateConvertSubHtml
'*	機能概要		: 在庫データ変換表設定の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xSelectCountSub
Dim xIdx
%>
<form name="frmConvertSub">
	<div id="div_convert_sub_title" class="common_search_div_title">
		<div class="divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">在庫データ変換表設定（明細）</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<div class="clearfix" >
		<div class="left" style="width: 420px;">
			<div id="div_convert_sub_main">
				<table width="400px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-left:12px; margin-right: 20px;">
				<tr>
					<td class="cell_header" width="80px">変換区分</td>
					<td class="cell_field"><% = apConvertKbnName %></td>
				</tr>
				</table>
				
				<table width="400px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-left:12px; margin-right: 20px;">
				<colgroup>
					<col width="220px" />
					<col />
					<col width="30px" />
				</colgroup>
				<tbody id="tbodyConvertSub">
				<tr>
					<td class="cell_header cell_center" nowrap>ASPITコード</td>
					<td class="cell_header cell_center" nowrap>出力コード・名称</td>
					<td class="cell_header cell_center">削除</td>
				</tr>
<%
	If apConvertSubDataCnt > 0 Then
		For xIdx = 0 To UBound(apConvertSubDataTbl, 2)
%>
				<tr>
					<td class="cell_field" nowrap>
						<input type="hidden" id="hidConverSubAspitCode_<% = xIdx %>" value="<% = apConvertSubDataTbl(0, xIdx) %>" />
						<label id="txtConverSubAspitCode_<% = xIdx %>"><% = apConvertSubDataTbl(0, xIdx) %></label>
					</td>
					<td class="cell_field" nowrap>
						<input type="text" id="txtConverSubKaikeiCode_<% = xIdx %>" class="txt_100per" maxlength="30"
						 value="<% = apConvertSubDataTbl(1, xIdx) %>" />
					</td>
					<td class="cell_field cell_center" nowrap>
						<input type="checkbox" id="chkConverSubDelete_<% = xIdx %>" value="1" class="txt_left" />
					</td>
				</tr>
<%
		Next
		xSelectCountSub = UBound(apConvertSubDataTbl, 2) + 1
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
				<td class="cell_field" nowrap>
					<input type="text" class="txt_100per txtConverSubAspitCode" value="" maxlength="30" />
				</td>
				<td class="cell_field" nowrap>
					<input type="text" class="txt_100per txtConverSubKaikeiCode" value="" maxlength="30" />
				</td>
				<td class="cell_field">&nbsp;</td>
			</tr>
			</tbody>
			</table>
			<%'ボタン%>
			<div id="div_convert_sub_button" style="width: 200px; margin-top:10px;">
				<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" alt="行追加" class="img_button img_right" onclick="asjAddRowSub();" />
			</div>
			<div id="div_convert_sub_button2" style="width: 95%; margin-top:40px;">
				<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" id="imgConvertSubSave" alt="保存" class="img_button img_right" onclick="asjSaveSub();" />
			</div>
		</div>
		<div class="left">
			<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 10px; margin-right: 20px;">
			<tr>
				<td class="cell_header" nowrap>フォーマット形式補足</td>
			</tr>
			<tr>
				<td class="cell_field" nowrap>
					●出庫半製品区分<br />
					　0：食材　1：半製品<br />
					●廃棄入力区分<br />
					　0：食材廃棄　1：半製品廃棄　2：ﾒﾆｭｰ廃棄<br />
					●振替入力区分<br />
					　0：食材振替　1：半製品振替　2：ﾒﾆｭｰ振替<br />
					●出庫食材半製品区分<br />
					　0：食材　1：半製品<br />
					●食材半製品区分<br />
					　0：食材　1：半製品<br />
					　
				</td>
			</tr>
			</table>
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
'*	関数名			: Sub asMake_MessageHtmlSub
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage：メッセージ文字列
'*					: ByVal vResultCount：件数
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xSelectCountSub
Dim xIdx
%>
<form name="frmConvertSub">
	<div id="div_convert_sub_title" class="common_search_div_title">
		<div class="divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">在庫データ変換表設定</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<input type="hidden" id="hidResultCount" value="<% = vResultCount %>" />
	<div style="margin-top: 150px;">
<%
	Call asMake_MessageHtml_Height(vMessage, "70%")
%>
	</div>
</form>
<%
End Sub

%>
