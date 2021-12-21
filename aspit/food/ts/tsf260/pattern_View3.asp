<!-- pattern_View3.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_View3.asp
'*  機能概要    : 入荷予定・実績ダウンロード：入荷予定・実績パターン設定HTML(詳細設定画面)
'*  備考        : 
'*  更新履歴    : Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

Sub asCreatePatternHtml_3()
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml_3
'*  機能概要    : 入荷予定・実績パターン設定(詳細設定画面)の処理画面作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xDLPatternName		'[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xDetailColCd		'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColFixType	'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailColFixValue	'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatTarget	'[WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ対象]
Dim xIdx
Dim xIdx2
	xDLPatternName		 = Request("txtDLPatternName")
	xOutputType			 = Request("rdoOutputType")
	xOutputHeader		 = Request("chkOutputHeader")
	xDLTarget			 = Request("rdoDLTarget")
	xDLFileName			 = Request("txtDLFileName")
	xViewName			 = Request("hidViewName")
	
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
	<div class="div_sub_title clearfix">
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP1_OFF %>" alt="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_OFF %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_ON %>" alt="ステップ３：詳細設定" />
		</div>
	</div>
	<div class="clearfix" style="width: 850px; margin-bottom: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" onclick="asjBackToChoice();" />
	</div>
	<div id="divPatternInfo" class="clearfix" style="width: 850px">
		<input type="hidden" name="hidViewName" value="<% = xViewName %>">
		<table id="tblPatternInfo" class="tbl_radius tbl_shadow tbl_border left">
		<colgroup>
			<col width="80px" />
			<col width="130px" />
			<col width="95px" />
			<col width="90px" />
			<col width="300px" />
		</colgroup>
		<tr>
			<td class="cell_header" rowspan="2">出力形式</td>
			<td class="cell_field" rowspan="2">
				<label><input type="radio" name="rdoOutputType" value="1" <% = cfCompareToChecked(xOutputType, 1) %> />CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="2" <% = cfCompareToChecked(xOutputType, 2) %> />固定長CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="3" <% = cfCompareToChecked(xOutputType, 3) %> />固定長</label>
			</td>
			<td class="cell_field" rowspan="2">
				<label><input type="checkbox" name="chkOutputHeader" value="1" <% = cfCompareToChecked(xOutputHeader, 1) %> />ヘッダ出力</label>
			</td>
			<td class="cell_header">ＤＬパターン名</td>
			<td class="cell_field">
				<input type="text" name="txtDLPatternName" id="txtDLPatternName" class="txt_100per" maxlength="30" value="<% = xDLPatternName %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header">ＤＬファイル名</td>
			<td class="cell_field">
				<input type="text" name="txtDLFileName" id="txtDLFileName" class="txt_100per" maxlength="30" value="<% = xDLFileName %>" />
			</td>
		</tr>
<%	If apstrLogonComType = CON_SV Then %>
		<input type="hidden" name="rdoDLTarget" value="2">
<%	Else %>
		<tr>
			<td class="cell_header">対象ユーザ</td>
			<td class="cell_field" colspan="4">
				<%	If apstrLogonComType = CON_HONBU Then %>
				<label><input type="radio" name="rdoDLTarget" value="0" <% = cfCompareToChecked(xDLTarget, 0) %> />全店舗</label>
				<%
					Else
						If xDLTarget = 0 Then
							xDLTarget = 1
						End If
					End If %>
				<label><input type="radio" name="rdoDLTarget" value="1" <% = cfCompareToChecked(xDLTarget, 1) %> />ログイン店舗のみ</label>
				<label><input type="radio" name="rdoDLTarget" value="2" <% = cfCompareToChecked(xDLTarget, 2) %> />ログインユーザのみ</label>
			</td>
		</tr>
<%	End If %>
		</table>
	</div>
	<div id="divMeisaiBlock">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<colgroup>
			<col width="50px" />
			<col width="170px" />
			<col width="150px" />
			<col width="65px" />
			<col width="65px" />
			<col width="60px" />
			<col width="110px" />
			<col width="160px" />
			<col width="100px" />
			<col width="26px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center">項目順</td>
			<td class="cell_header cell_center">ヘッダ項目名</td>
			<td class="cell_header cell_center">項目名</td>
			<td class="cell_header cell_center">集計区分</td>
			<td class="cell_header cell_center">型</td>
			<td class="cell_header cell_center">桁・小数</td>
			<td class="cell_header cell_center">固定出力区分</td>
			<td class="cell_header cell_center">固定値</td>
			<td class="cell_header cell_center">フォーマット</td>
			<td class="cell_header cell_center">選択</td>
		</tr>
<%
	If apPatternDetailListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternDetailListTbl, 2)
			xDetailColCd		 = apPatternDetailListTbl(0, xIdx)
			xDetailWkOrder		 = apPatternDetailListTbl(1, xIdx)
			xDetailHeadColName	 = apPatternDetailListTbl(2, xIdx)
			xDetailViewColName	 = apPatternDetailListTbl(3, xIdx)
			xDetailColType		 = apPatternDetailListTbl(4, xIdx)
			xDetailColFixType	 = apPatternDetailListTbl(5, xIdx)
			xDetailColFixValue	 = apPatternDetailListTbl(6, xIdx)
			xDetailColLength	 = apPatternDetailListTbl(7, xIdx)
			xDetailColScale		 = apPatternDetailListTbl(8, xIdx)
			xDetailFormat		 = apPatternDetailListTbl(9, xIdx)
			xDetailIsSummary	 = apPatternDetailListTbl(10, xIdx)
			xDetailFormatTarget	 = apPatternDetailListTbl(11, xIdx)
			
			If xOutputType = 1 Then
				If CInt(xDetailColLength) = 0 Then
					xDetailColLength = NULL
				End if
			End if
			If CInt(xDetailColScale) = 0 Then
				xDetailColScale = NULL
			End if
			If IsNull(xDetailFormatTarget) Then
				xDetailFormatTarget = 0
			End If
			xDetailFormat = cfNullToDefault(xDetailFormat, "0")
%>
		<tr id="trPatternMeisai_<% = xIdx %>">
			<td class="cell_field cell_center">
				<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
				<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailWkOrder %>" />
			</td>
			<td class="cell_field">
				<input type="text" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailHeadColName %>" />
			</td>
			<td class="cell_field">
				<% = xDetailViewColName %>
				<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
			</td>
			<td class="cell_field">
<%			If IsNull(xDetailColFixValue) Then %>
				<label id="lblIsSummary_<% = xIdx %>">
					<input type="checkbox" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>"
					 value="1" <% = cfCompareToChecked(xDetailIsSummary, 1) %> />集計
				</label>
<%			Else %>
				&nbsp;
<%			End If %>
			</td>
			<td class="cell_field">
				<select name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>">
					<option value="0" <% = cfCompareToSelected(xDetailColType, 0) %>>数値</option>
					<option value="1" <% = cfCompareToSelected(xDetailColType, 1) %>>文字列</option>
				</select>
			</td>
			<td class="cell_field cell_center">
				<input type="text" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailColLength %>" />
				<input type="text" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" class="txtNum1" maxlength="1"
				 value="<% = xDetailColScale %>" />
			</td>
			<td class="cell_field">
<%			If IsNull(xDetailColFixValue) Then %>
				<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="0" />
				&nbsp;
<%			Else %>
				<select name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>">
					<option value="1" <% = cfCompareToSelected(xDetailColFixType, 1) %>>対象期間From</option>
					<option value="2" <% = cfCompareToSelected(xDetailColFixType, 2) %>>対象期間To</option>
					<option value="3" <% = cfCompareToSelected(xDetailColFixType, 3) %>>システム日付</option>
					<option value="4" <% = cfCompareToSelected(xDetailColFixType, 4) %>>固定値</option>
				</select>
<%			End If %>
			</td>
			<td class="cell_field">
<%			If IsNull(xDetailColFixValue) Then %>
				&nbsp;
<%			Else %>
				<input type="text" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailColFixValue %>" />
<%			End If %>
			</td>
			<td class="cell_field">
				<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
<%			Select Case CInt(xDetailFormatTarget) %>
<%			Case 2 %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList3(apFormatTextList2Tbl, apFormatTextList2Cnt, 0, 1, CStr(xDetailFormat), "0", "変換なし") %>
				</select>
<%			Case 4 %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList3(apFormatTextList4Tbl, apFormatTextList4Cnt, 0, 1, CStr(xDetailFormat), "0", "変換なし") %>
				</select>
<%			Case Else %>
				&nbsp;
<%			End Select %>
			</td>
			<td class="cell_field cell_button">
				<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button"
				 onclick="asjDeletePatternMeisai(<% = xIdx %>);" />
				<input type="hidden" name="hidMeisaiDeleted_<% = xIdx %>" id="hidMeisaiDeleted_<% = xIdx %>" value="0" />
			</td>
		</tr>
<%
		Next
	End If
%>
		</table>
	</div>
	<div class="clearfix" style="width: 850px; margin-top: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" onclick="asjBackToChoice();" />
	</div>
	
	<input type="hidden" name="hidDispMode" value="1">
	<input type="hidden" name="hidStep">
	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionId %>">
	<input type="hidden" name="hidCreateDate" value="<% = apstrCreateDate %>">
	<input type="hidden" name="hidKigyoKbn" value="<% = Request("hidKigyoKbn") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="hidBackFlg" value="0">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>