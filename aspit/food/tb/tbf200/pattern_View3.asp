<!-- pattern_View3.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View3.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データパターン設定HTML(詳細設定画面)
'*	備考			: 
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************

Sub asCreatePatternHtml_3()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_3
'*	機能概要		: 勤怠データパターン設定(詳細設定画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xDLPatternName		'[MT_給与連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[MT_給与連携DLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[MT_給与連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[MT_給与連携DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[MT_給与連携DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[MT_給与連携DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xType				'[MT_給与連携DLﾊﾟﾀｰﾝ].[区分]
Dim xWorkType			'[MT_給与連携DLﾊﾟﾀｰﾝ].[勤怠ﾊﾟﾀｰﾝ]
Dim xDetailColCd		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColFixType	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailColFixValue	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatTarget	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ対象]
Dim xDetailSysColType	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[ｼｽﾃﾑ項目型]
Dim xDetailConvertKbn	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailCalcName1	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算View項目名1]
Dim xDetailCalcName2	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算View項目名2]
Dim xDetailCalcName3	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算View項目名3]
Dim xDetailCalcName4	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算View項目名4]
Dim xDetailCalcName5	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算View項目名5]
Dim xDetailOperater1	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算演算子1]
Dim xDetailOperater2	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算演算子2]
Dim xDetailOperater3	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算演算子3]
Dim xDetailOperater4	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算演算子4]

Dim xDetailLeftKakko1	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[左括弧1]
Dim xDetailLeftKakko2	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[左括弧2]
Dim xDetailLeftKakko3	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[左括弧3]
Dim xDetailLeftKakko4	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[左括弧4]
Dim xDetailRightKakko2	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[右括弧2]
Dim xDetailRightKakko3	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[右括弧3]
Dim xDetailRightKakko4	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[右括弧4]
Dim xDetailRightKakko5	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[右括弧5]
Dim xDetailCalcInput1	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算入力値1]
Dim xDetailCalcInput2	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算入力値2]
Dim xDetailCalcInput3	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算入力値3]
Dim xDetailCalcInput4	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算入力値4]
Dim xDetailCalcInput5	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算入力値5]
Dim xDetailFormula	    '[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[計算式]
Dim xDetailHasuDispKbn	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[端数処理表示区分]
Dim xDetailHasuKetasu	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[端数処理桁数]
Dim xDetailHasuShoriKbn	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[端数処理区分]

Dim xIdx
Dim xIdx2
	xDLPatternName		 = Request("txtDLPatternName")
	xOutputType			 = Request("rdoOutputType")
	xOutputHeader		 = Request("chkOutputHeader")
	xDLTarget			 = Request("rdoDLTarget")
	xDLFileName			 = Request("txtDLFileName")
	xViewName			 = Request("hidViewName")
	xType				 = Request("hidType")
	xWorkType			 = Request("hidWorkType")
	
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>
<div id="idMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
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
	<div id="divPatternInfo" class="clearfix" style="width: 860px">
		<input type="hidden" name="hidViewName" id="hidViewName" value="<% = xViewName %>">
		<input type="hidden" name="hidType" id="hidType" value="<% = xType %>">
		<input type="hidden" name="hidWorkType" id="hidWorkType" value="<% = xWorkType %>">
		<table id="tblPatternInfo" class="tbl_radius tbl_shadow tbl_border left">
		<tr>
			<td class="cell_header" rowspan="2" width="80px">出力形式</td>
			<td class="cell_field" rowspan="2" width="120px">
				<label><input type="radio" name="rdoOutputType" value="1" <% = cfCompareToChecked(xOutputType, 1) %> />CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="2" <% = cfCompareToChecked(xOutputType, 2) %> />固定長CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="3" <% = cfCompareToChecked(xOutputType, 3) %> />固定長</label>
			</td>
			<td class="cell_field" rowspan="2" width="80px">
				<label><input type="checkbox" name="chkOutputHeader" value="1" <% = cfCompareToChecked(xOutputHeader, 1) %> />ヘッダ出力</label>
			</td>
			<td class="cell_header" width="80px">ＤＬパターン名</td>
			<td class="cell_field" width="310px">
				<input type="text" name="txtDLPatternName" id="txtDLPatternName" class="txt_100per" maxlength="50" value="<% = xDLPatternName %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header">ＤＬファイル名</td>
			<td class="cell_field">
				<input type="text" name="txtDLFileName" id="txtDLFileName" class="txt_100per" maxlength="50" value="<% = xDLFileName %>" />
			</td>
		</tr>
<%	If CStr(Session("WK_ComType")) = CON_SV Then %>
		<input type="hidden" name="rdoDLTarget" value="2">
<%	Else %>
		<tr>
			<td class="cell_header">対象ユーザ</td>
			<td class="cell_field" colspan="4">
				<%	If CStr(Session("WK_ComType")) = CON_HONBU Then %>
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
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px; width: 1520px;">
		<tr>
			<td nowrap class="cell_header cell_center" width="39px">項目順</td>
			<td nowrap class="cell_header cell_center" width="170px">ヘッダ項目名</td>
			<td nowrap class="cell_header cell_center">項目名</td>
			<td nowrap class="cell_header cell_center" width="120px">変換区分</td>
			<td nowrap class="cell_header cell_center" width="52px">集計区分</td>
			<td nowrap class="cell_header cell_center" width="70px">型</td>
			<td nowrap class="cell_header cell_center" width="46px">桁・小数</td>
			<td nowrap class="cell_header cell_center" colspan="2" width="55px">小数点以下端数処理</td>
			<td nowrap class="cell_header cell_center" width="55px">固定出力区分</td>
			<td nowrap class="cell_header cell_center" width="110px">固定値</td>
			<td nowrap class="cell_header cell_center" width="160px">フォーマット</td>
			<td nowrap class="cell_header cell_center" width="100px">計算式</td>
			<td nowrap class="cell_header cell_center" width="120px">選択</td>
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
			xDetailSysColType	 = apPatternDetailListTbl(12, xIdx)
			xDetailConvertKbn	 = apPatternDetailListTbl(13, xIdx)
			xDetailCalcName1	 = apPatternDetailListTbl(14, xIdx)
			xDetailCalcName2	 = apPatternDetailListTbl(15, xIdx)
			xDetailCalcName3	 = apPatternDetailListTbl(16, xIdx)
			xDetailCalcName4	 = apPatternDetailListTbl(17, xIdx)
			xDetailCalcName5	 = apPatternDetailListTbl(18, xIdx)
			xDetailOperater1	 = apPatternDetailListTbl(19, xIdx)
			xDetailOperater2	 = apPatternDetailListTbl(20, xIdx)
			xDetailOperater3	 = apPatternDetailListTbl(21, xIdx)
			xDetailOperater4	 = apPatternDetailListTbl(22, xIdx)

			xDetailLeftKakko1	 = apPatternDetailListTbl(23, xIdx)
			xDetailLeftKakko2	 = apPatternDetailListTbl(24, xIdx)
			xDetailLeftKakko3	 = apPatternDetailListTbl(25, xIdx)
			xDetailLeftKakko4	 = apPatternDetailListTbl(26, xIdx)
			xDetailRightKakko2	 = apPatternDetailListTbl(27, xIdx)
			xDetailRightKakko3	 = apPatternDetailListTbl(28, xIdx)
			xDetailRightKakko4	 = apPatternDetailListTbl(29, xIdx)
			xDetailRightKakko5	 = apPatternDetailListTbl(30, xIdx)
			xDetailCalcInput1	 = apPatternDetailListTbl(31, xIdx)
			xDetailCalcInput2	 = apPatternDetailListTbl(32, xIdx)
			xDetailCalcInput3	 = apPatternDetailListTbl(33, xIdx)
			xDetailCalcInput4	 = apPatternDetailListTbl(34, xIdx)
			xDetailCalcInput5	 = apPatternDetailListTbl(35, xIdx)
			xDetailFormula	     = apPatternDetailListTbl(36, xIdx)
			xDetailHasuDispKbn	 = apPatternDetailListTbl(37, xIdx)
			xDetailHasuKetasu	 = apPatternDetailListTbl(38, xIdx)
			xDetailHasuShoriKbn	 = apPatternDetailListTbl(39, xIdx)
			
			If xOutputType = 1 Then
				If CLng(xDetailColLength) = 0 Then
					xDetailColLength = NULL
				End if
			End if
			If CLng(xDetailColScale) = 0 Then
				xDetailColScale = NULL
			End if
			If IsNull(xDetailFormatTarget) Then
				xDetailFormatTarget = 0
			End If
			If IsNull(xDetailHasuDispKbn) Then
				xDetailHasuDispKbn = 0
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
				<% = afConvertColName(xDetailViewColName) %>
				<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
			</td>
			<td class="cell_field">
<%			If CLng(xDetailColFixType) = 0 Then %>
				<select name="selConvertKbn_<% = xIdx %>" id="selConvertKbn_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList2(apConvertKbnListTbl, apConvertKbnListCnt, 0, 1, xDetailConvertKbn, "") %>
				</select>
<%			Else %>
				&nbsp;
				<input type="hidden" name="selConvertKbn_<% = xIdx %>" id="selConvertKbn_<% = xIdx %>" value="<% = xDetailConvertKbn %>" />
<%			End If %>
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
				<select name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>" class="sel_100per">
					<% If CLng(xDetailSysColType) = 0 Or CLng(xDetailColFixType) = 5 Then %>
					<option value="0" <% = cfCompareToSelected(xDetailColType, 0) %>>数値</option>
					<% End If %>
					<% If CLng(xDetailColFixType) <> 5 Then %>
					<option value="1" <% = cfCompareToSelected(xDetailColType, 1) %>>文字列</option>
					<% End If %>
				</select>
			</td>
			<td class="cell_field cell_center">
				<input type="text" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailColLength %>" />
				<input type="text" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" class="txtNum1" maxlength="1"
				 value="<% = xDetailColScale %>" />
			</td>

			<td class="cell_field">
				<input type="hidden" name="hidHasuDispKbn_<% = xIdx %>" id="hidHasuDispKbn_<% = xIdx %>" value="<% = xDetailHasuDispKbn %>" />
<%			    If CLng(xDetailHasuDispKbn) = 0 Then %>
				    <input type="hidden" name="selColHasuKetasu_<% = xIdx %>" id="selColHasuKetasu_<% = xIdx %>" value="<% = xDetailHasuKetasu %>" />
				    &nbsp;
<%			    Else %>
				    <select name="selColHasuKetasu_<% = xIdx %>" id="selColHasuKetasu_<% = xIdx %>"  class="txtNum3">
					    <option value="0" <% = cfCompareToSelected(CLng(xDetailHasuKetasu), 0) %>></option>
					    <option value="1" <% = cfCompareToSelected(CLng(xDetailHasuKetasu), 1) %>>第一位</option>
					    <option value="2" <% = cfCompareToSelected(CLng(xDetailHasuKetasu), 2) %>>第二位</option>
					    <option value="3" <% = cfCompareToSelected(CLng(xDetailHasuKetasu), 3) %>>第三位</option>
					    <option value="4" <% = cfCompareToSelected(CLng(xDetailHasuKetasu), 4) %>>第四位</option>
					    <option value="5" <% = cfCompareToSelected(CLng(xDetailHasuKetasu), 5) %>>第五位</option>
				    </select>
<%			    End If %>
			</td>

			<td class="cell_field">
<%			    If CLng(xDetailHasuDispKbn) = 0 Then %>
				    <input type="hidden" name="selColHasuShoriKbn_<% = xIdx %>" id="selColHasuShoriKbn_<% = xIdx %>" value="<% = xDetailHasuShoriKbn %>" />
				    &nbsp;
<%			    Else %>
				    <select name="selColHasuShoriKbn_<% = xIdx %>" id="selColHasuShoriKbn_<% = xIdx %>"  class="txtNum4">
					    <option value="0" <% = cfCompareToSelected(CLng(xDetailHasuShoriKbn), 0) %>></option>
					    <option value="1" <% = cfCompareToSelected(CLng(xDetailHasuShoriKbn), 1) %>>切り上げ</option>
					    <option value="2" <% = cfCompareToSelected(CLng(xDetailHasuShoriKbn), 2) %>>四捨五入</option>
					    <option value="3" <% = cfCompareToSelected(CLng(xDetailHasuShoriKbn), 3) %>>切り捨て</option>
				    </select>
<%			    End If %>
			</td>
			<td class="cell_field">
<%			If IsNull(xDetailColFixValue) Then %>
				<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
				&nbsp;
<%			Else %>
				<select name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" onchange="asjOnChangeColFixType(<% = xIdx %>);">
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
				<input type="text" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" class="txt_100per<% = cfIIf(CLng(xDetailColFixType) = 4, "", " txtDisabled")%>" maxlength="30"
				 value="<% = xDetailColFixValue %>" <% = cfIIf(CLng(xDetailColFixType) = 4, "", "disabled")%> />
<%			End If %>
			</td>
			<td class="cell_field">
				<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
<%			Select Case CLng(xDetailFormatTarget) %>
<%			Case 2 %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList3(apFormatTextList2Tbl, apFormatTextList2Cnt, 0, 1, CStr(xDetailFormat), "0", "変換なし") %>
				</select>
<%			Case 3 %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList3(apFormatTextList3Tbl, apFormatTextList3Cnt, 0, 1, CStr(xDetailFormat), "0", "変換なし") %>
				</select>
<%			Case Else %>
				&nbsp;
<%			End Select %>
			</td>
			<td class="cell_field cell_center">
<%			If CLng(xDetailColFixType) = 5 Then %>
				<img src="<% = G_CON_IMG_BTN_SUB_CONFIG_FORMULA %>" alt="計算式設定" class="img_button"
				 onclick="asjOpenPopup_ConfigFormula(<% = xIdx %>);" />
<%			End If %>
				<input type="hidden" name="hidCalcName1_<% = xIdx %>" id="hidCalcName1_<% = xIdx %>" value="<% = xDetailCalcName1 %>" />
				<input type="hidden" name="hidCalcName2_<% = xIdx %>" id="hidCalcName2_<% = xIdx %>" value="<% = xDetailCalcName2 %>" />
				<input type="hidden" name="hidCalcName3_<% = xIdx %>" id="hidCalcName3_<% = xIdx %>" value="<% = xDetailCalcName3 %>" />
				<input type="hidden" name="hidCalcName4_<% = xIdx %>" id="hidCalcName4_<% = xIdx %>" value="<% = xDetailCalcName4 %>" />
				<input type="hidden" name="hidCalcName5_<% = xIdx %>" id="hidCalcName5_<% = xIdx %>" value="<% = xDetailCalcName5 %>" />
				<input type="hidden" name="hidOperater1_<% = xIdx %>" id="hidOperater1_<% = xIdx %>" value="<% = xDetailOperater1 %>" />
				<input type="hidden" name="hidOperater2_<% = xIdx %>" id="hidOperater2_<% = xIdx %>" value="<% = xDetailOperater2 %>" />
				<input type="hidden" name="hidOperater3_<% = xIdx %>" id="hidOperater3_<% = xIdx %>" value="<% = xDetailOperater3 %>" />
				<input type="hidden" name="hidOperater4_<% = xIdx %>" id="hidOperater4_<% = xIdx %>" value="<% = xDetailOperater4 %>" />

				<input type="hidden" name="hidLeftKakko1_<% = xIdx %>" id="hidLeftKakko1_<% = xIdx %>" value="<% = xDetailLeftKakko1 %>" />
				<input type="hidden" name="hidLeftKakko2_<% = xIdx %>" id="hidLeftKakko2_<% = xIdx %>" value="<% = xDetailLeftKakko2 %>" />
				<input type="hidden" name="hidLeftKakko3_<% = xIdx %>" id="hidLeftKakko3_<% = xIdx %>" value="<% = xDetailLeftKakko3 %>" />
				<input type="hidden" name="hidLeftKakko4_<% = xIdx %>" id="hidLeftKakko4_<% = xIdx %>" value="<% = xDetailLeftKakko4 %>" />
				<input type="hidden" name="hidRightKakko2_<% = xIdx %>" id="hidRightKakko2_<% = xIdx %>" value="<% = xDetailRightKakko2 %>" />
				<input type="hidden" name="hidRightKakko3_<% = xIdx %>" id="hidRightKakko3_<% = xIdx %>" value="<% = xDetailRightKakko3 %>" />
				<input type="hidden" name="hidRightKakko4_<% = xIdx %>" id="hidRightKakko4_<% = xIdx %>" value="<% = xDetailRightKakko4 %>" />
				<input type="hidden" name="hidRightKakko5_<% = xIdx %>" id="hidRightKakko5_<% = xIdx %>" value="<% = xDetailRightKakko5 %>" />
				<input type="hidden" name="hidCalcInput1_<% = xIdx %>" id="hidCalcInput1_<% = xIdx %>" value="<% = xDetailCalcInput1 %>" />
				<input type="hidden" name="hidCalcInput2_<% = xIdx %>" id="hidCalcInput2_<% = xIdx %>" value="<% = xDetailCalcInput2 %>" />
				<input type="hidden" name="hidCalcInput3_<% = xIdx %>" id="hidCalcInput3_<% = xIdx %>" value="<% = xDetailCalcInput3 %>" />
				<input type="hidden" name="hidCalcInput4_<% = xIdx %>" id="hidCalcInput4_<% = xIdx %>" value="<% = xDetailCalcInput4 %>" />
				<input type="hidden" name="hidCalcInput5_<% = xIdx %>" id="hidCalcInput5_<% = xIdx %>" value="<% = xDetailCalcInput5 %>" />
				<input type="hidden" name="hidFormula_<% = xIdx %>" id="hidFormula_<% = xIdx %>" value="<% = xDetailFormula %>" />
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
	
	<input type="hidden" name="hidDispMode" value="<% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>">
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
'--------------------------------------------------
' 計算項目追加画面（レイヤ）
'--------------------------------------------------
%>
<div id="divConfigFormulaLayer" class="PopupWrapper">
	<div id="div_convert_sub_title" class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">計算項目追加</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<div id="idConfigFormulaLayerMeisai" class="clearfix" style="padding: 5px;">
		<table width="650px" class="tbl_radius tbl_shadow tbl_border">

		<tr align="left">
			<td class="cell_header" width="160px">ヘッダ項目名</td>
			<td class="cell_field"><span id="idConfigFormulaLayerMeisai_HeadColName"></span></td>
		</tr>
		</table>
		
		<table width="650px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<tr>
			<td class="cell_header" width="160px">計算項目１</td>
			<td class="cell_field" width="380px">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko1" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
			                <option value="2">((</option>
			                <option value="3">(((</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName1" class="sel_100per" onchange="asjTxtDisabled(this);asjFormatFormula_ConfigFormula();">
					        <% Call csMakeTblList2(apCaluculateItemNameTbl, apCaluculateItemNameCnt, 0, 0, "", "") %>
				        </select>
		            </td>
		            <td width="40px">
		                &nbsp;
		            </td>
                </tr>
				</table>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input1" class="txtNum10" onblur="asjFormatFormula_ConfigFormula();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目１～２の計算記号</td>
			<td class="cell_field" colspan="2">
			    <table width="100%">
		        <tr>
		            <td width="40px">&nbsp;</td>
		            <td>
		                <select id="selConfigFormulaLayerMeisai_Operater1" class="selNum1" onchange="asjFormatFormula_ConfigFormula();">
	                        <option value="1" selected>＋</option>
	                        <option value="2">－</option>
	                        <option value="3">×</option>
	                        <option value="4">÷</option>
		                </select>
		            </td>
		        </tr>
		        </table>
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目２</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko2" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
			                <option value="2">((</option>
			                <option value="3">(((</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName2" class="sel_100per" onchange="asjTxtDisabled(this);asjFormatFormula_ConfigFormula();">
					        <% Call csMakeTblList2(apCaluculateItemNameTbl, apCaluculateItemNameCnt, 0, 0, "", "") %>
				        </select>
		            </td>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_RightKakko2" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">)</option>
				        </select>
		            </td>
		        </tr>
		        </table>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input2" class="txtNum10" onblur="asjFormatFormula_ConfigFormula();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目２～３の計算記号</td>
			<td class="cell_field" colspan="3">
			    <table width="100%">
		        <tr>
		            <td width="40px">&nbsp;</td>
		            <td>
		                <select id="selConfigFormulaLayerMeisai_Operater2" class="selNum1" onchange="asjFormatFormula_ConfigFormula();">
	                        <option value="1" selected>＋</option>
	                        <option value="2">－</option>
	                        <option value="3">×</option>
	                        <option value="4">÷</option>
		                </select>
		            </td>
		        </tr>
		        </table>
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目３</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko3" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
			                <option value="2">((</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName3" class="sel_100per" onchange="asjTxtDisabled(this);asjFormatFormula_ConfigFormula();">
					        <% Call csMakeTblList2(apCaluculateItemNameTbl, apCaluculateItemNameCnt, 0, 0, "", "") %>
				        </select>
		            </td>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_RightKakko3" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">)</option>
			                <option value="2">))</option>
				        </select>
		            </td>
                </tr>
				</table>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input3" class="txtNum10" onblur="asjFormatFormula_ConfigFormula();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目３～４の計算記号</td>
			<td class="cell_field" colspan="3">
			    <table width="100%">
		        <tr>
		            <td width="40px">&nbsp;</td>
		            <td>
		                <select id="selConfigFormulaLayerMeisai_Operater3" class="selNum1" onchange="asjFormatFormula_ConfigFormula();">
	                        <option value="1" selected>＋</option>
	                        <option value="2">－</option>
	                        <option value="3">×</option>
	                        <option value="4">÷</option>
		                </select>
		            </td>
		        </tr>
		        </table>
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目４</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko4" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName4" class="sel_100per" onchange="asjTxtDisabled(this);asjFormatFormula_ConfigFormula();">
					        <% Call csMakeTblList2(apCaluculateItemNameTbl, apCaluculateItemNameCnt, 0, 0, "", "") %>
				        </select>
		            </td>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_RightKakko4" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">)</option>
			                <option value="2">))</option>
			                <option value="3">)))</option>
				        </select>
		            </td>
                </tr>
				</table>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input4" class="txtNum10" onblur="asjFormatFormula_ConfigFormula();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目４～５の計算記号</td>
			<td class="cell_field" colspan="3">
			    <table width="100%">
		        <tr>
		            <td width="40px">&nbsp;</td>
		            <td>
		                <select id="selConfigFormulaLayerMeisai_Operater4" class="selNum1" onchange="asjFormatFormula_ConfigFormula();">
	                        <option value="1" selected>＋</option>
	                        <option value="2">－</option>
	                        <option value="3">×</option>
	                        <option value="4">÷</option>
		                </select>
		            </td>
		        </tr>
		        </table>
			</td>
		</tr>
		<tr>
			<td class="cell_header">計算項目５</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        &nbsp;
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName5" class="sel_100per" onchange="asjTxtDisabled(this);asjFormatFormula_ConfigFormula();">
					        <% Call csMakeTblList2(apCaluculateItemNameTbl, apCaluculateItemNameCnt, 0, 0, "", "") %>
				        </select>
		            </td>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_RightKakko5" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">)</option>
			                <option value="2">))</option>
			                <option value="3">)))</option>
				        </select>
		            </td>
		        </tr>
		        </table>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input5" class="txtNum10" onblur="asjFormatFormula_ConfigFormula();" maxlength="10" value="" disabled />
			</td>
		</tr>
		</table>
		
		<table width="650px" height="50px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<tr>
			<td class="cell_field" style="vertical-align: middle;"><span id="idConfigFormulaLayerMeisai_Formula"></span></td>
		</tr>
		</table>
		
		<div style="width: 95%; margin-top:10px;">
			<input type="hidden" id="hidConfigFormulaLayerMeisai_Index" />
			<img src="<% = G_CON_IMG_BTN_SUB_SETTEI %>" id="imgConvertSubSave" alt="設定" class="img_right img_button" onclick="asjSave_ConfigFormula();" />
		</div>
	</div>
	<input type="hidden" name="hidConfigFormulaErrNo" id="hidConfigFormulaErrNo" value="0" />
	<input type="hidden" name="hidSetItemName" id="hidSetItemName" value="<%=apSetItemName %>" />
</div>
<%
End Sub
%>