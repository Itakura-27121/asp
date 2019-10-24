<!-- pattern_View3.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View3.asp
'*	機能概要		: 卸在庫実績ダウンロード：卸在庫実績パターン設定HTML(詳細設定画面)
'*	備考			: 
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************

Sub asCreatePatternHtml_3()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_3
'*	機能概要		: 卸在庫実績パターン設定(詳細設定画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xType				'[M_卸在庫DLﾊﾟﾀｰﾝ].[区分]
Dim xDLPatternName		'[M_卸在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xNyushukkoUmu		'[M_卸在庫DLﾊﾟﾀｰﾝ].[入庫未確定有無]
Dim xOutputType			'[M_卸在庫DLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[M_卸在庫DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_卸在庫DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_卸在庫DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_卸在庫DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xDetailColCd		'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColFixValue	'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatTarget	'[WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ対象]
Dim xIsHonbu
Dim xlblTempo
Dim xIdx
Dim xIdx2
	xType				 = Request("hidType")
	xDLPatternName		 = Request("txtDLPatternName")
	xNyushukkoUmu		 = Request("chkNyushukkoUmu")
	xOutputType			 = Request("rdoOutputType")
	xOutputHeader		 = Request("chkOutputHeader")
	xDLTarget			 = Request("rdoDLTarget")
	xDLFileName			 = Request("txtDLFileName")
	xViewName			 = Request("hidViewName")
	
	Select Case CStr(Session("WK_ComType"))
	Case CON_SIIRE
		If CInt(Session("Wk_BrcCd")) = 0 Then
			xIsHonbu = True
			xlblTempo = "営業所"
		Else
			xIsHonbu = False
		End If
	Case CON_HONBU
		xIsHonbu = True
		xlblTempo = "店舗"
	Case CON_TENPO
		xIsHonbu = False
	End Select
	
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
		<input type="hidden" name="hidType" value="<% = xType %>">
		<input type="hidden" name="hidViewName" value="<% = xViewName %>">
		<table id="tblPatternInfo" class="tbl_radius tbl_shadow tbl_border left">
		<colgroup>
			<col width="80px" />
			<col width="120px" />
			<col width="80px" />
			<col width="80px" />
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
<%	If xIsHonbu Then %>
		<tr>
			<td class="cell_header">出力単位</td>
			<td class="cell_field" colspan="2">
				<label>
					<input type="checkbox" name="chkNyushukkoUmu" value="1" <% = cfCompareToChecked(xNyushukkoUmu, 1) %> />理論在庫に入出庫未確定数を含む
				</label>
			</td>
			<td class="cell_header">対象ユーザ</td>
			<td class="cell_field">
				<label><input type="radio" name="rdoDLTarget" value="0" <% = cfCompareToChecked(xDLTarget, 0) %> />全<% = xlblTempo %></label>
				<label><input type="radio" name="rdoDLTarget" value="1" <% = cfCompareToChecked(xDLTarget, 1) %> />ログイン<% = xlblTempo %>のみ</label>
			</td>
		</tr>
<%	Else %>
		<tr>
			<td class="cell_header">出力単位</td>
			<td class="cell_field" colspan="4">
				<label>
					<input type="checkbox" name="chkNyushukkoUmu" value="1" <% = cfCompareToChecked(xNyushukkoUmu, 1) %> />理論在庫に入出庫未確定数を含む
				</label>
				<input type="hidden" name="rdoDLTarget" value="1">
			</td>
		</tr>
<%	End If %>
		</table>
	</div>
	<div id="divMeisaiBlock">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<colgroup>
			<col width="39px" />
			<col width="170px" />
			<col width="150px" />
			<col width="52px" />
			<col width="63px" />
			<col width="46px" />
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
			<td class="cell_header cell_center">固定値</td>
			<td class="cell_header cell_center">ﾌｫｰﾏｯﾄ</td>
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
			xDetailColFixValue	 = apPatternDetailListTbl(5, xIdx)
			xDetailColLength	 = apPatternDetailListTbl(6, xIdx)
			xDetailColScale		 = apPatternDetailListTbl(7, xIdx)
			xDetailFormat		 = apPatternDetailListTbl(8, xIdx)
			xDetailIsSummary	 = apPatternDetailListTbl(9, xIdx)
			xDetailFormatTarget	 = apPatternDetailListTbl(10, xIdx)
			If xOutputType = 1 Then
				If CInt(xDetailColLength) = 0 Then
					xDetailColLength = NULL
				End if
			End if
			If CInt(xDetailColScale) = 0 Then
				xDetailColScale = NULL
			End if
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
				<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="1" />
				<input type="text" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailColFixValue %>" />
<%			End If %>
			</td>
			<td class="cell_field">
				<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
<%			If xDetailFormatTarget Then %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>">
					<option value="0" <% = cfCompareToSelected(xDetailFormat, 0) %>>変換なし</option>
					<option value="3" <% = cfCompareToSelected(xDetailFormat, 3) %>>yyyy/mm/dd</option>
					<option value="4" <% = cfCompareToSelected(xDetailFormat, 4) %>>yyyy.mm.dd </option>
					<option value="5" <% = cfCompareToSelected(xDetailFormat, 5) %>>hyy/mm/dd</option>
					<option value="6" <% = cfCompareToSelected(xDetailFormat, 6) %>>hyy.mm.dd</option>
					<option value="7" <% = cfCompareToSelected(xDetailFormat, 7) %>>yyyymmdd</option>
					<option value="8" <% = cfCompareToSelected(xDetailFormat, 8) %>>yymmdd</option>
					<option value="9" <% = cfCompareToSelected(xDetailFormat, 9) %>>yyyy</option>
					<option value="10" <% = cfCompareToSelected(xDetailFormat, 10) %>>yy</option>
					<option value="11" <% = cfCompareToSelected(xDetailFormat, 11) %>>hyy</option>
					<option value="12" <% = cfCompareToSelected(xDetailFormat, 12) %>>mm</option>
					<option value="13" <% = cfCompareToSelected(xDetailFormat, 13) %>>dd</option>
				</select>
<%			Else %>
				&nbsp;
<%			End If %>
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