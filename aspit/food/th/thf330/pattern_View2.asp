<!-- pattern_View2.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View2.asp
'*	機能概要		: 卸在庫実績ダウンロード：卸在庫実績パターン設定HTML(項目選択画面)
'*	備考			: 
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************

Sub asCreatePatternHtml_2()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_2
'*	機能概要		: 卸在庫実績パターン設定(項目選択画面)の処理画面作成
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
Dim xIdx
	If Request("hidBackFlg") = "1" Then
		xType				 = Request("hidType")
		xDLPatternName		 = Request("txtDLPatternName")
		xNyushukkoUmu		 = Request("chkNyushukkoUmu")
		xOutputType			 = Request("rdoOutputType")
		xOutputHeader		 = Request("chkOutputHeader")
		xDLTarget			 = Request("rdoDLTarget")
		xDLFileName			 = Request("txtDLFileName")
		xViewName			 = Request("hidViewName")
	Else
		xType				 = apPatternInfoTbl(0, 0)
		xDLPatternName		 = apPatternInfoTbl(1, 0)
		xNyushukkoUmu		 = apPatternInfoTbl(2, 0)
		xOutputType			 = apPatternInfoTbl(3, 0)
		xOutputHeader		 = apPatternInfoTbl(4, 0)
		xDLTarget			 = apPatternInfoTbl(5, 0)
		xDLFileName			 = apPatternInfoTbl(6, 0)
		xViewName			 = apPatternInfoTbl(7, 0)
		If xOutputType <> "2" And xOutputType <> "3" Then
			xOutputType = "1"
		End If
	End If
	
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
			<img src="<% = G_CON_IMG_ICON_STEP2_ON %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" />
		</div>
	</div>
	<div class="clearfix" style="width: 780px; margin-bottom: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />
		
		<table id="tblPatternName" class="tbl_radius tbl_shadow tbl_border left" style="margin-left: 120px;">
		<colgroup>
			<col width="80px" />
			<col width="250px" />
		</colgroup>
		<tr>
			<td class="cell_header">パターン名</td>
			<td class="cell_field"><% = xDLPatternName %></td>
		</tr>
		</table>
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="詳細設定" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<div class="clearfix">
		<div id="divColmnList" class="left">
			<table id="tblColmnList" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="300px" />
				<col width="39px" />
			</colgroup>
			<tr>
				<td class="cell_header cell_center">項目名</td>
				<td class="cell_header cell_center">追加</td>
			</tr>
<%
	If apColumnMotoListCnt > 0 Then
		For xIdx = 0 To UBound(apColumnMotoListTbl, 2)
%>
			<tr>
				<td class="cell_field">
					<% = apColumnMotoListTbl(1, xIdx) %>
				</td>
				</td>
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_ADD %>" alt="追加" class="img_button" onclick="asjChoiceColumn(<% = xIdx %>);" />
					<input type="hidden" id="hidColFixType_<% = xIdx %>" value="<% = apColumnMotoListTbl(0, xIdx) %>"  />
					<input type="hidden" id="hidColName_<% = xIdx %>" value="<% = apColumnMotoListTbl(1, xIdx) %>"  />
					<input type="hidden" id="hidColType_<% = xIdx %>" value="<% = apColumnMotoListTbl(2, xIdx) %>"  />
					<input type="hidden" id="hidFormatTarget_<% = xIdx %>" value="<% = apColumnMotoListTbl(4, xIdx) %>"  />
				</td>
			</tr>
<%
		Next
	End If
%>
			</table>
		</div>
		<div id="divChoiceList" class="left" style="margin-left: 20px;">
			<table id="tblChoiceList" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="39px" />
				<col width="300px" />
				<col width="39px" />
			</colgroup>
			<tbody id="tbodyChoiceList">
			<tr>
				<td class="cell_header cell_center">項目順</td>
				<td class="cell_header cell_center">項目名</td>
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
%>
			<tr id="trPatternMeisai_<% = xIdx %>">
				<td class="cell_field cell_center">
					<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum3 txtOrder" maxlength="3"
					 value="<% = xDetailWkOrder %>" />
				</td>
				<td class="cell_field">
					<span id="idColName_<% = xIdx %>"><% = xDetailViewColName %></span>
				</td>
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button" onclick="asjDeletePatternMeisai(<% = xIdx %>);" />
					<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
					<input type="hidden" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" value="<% = xDetailHeadColName %>" />
					<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
<%			If IsNull(xDetailColFixValue) Then %>
					<input type="hidden" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>" value="<% = xDetailIsSummary %>" />
<%			End If %>
					<input type="hidden" name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>" value="<% = xDetailColType %>" />
					<input type="hidden" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" value="<% = xDetailColLength %>" />
					<input type="hidden" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" value="<% = xDetailColScale %>" />
<%			If IsNull(xDetailColFixValue) Then %>
					<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="0" />
<%			Else %>
					<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="1" />
					<input type="hidden" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" value="<% = xDetailColFixValue %>" />
<%			End If %>
					<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
					<input type="hidden" name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" value="<% = xDetailFormat %>" />
					<input type="hidden" name="hidMeisaiDeleted_<% = xIdx %>" id="hidMeisaiDeleted_<% = xIdx %>" value="0" />
					
				</td>
			</tr>
<%
		Next
	End If
%>
			</tbody>
			</table>
		</div>
	</div>
	<div class="clearfix" style="width: 780px; margin-top: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="詳細設定" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
	<tbody id="tbodyAddBase">
	<tr>
		<td class="cell_field cell_center">
			<input type="text" class="txtNum3 txtOrder" maxlength="3" value="" disabled />
		</td>
		<td class="cell_field">
			<span class="ColName"></span>
		</td>
		<td class="cell_field cell_button">
			<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button" onclick="asjRemoveColumn(this);" />
			<input type="hidden" class="hidViewColName" value="" />
			<input type="hidden" class="hidColType" value="" />
			<input type="hidden" class="hidColFixType" value="" />
			<input type="hidden" class="hidFormatTarget" value="" />
		</td>
	</tr>
	</tbody>
	</table>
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
	<input type="hidden" name="hidType" value="<% = xType %>">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">
	<input type="hidden" name="chkNyushukkoUmu" value="<% = xNyushukkoUmu %>">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="rdoDLTarget" value="<% = xDLTarget %>">
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>