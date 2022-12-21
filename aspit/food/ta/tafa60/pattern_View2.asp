<!-- pattern_View2.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View2.asp
'*	機能概要		: 売上データダウンロード：売上データパターン設定HTML(項目選択画面)
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*	         		: Rev 18.8.1   No.18_034  売上データダウンロード項目追加の件②(s-853) by 松尾み 
'*                  : Rev 20.6.18  No.119 【売上データダウンロード】FL管理用データの計算式に応援時間と人件費追加させる（s-1051）by 力久
'*	             	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************

Sub asCreatePatternHtml_2()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_2
'*	機能概要		: 売上データパターン設定(項目選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'* 					: Rev 16.8.18  項目順の入力可能範囲を修正 by 藤本
'*	             	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************
Dim xDLPatternName		'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xDLFileKbn			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[区分]
Dim xTenpoDateCntControl '[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[店舗日付件数制御]

Dim xDetailColCd		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColFixType	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailColFixValue	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatTarget	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ対象]
Dim xDetailCdDes		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[CD指定]
Dim xIdx


	If Request("hidBackFlg") = "1" Then
		xDLPatternName		 = Request("txtDLPatternName")
		xOutputType			 = Request("rdoOutputType")
		xOutputHeader		 = Request("chkOutputHeader")
		xDLTarget			 = Request("rdoDLTarget")
		xDLFileName			 = Request("txtDLFileName")
		xViewName			 = Request("hidViewName")
		xDLFileKbn			 = Request("hidDLFileKbn")
		xTenpoDateCntControl = Request("hidTenpoDateCntControl")
	Else
		xDLPatternName		 = apPatternInfoTbl(0, 0)
		xOutputType			 = apPatternInfoTbl(1, 0)
		xOutputHeader		 = apPatternInfoTbl(2, 0)
		xDLFileName			 = apPatternInfoTbl(3, 0)
		xViewName			 = apPatternInfoTbl(4, 0)
		xDLFileKbn			 = apPatternInfoTbl(5, 0)
		xDLTarget			 = apPatternInfoTbl(6, 0)
		xTenpoDateCntControl = apPatternInfoTbl(7, 0)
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
			<img src="<% = G_CON_IMG_ICON_STEP1_OFF %>" alt="ステップ１：パターン選択" title="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_ON %>" alt="ステップ２：項目選択" title="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" title="ステップ３：詳細設定" />
		</div>
	</div>
	<div class="clearfix" style="width: 780px; margin-bottom: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" title="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />
		
		<table id="tblPatternName" class="tbl_radius tbl_shadow tbl_border left" style="margin-left: 120px;">
		<tr>
			<td class="common_search_cell_header" style="width:80px;">パターン名</td>
			<td class="cell_field" style="width:250px;"><% = xDLPatternName %></td>
		</tr>
		</table>
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="詳細設定" title="詳細設定" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<div class="clearfix">
		<div id="divColmnList" class="left">
            <table>
                <tr>
                    <td>
                        <img class="img_right img_button" name="imgBtnAddAll" alt="全て追加" src="<%= G_CON_IMG_BTN_SUB_ADD_ALL %>" onclick="asjChoiceAllColumn();">
                    </td>
                </tr>
                <tr>
                    <td>
			        <table id="tblColmnList" class="tbl_radius tbl_shadow tbl_border">
			        <tr>
				        <td class="common_search_cell_header cell_center" style="width:300px;">項目名</td>
				        <td class="common_search_cell_header cell_center" style="width:58px;">追加</td>
			        </tr>
<%
	If apColumnMotoListCnt > 0 Then
		For xIdx = 0 To UBound(apColumnMotoListTbl, 2)
%>
			<tr>
				<td class="cell_field">
					<% = apColumnMotoListTbl(1, xIdx) %>
				</td>
				
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_ADD %>" alt="追加" title="追加" class="img_button" onclick="asjChoiceColumn(<% = xIdx %>);" />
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
                    </td>
                </tr>
                <tr>
                    <td>
                        <img class="img_right img_button" name="imgBtnAddAll" alt="全て追加" src="<%= G_CON_IMG_BTN_SUB_ADD_ALL %>" onclick="asjChoiceAllColumn();">
                    </td>
                </tr>
            </table>
		</div>
		<div id="divChoiceList" class="left" style="margin-left: 20px;">
            <table>
                <tr>
                    <td>
                        <img class="img_button right" name="imgBtnRemoveAll" alt="全て解除" src="<%= G_CON_IMG_BTN_SUB_RELEASE_ALL %>" onclick="asjRemoveAllColumn();">
                    </td>
                </tr>
                <tr>
                    <td>
			        <table id="tblChoiceList" class="tbl_radius tbl_shadow tbl_border">
			        <tbody id="tbodyChoiceList">
			        <tr>
			        	<td class="common_search_cell_header cell_center" style="width:39px;">項目順</td>
			        	<td class="common_search_cell_header cell_center" style="width:300px;">項目名</td>
			        	<td class="common_search_cell_header cell_center" style="width:58px;">選択</td>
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
			xDetailCdDes		 = apPatternDetailListTbl(47, xIdx)
%>
			<tr id="trPatternMeisai_<% = xIdx %>">
				<td class="cell_field cell_center">
					<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum5 txtOrder" maxlength="5"
					 value="<% = xDetailWkOrder %>" />
				</td>
				<td class="cell_field">
					<% = xDetailViewColName %>
				</td>
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" title="解除" class="img_button" onclick="asjDeletePatternMeisai_View2(<% = xIdx %>, true);" />
					<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
					<input type="hidden" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" value="<% = xDetailHeadColName %>" />
					<input type="hidden" class="ChoicedViewColName" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
<%			Select Case CLng(xDetailColFixType)
            Case P_CON_DETAIL_COL_FIX_TYPE_DB_VALUE , P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE  'DB出力項目のみ%>
					<input type="hidden" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>" value="<% = xDetailIsSummary %>" />
					<input type="hidden" name="selConvKbn_<% = xIdx %>" id="selConvKbn_<% = xIdx %>" value="<% = apPatternDetailListTbl(12, xIdx) %>" />
					<input type="hidden" name="selKirisuteBubun_<% = xIdx %>" id="selKirisuteBubun_<% = xIdx %>" value="<% = apPatternDetailListTbl(13, xIdx) %>" />
					<input type="hidden" name="txtKirisuteKeta_<% = xIdx %>" id="txtKirisuteKeta_<% = xIdx %>" value="<% = apPatternDetailListTbl(14, xIdx) %>" />
					<input type="hidden" name="selKirisuteHoho_<% = xIdx %>" id="selKirisuteHoho_<% = xIdx %>" value="<% = apPatternDetailListTbl(15, xIdx) %>" />
					
<%			End Select %>
					<input type="hidden" name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>" value="<% = xDetailColType %>" />
					<input type="hidden" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" value="<% = xDetailColLength %>" />
					<input type="hidden" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" value="<% = xDetailColScale %>" />
					<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
					<input type="hidden" name="txtCdDes_<% = xIdx %>" id="txtCdDes_<% = xIdx %>" value="<% = xDetailCdDes %>" />
<%			Select Case CLng(xDetailColFixType)
            Case P_CON_DETAIL_COL_FIX_TYPE_DB_VALUE , P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE   
            Case Else   '固定出力項目のみ%>
					<input type="hidden" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" value="<% = xDetailColFixValue %>" />
<%			End Select %>
					<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
					<input type="hidden" name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" value="<% = xDetailFormat %>" />
					<input type="hidden" name="hidMeisaiDeleted_<% = xIdx %>" id="hidMeisaiDeleted_<% = xIdx %>" value="0" />
					
					<input type="hidden" name="txtSort_<% = xIdx %>" id="txtSort_<% = xIdx %>" value="<% = apPatternDetailListTbl(16, xIdx) %>" />
					<input type="hidden" name="selSortType_<% = xIdx %>" id="selSortType_<% = xIdx %>" value="<% = apPatternDetailListTbl(17, xIdx) %>" />
					
					
				</td>
			</tr>
<%
		Next
	End If
%>
			        </tbody>
			        </table>
                    </td>
                </tr>
                <tr>
                    <td>
                        <img class="img_button right" name="imgBtnRemoveAll" alt="全て解除" src="<%= G_CON_IMG_BTN_SUB_RELEASE_ALL %>" onclick="asjRemoveAllColumn();">
                    </td>
                </tr>
            </table>
		</div>
	</div>
	<div class="clearfix" style="width: 780px; margin-top: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" title="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="詳細設定" title="詳細設定" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
	<tbody id="tbodyAddBase">
	<tr>
		<td class="cell_field cell_center">
			<input type="text" class="txtNum5 txtOrder" maxlength="5" value="" disabled />
		</td>
		<td class="cell_field">
			<span class="ColName"></span>
		</td>
		<td class="cell_field cell_button">
			<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" title="解除" class="img_button addcolumn" onclick="asjRemoveColumn(this);" />
			<input type="hidden" class="hidViewColName ChoicedViewColName" value="" />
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
	<input type="hidden" name="hidServerName" value="<% = apstrServerName %>">
	<input type="hidden" name="hidKigyoKbn" value="<% = Request("hidKigyoKbn") %>">
	<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="rdoDLTarget" value="<% = xDLTarget %>">
	<input type="hidden" name="hidTenpoDateCntControl" value="<% cwStr(xTenpoDateCntControl) %>" >
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="hidDLFileKbn" value="<% = xDLFileKbn %>">
    <input type="hidden" name="hidColumnMotoListCnt" id="hidColumnMotoListCnt"  value="<% = apColumnMotoListCnt %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>