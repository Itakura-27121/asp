<!-- pattern_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Pattern(ByVal vStep)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern()
'*  機能概要    : パターン設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 23.8.17    No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************

	Select Case vStep
	Case 1
		Call asCreatePatternHtml_1()
	Case 2
		Call asCreatePatternHtml_2()
	Case 3
		Call asCreatePatternHtml_3()
	Case 4
	    Call asCreatePatternHtml_4()
	Case 5
	    Call asCreatePatternHtml_5()
	End Select
	%>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

End Sub

Sub asCreatePatternHtml_1()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_1
'*	機能概要		: 在庫パターン設定(パターン選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xIdx
Dim xDataMode
Dim xClasses
	
	If apstrMessage <> "" Then
		If apstrMessage = MSG_ERR001 Then
			Call asMake_MessageHtml(apstrMessage)
			Exit Sub
		Else
			Call asMake_MessageHtml_Height(apstrMessage, "40px")
		End If
	End If
    xDataMode = Request("hidDataType")
%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(1)
%>

	<div id="divDataMode" style="width:100%">
	    <table class="tbl_radius tbl_shadow tbl_border">
	        <tr>
	            <td class="cell_header" nowrap>
	                データ種別
	            </td>
	            <td class="cell_field" nowrap>
			        <input type="radio" value="<%= P_CON_DATA_MODE_TANAOROSHI%>"name="rdoDataType" 
						id="rdoDataType_Tanaoroshi" <% =cfCompareToChecked(P_CON_DATA_MODE_TANAOROSHI,xDataMode)%>>
			        <label for="rdoDataType_Tanaoroshi">棚卸</label>
			        <input type="radio" value="<%= P_CON_DATA_MODE_FURIKAE%>"	name="rdoDataType" 
						id="rdoDataType_Furikae" <% =cfCompareToChecked(P_CON_DATA_MODE_FURIKAE,xDataMode)%>>
			        <label for="rdoDataType_Furikae">振替</label>
			        <input type="radio" value="<%= P_CON_DATA_MODE_HAIKI%>"		name="rdoDataType" 
						id="rdoDataType_Haiki" <% =cfCompareToChecked(P_CON_DATA_MODE_HAIKI,xDataMode)%>>
			        <label for="rdoDataType_Haiki">廃棄</label>
			        <input type="radio" value="<%= P_CON_DATA_MODE_HANSEIHIN%>" name="rdoDataType" 
						id="rdoDataType_Hanseihin" <% =cfCompareToChecked(P_CON_DATA_MODE_HANSEIHIN,xDataMode)%>>
			        <label for="rdoDataType_Hanseihin">半製品生産</label>			
			        <input type="radio" value="<%= P_CON_DATA_MODE_URIAGE%>"	name="rdoDataType" 
						id="rdoDataType_Uriage" <% =cfCompareToChecked(P_CON_DATA_MODE_URIAGE,xDataMode)%>>
			        <label for="rdoDataType_Uriage">売上出庫</label>		
			        <input type="radio" value="<%= P_CON_DATA_MODE_ZAIKO%>"		name="rdoDataType" 
						id="rdoDataType_Zaiko" <% =cfCompareToChecked(P_CON_DATA_MODE_ZAIKO,xDataMode)%>>
			        <label for="rdoDataType_Zaiko">在庫</label>
	            </td>
	        </tr>
	    </table>
	
	</div>
	
	<div style="margin-top:5px;margin-bottom:5px;">
	<img src="<% = G_CON_IMG_BTN_NEW_CREATE %>" alt="新規作成" name="imgPatternNew" class="img_button" />
	</div>
	
	<div id="divMeisaiBlock" style="width:100%;">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" >

		<tr>
			<td class="cell_header cell_center" style="width:150px;">パターン名</td>
			<td class="cell_header cell_center" style="width:182px;">操作</td>
			<td class="cell_header cell_center" style="width:200px;">説明</td>
		</tr>
<%
	If apPatternListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternListTbl, 2)

			If apPatternListTbl(0, xIdx) = apstrLogonUserId Then
				'ﾛｸﾞｵﾝﾕｰｻﾞIDが一致している時
				xClasses = "img_button"
			Else
				xClasses = "img_button img_hidden"
			End If
%>
		<tr>
			<td class="cell_field" nowrap>
				<span><% = apPatternListTbl(2, xIdx) %></span>
			</td>
			<td class="cell_field cell_button" nowrap>
				<img src="<% = G_CON_IMG_BTN_SUB_EDIT %>" alt="編集" name="imgPatternEdit" class="<%=xClasses %>"
				 onclick="asPatternEdit(<% = apPatternListTbl(1, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_COPY %>" alt="複写" name="imgPatternCopy" class="img_button"
				 onclick="asPatternCopy(<% = apPatternListTbl(1, xIdx) %>);" />
				<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" alt="削除" name="imgPatternDelete" class="<%=xClasses %>"
				 onclick="asPatternDelete(<% = apPatternListTbl(1, xIdx) %>);" />
			</td>
			<td class="cell_field" nowrap>
				<span style=""><% = apPatternListTbl(3, xIdx) %></span>
			</td>			
		</tr>
<%
		Next
	End If
%>
		</table>
	</div>

	<input type="hidden" id="hidStep" name="hidStep" value="1">
	<input type="hidden" id="hidDataType_Step1" name="hidDataType">
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" >
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" id="hidPatternShoriMode" name="hidPatternShoriMode" >
	<input type="hidden" id="hidCreateDate" name="hidCreateDate" value="<% = cfSetDatetime() %>">	
	
	
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>

<%
End Sub

Sub asCreatePatternHtml_2()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_2
'*	機能概要		: 在庫パターン設定(項目選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'*                  : Rev 23.8.17  No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************
Dim xDLPatternName		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_在庫DLﾊﾟﾀｰﾝ].[出力形式]
Dim xPressType			'[M_在庫DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xOutputHeader		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_在庫DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_在庫DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xRecipeKubun		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾚｼﾋﾟ展開区分]
Dim xViewName			'[M_在庫DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xManual				'[M_在庫DLﾊﾟﾀｰﾝ].[説明]
Dim xDetailColCd		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColSysType   '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[ｼｽﾃﾑ項目型]
Dim xDetailColFixType	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailColFixValue	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatKbn    '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ形式区分]
Dim xDetailConvertKbn   '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailFractionFlg  '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[端数処理表示ﾌﾗｸﾞ]
Dim xDetailFractionKeta '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[端数処理桁数]
Dim xDetailFractionKbn  '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[端数処理区分]

Dim xItemName           '[M_在庫DLﾊﾟﾀｰﾝ].[項目名]
Dim xDetailItemName     '置換後の[WM_在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]

Dim xIdx

	xDLPatternName		= apPatternInfoTbl(0, 0)
	xOutputType			= apPatternInfoTbl(1, 0)
	xPressType			= apPatternInfoTbl(2, 0)
	xOutputHeader		= apPatternInfoTbl(3, 0)
	xDLTarget			= apPatternInfoTbl(4, 0)
	xDLFileName			= apPatternInfoTbl(5, 0)
	xRecipeKubun		= apPatternInfoTbl(6, 0)
	xViewName			= apPatternInfoTbl(7, 0)
	xManual				= apPatternInfoTbl(8, 0)

	If xOutputType <> "2" And xOutputType <> "3" Then
		xOutputType = "1"
	End If
	
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>
<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(2)
%>

	<div class="clearfix" style="width: 780px; margin-bottom: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" style="margin:5px;" />
		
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
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" name="imgDetailConfig" alt="詳細設定" class="img_button right" style="margin:5px;" />
	</div>
	<div class="clearfix">
		<div id="divColmnList" class="left">
			<table id="tblColmnList" class="tbl_radius tbl_shadow tbl_border">
			<colgroup>
				<col width="300px" />
				<col width="39px" />
			</colgroup>
			<tr>
				<td class="cell_header cell_center" nowrap>項目名</td>
				<td class="cell_header cell_center" nowrap>追加</td>
			</tr>
<%
	If apColumnMotoListCnt > 0 Then
		For xIdx = 0 To UBound(apColumnMotoListTbl, 2)
%>
<%          xItemName = apColumnMotoListTbl(1, xIdx)
            If (apblnSakiireSakidashiExist) Then
                xItemName = Replace(xItemName,"月別総平均","先入先出法")
            End If
%>
			<tr>
				<td class="cell_field">
					<% = xItemName %>
                </td>
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_ADD %>" alt="追加" class="img_button" onclick="asjChoiceColumn(<% = xIdx %>);" />
					<input type="hidden" id="hidColFixType_<% = xIdx %>" value="<% = apColumnMotoListTbl(0, xIdx) %>"  />
					<input type="hidden" id="hidColName_<% = xIdx %>" value="<% = apColumnMotoListTbl(1, xIdx) %>"  />
					<input type="hidden" id="hidColType_<% = xIdx %>" value="<% = apColumnMotoListTbl(2, xIdx) %>"  />
					<input type="hidden" id="hidFormatTarget_<% = xIdx %>" value="<% = apColumnMotoListTbl(4, xIdx) %>"  />
					<input type="hidden" id="hidColLength_<% = xIdx %>" value="<% = apColumnMotoListTbl(5, xIdx) %>"  />
					<input type="hidden" id="hidColScale_<% = xIdx %>" value="<% = apColumnMotoListTbl(6, xIdx) %>"  />
					<input type="hidden" id="hidColHasuFlg_<% = xIdx %>" value="<% = apColumnMotoListTbl(7, xIdx) %>"  />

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
				<td class="cell_header cell_center" nowrap>項目順</td>
				<td class="cell_header cell_center" nowrap>項目名</td>
				<td class="cell_header cell_center" nowrap>選択</td>
			</tr>
<%
	If apPatternDetailListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternDetailListTbl, 2)
			xDetailColCd		= apPatternDetailListTbl(0, xIdx)
			xDetailWkOrder		= apPatternDetailListTbl(1, xIdx)
			xDetailHeadColName	= apPatternDetailListTbl(2, xIdx)
            xDetailViewColName	= apPatternDetailListTbl(3, xIdx)
            xDetailItemName     = apPatternDetailListTbl(3, xIdx)
            If (apblnSakiireSakidashiExist) Then
                xDetailItemName = Replace(xDetailViewColName,"月別総平均","先入先出法")
	        End If
			xDetailColType		= apPatternDetailListTbl(4, xIdx)
			xDetailColSysType	= apPatternDetailListTbl(5, xIdx)
			xDetailColFixType	= apPatternDetailListTbl(6, xIdx)
			xDetailColFixValue	= apPatternDetailListTbl(7, xIdx)
			xDetailColLength	= apPatternDetailListTbl(8, xIdx)
			xDetailColScale		= apPatternDetailListTbl(9, xIdx)
			xDetailFormat		= apPatternDetailListTbl(10, xIdx)
			xDetailIsSummary	= apPatternDetailListTbl(11, xIdx)
			xDetailFormatKbn    = apPatternDetailListTbl(12, xIdx)
			xDetailConvertKbn   = apPatternDetailListTbl(13, xIdx)
            xDetailFractionFlg  = apPatternDetailListTbl(14, xIdx)
            xDetailFractionKeta = apPatternDetailListTbl(15, xIdx)
			xDetailFractionKbn  = apPatternDetailListTbl(16, xIdx)			

%>
			<tr id="trPatternMeisai_<% = xIdx %>">
				<td class="cell_field cell_center">
					<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum3 txtOrder" maxlength="3"
					 value="<% = CInt(xDetailWkOrder) * 10 %>" />
				</td>
				<td class="cell_field">
					<% = xDetailItemName %>
				</td>
				<td class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button" onclick="asjDeletePatternMeisai(<% = xIdx %>);" />
					<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
					<input type="hidden" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" value="<% = xDetailHeadColName %>" />
					<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
<%			If xDetailViewColName <> "ダミー項目" Then %>
					<input type="hidden" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>" value="<% = xDetailIsSummary %>" />
<%			End If %>
					<input type="hidden" name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>" value="<% = xDetailColType %>" />
					<input type="hidden" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" value="<% = xDetailColLength %>" />
					<input type="hidden" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" value="<% = xDetailColScale %>" />
					<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
					<input type="hidden" name="hidFractionFlg_<% = xIdx %>" id="hidFractionFlg_<% = xIdx %>" value="<% = xDetailFractionFlg %>">
					<input type="hidden" name="hidFractionKeta_<% = xIdx %>" id="hidFractionKeta_<% = xIdx %>" value="<% = xDetailFractionKeta %>">
					<input type="hidden" name="hidFractionKbn_<% = xIdx %>" id="hidFractionKbn_<% = xIdx %>" value="<% = xDetailFractionKbn %>">
<%			If Not(IsNull(xDetailColFixValue)) Then %>
					<input type="hidden" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" value="<% = xDetailColFixValue %>" />
<%			End If %>

					<input type="hidden" name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" value="<% = xDetailFormat %>" />
					<input type="hidden" name="selConvertKbn_<% = xIdx %>" id="selConvertKbn_<% = xIdx %>" value="<% = xDetailConvertKbn %>" />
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
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" style="margin:5px;" />
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" name="imgDetailConfig" alt="詳細設定" class="img_button right" style="margin:5px;" />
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
			<input type="hidden" class="hidColLength" value="" />
			<input type="hidden" class="hidColScale" value="" />
			<input type="hidden" class="hidColHasuFlg" value="" />
		</td>
	</tr>
	</tbody>
	</table>

	<input type="hidden" id="hidStep"       name="hidStep"      value="2">
	<input type="hidden" id="hidDataType"   name="hidDataType"  value="<% =Request("hidDataType") %>">
	<input type="hidden" id="hidPatternShoriMode" name="hidPatternShoriMode" value="<%=Request("hidPatternShoriMode") %>">
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" >
	<input type="hidden" id="hidCreateDate" name="hidCreateDate"  value="<% = Request("hidCreateDate") %>" >

	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="rdoPressType" value="<% = xPressType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="rdoDLTarget" value="<% = xDLTarget %>">
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="rdoRecipe" value="<% = xRecipeKubun %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="txtManual" value="<% = xManual %>">
	<input type="hidden" name="hidDLOutput" value="<% = Request("hidDLOutput") %>">
	<input type="hidden" name="hidBackFlg" value="0">	
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub


Sub asCreatePatternHtml_3()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_3
'*	機能概要		: 在庫パターン設定(詳細設定画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'*                  : Rev 23.8.17  No.28  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************
Dim xDLPatternName		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_在庫DLﾊﾟﾀｰﾝ].[出力形式]
Dim xPressType			'[M_在庫DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xOutputHeader		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_在庫DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_在庫DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xRecipeKubun		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾚｼﾋﾟ展開区分]
Dim xViewName			'[M_在庫DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xDataMode           '[M_在庫DLﾊﾟﾀｰﾝ].[ﾃﾞｰﾀ種別]
Dim xDetailColCd		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColSysType	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[ｼｽﾃﾑ項目型]
Dim xDetailColFixType	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailColFixValue	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_在庫DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatKbn    '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ形式区分]
Dim xDetailConvertKbn   '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailFractionFlg  '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[端数処理表示ﾌﾗｸﾞ]
Dim xDetailFractionKeta '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[端数処理桁数]
Dim xDetailFractionKbn  '[WM_在庫DLﾊﾟﾀｰﾝ詳細].[端数処理区分]

Dim xDetailItemName     '置換後の[WM_在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]

Dim xIdx
Dim xIdx2
	xDLPatternName		= Request("txtDLPatternName")
	xOutputType			= Request("rdoOutputType")
	xPressType			= Request("rdoPressType")
	xOutputHeader		= Request("chkOutputHeader")
	xDLTarget			= Request("rdoDLTarget")
	xDLFileName			= Request("txtDLFileName")
	xRecipeKubun		= Request("rdoRecipe")
	xViewName			= Request("hidViewName")
	xDataMode           = Request("hidDataType")
	
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(3)
%>

	<div class="clearfix" style="width: 780px; margin-bottom: 10px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" />
		<%If Trim(Session("wk_ComType")) = CON_TENPO Then %>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION %>" name="imgChushutsu" alt="抽出条件設定" class="img_button right"/>
		<%Else %>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_TASK %>" name="imgOutputConfig" alt="定期出力設定" class="img_button right" />
		<%End If %>
	</div>
	<div id="divPatternInfo" class="clearfix" style="width: 850px">
		<input type="hidden" name="hidViewName" value="<% = xViewName %>">
		<table id="tblPatternInfo" class="tbl_radius tbl_shadow tbl_border left">
		<colgroup>
			<col width="100px" />
			<col width="160px" />
			<col width="110px" />
			<col width="110px" />
			<col width="300px" />
		</colgroup>
		<%If Not(CInt(xDataMode) = P_CON_DATA_MODE_ZAIKO Or CInt(xDataMode) = P_CON_DATA_MODE_TANAOROSHI) Then %>
		<tr>
		    <td class="cell_header">レシピ展開</td>
		    <td class="cell_field" colspan="4">
		        <%If CInt(xDataMode) <> P_CON_DATA_MODE_URIAGE Then %>
		        <label><input type="radio" name="rdoRecipe" value="<%=P_CON_RECIPE_KBN_OFF %>" <% = cfCompareToChecked(xRecipeKubun, P_CON_RECIPE_KBN_OFF) %> />展開しない</label>
		        <label><input type="radio" name="rdoRecipe" value="<%=P_CON_RECIPE_KBN_ON %>" <% = cfCompareToChecked(xRecipeKubun, P_CON_RECIPE_KBN_ON) %> />展開する</label>
		        <%Else %>
		        <label><input type="radio" name="rdoRecipe" value="<%=P_CON_RECIPE_KBN_ON %>" <% = cfCompareToChecked(xRecipeKubun, P_CON_RECIPE_KBN_ON) %> />展開する</label>
		        <%End If %>
		        <label><input type="radio" name="rdoRecipe" value="<%=P_CON_RECIPE_KBN_ON_ALL %>" <% = cfCompareToChecked(xRecipeKubun, P_CON_RECIPE_KBN_ON_ALL) %> />展開する(自動生産半製品を展開)</label>
		    </td>
		</tr>
		<%End If %>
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
			<td class="cell_header">ダウンロードパターン名</td>
			<td class="cell_field">
				<input type="text" name="txtDLPatternName" id="txtDLPatternName" class="txt_100per" maxlength="30" value="<% = xDLPatternName %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header">ダウンロードファイル名</td>
			<td class="cell_field">
				<input type="text" name="txtDLFileName" id="txtDLFileName" class="txt_100per" maxlength="50" value="<% = xDLFileName %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header">圧縮形式</td>
			<td class="cell_field" colspan="4">
				<label><input type="radio" name="rdoPressType" value="<%=P_CON_PRESS_CAB %>" <% = cfCompareToChecked(xPressType, P_CON_PRESS_CAB) %> />CAB形式</label>
				<label style="display:none;"><input type="radio" name="rdoPressType" value="<%=P_CON_PRESS_ZIP %>" <% = cfCompareToChecked(xPressType, P_CON_PRESS_ZIP) %> />ZIP形式</label>
				<label><input type="radio" name="rdoPressType" value="<%=P_CON_PRESS_OFF %>" <% = cfCompareToChecked(xPressType, P_CON_PRESS_OFF) %> />非圧縮</label>
			</td>		
		</tr>
<%	If apstrComType = CON_SV Then %>
		<input type="hidden" name="rdoDLTarget" value="2">
<%	Else %>
		<tr>
			<td class="cell_header">対象ユーザ</td>
			<td class="cell_field" colspan="4">
				<%	If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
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
        <tr>
			<td class="cell_header">説明</td>
			<td class="cell_field" colspan="4">
				<input type="text" name="txtManual" id="txtManual" class="txt_100per" maxlength="100" value="<% = Request("txtManual") %>"/>
			</td>	        
        </tr>
		</table>
	</div>
	<div id="divMeisaiBlock" style="width:1400px;">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<colgroup>
			<col width="39px" />
			<col width="170px" />
			<col width="150px" />
			<col width="52px" />
			<col width="30px" />
			<col width="60px" />
			<col width="60px" />
			<col width="120px" />
			<col width="90px" />
			<col width="160px" />
			<col width="100px" />
			<col width="26px" />
		</colgroup>
		<tr>
			<td class="cell_header cell_center" nowrap>項目順</td>
			<td class="cell_header cell_center" nowrap>ヘッダ項目名</td>
			<td class="cell_header cell_center" nowrap>項目名</td>
			<td class="cell_header cell_center" nowrap>変換区分</td>
			<td class="cell_header cell_center" nowrap>集計</td>
			<td class="cell_header cell_center" nowrap>型</td>
			<td class="cell_header cell_center" nowrap>桁・小数</td>
			<td class="cell_header cell_center" nowrap>小数点以下端数処理</td>
			<td class="cell_header cell_center" nowrap>固定出力区分</td>
			<td class="cell_header cell_center" nowrap>固定値</td>
			<td class="cell_header cell_center" nowrap>フォーマット</td>
			<td class="cell_header cell_center" nowrap>選択</td>
		</tr>
<%
	If apPatternDetailListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternDetailListTbl, 2)
			xDetailColCd		= apPatternDetailListTbl(0, xIdx)
			xDetailWkOrder		= apPatternDetailListTbl(1, xIdx)
			xDetailHeadColName	= apPatternDetailListTbl(2, xIdx)
            xDetailViewColName	= apPatternDetailListTbl(3, xIdx)
            xDetailItemName  	= apPatternDetailListTbl(3, xIdx)
            If (apblnSakiireSakidashiExist) Then
                xDetailItemName = Replace(xDetailViewColName,"月別総平均","先入先出法")
            End If
			xDetailColType		= apPatternDetailListTbl(4, xIdx)
			xDetailColSysType	= apPatternDetailListTbl(5, xIdx)
			xDetailColFixType	= apPatternDetailListTbl(6, xIdx)
			xDetailColFixValue	= apPatternDetailListTbl(7, xIdx)
			xDetailColLength	= apPatternDetailListTbl(8, xIdx)
			xDetailColScale		= apPatternDetailListTbl(9, xIdx)
			xDetailFormat		= apPatternDetailListTbl(10, xIdx)
			xDetailIsSummary	= apPatternDetailListTbl(11, xIdx)
			xDetailFormatKbn    = apPatternDetailListTbl(12, xIdx)
			xDetailConvertKbn   = apPatternDetailListTbl(13, xIdx)
            xDetailFractionFlg  = apPatternDetailListTbl(14, xIdx)
            xDetailFractionKeta = apPatternDetailListTbl(15, xIdx)
			xDetailFractionKbn  = apPatternDetailListTbl(16, xIdx)			
			If CInt(xDetailColLength) = 0 Then
				xDetailColLength = NULL
			End if
			If CInt(xDetailColScale) = 0 Then
				xDetailColScale = NULL
			End if

			xDetailFormat = cfNullToDefault(xDetailFormat, "0")
%>
		<tr id="trPatternMeisai_<% = xIdx %>" nowrap>
			<td class="cell_field cell_center">
				<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
				<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailWkOrder %>" />
			</td>
			<td class="cell_field" nowrap>
				<input type="text" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailHeadColName %>" />
			</td>
			<td class="cell_field" nowrap>
				<% = xDetailItemName %>
				<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
			</td>
			<td class="cell_field" nowrap>
<%			If CInt(xDetailColFixType) = 0 Then %>
                <select name="selConvertKbn_<% = xIdx %>">
                <% Call csMakeTblList2(apConvertKbnListTbl, apConvertKbnListCnt, 0, 1, xDetailConvertKbn, "") %>
                </select>
<%			Else %>
				&nbsp;
<%			End If %>
			</td>
			<td class="cell_field" nowrap>
<%          If CInt(xDetailColSysType) = 0 Then %>			
				<label id="lblIsSummary_<% = xIdx %>">
					<input type="checkbox" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>" value="1" <% = cfCompareToChecked(xDetailIsSummary, 1) %> />
				</label>
<%          End If %>	
			</td>
			<td class="cell_field cell_center" nowrap>
				<select name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>">
<%				If CInt(xDetailColSysType) = 0 Then %>
					<option value="0" <% = cfCompareToSelected(xDetailColType, 0) %>>数値</option>
<%				End If %>						
					<option value="1" <% = cfCompareToSelected(xDetailColType, 1) %>>文字列</option>
				</select>
			</td>
			<td class="cell_field cell_center" nowrap>
				<input type="text" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailColLength %>" />
				<input type="text" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" class="txtNum1" maxlength="1"
				 value="<% = xDetailColScale %>" onblur="asChangeScale(<% = xIdx %>)"/>
			</td>
			<td class="cell_field" nowrap>
			    <input type="hidden" name="hidFractionFlg_<% = xIdx %>" id="hidFractionFlg_<% = xIdx %>" value="<%= xDetailFractionFlg %>">
<%			If CInt(xDetailFractionFlg) = 1 Then %>
				<select name="hidFractionKeta_<% = xIdx %>" id="hidFractionKeta_<% = xIdx %>">
					<option value="0" <% = cfCompareToSelected(xDetailFractionKeta, 0) %>></option>
					<option value="1" <% = cfCompareToSelected(xDetailFractionKeta, 1) %>>第一位</option>
					<option value="2" <% = cfCompareToSelected(xDetailFractionKeta, 2) %>>第二位</option>
					<option value="3" <% = cfCompareToSelected(xDetailFractionKeta, 3) %>>第三位</option>
					<option value="4" <% = cfCompareToSelected(xDetailFractionKeta, 4) %>>第四位</option>
					<option value="5" <% = cfCompareToSelected(xDetailFractionKeta, 5) %>>第五位</option>
				</select>
				<select name="hidFractionKbn_<% = xIdx %>" id="hidFractionKbn_<% = xIdx %>">
					<option value="0" <% = cfCompareToSelected(xDetailFractionKbn, 0) %>></option>
					<option value="1" <% = cfCompareToSelected(xDetailFractionKbn, 1) %>>切り上げ</option>
					<option value="2" <% = cfCompareToSelected(xDetailFractionKbn, 2) %>>四捨五入</option>
					<option value="3" <% = cfCompareToSelected(xDetailFractionKbn, 3) %>>切り捨て</option>
				</select>				
<%			End If %>
			</td>
			<td class="cell_field" nowrap>
<%          If xDetailViewColName <> "ダミー項目" Then %>	
				<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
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
			<td class="cell_field" nowrap>
<%          If xDetailViewColName <> "ダミー項目" Then %>	
				&nbsp;
<%			Else %>
				<input type="text" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailColFixValue %>" />
<%			End If %>
			</td>
			<td class="cell_field" nowrap>
				<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatKbn %>" />
<%			Select Case CInt(xDetailFormatKbn) %>
<%			Case 2 %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList3(apFormatTextList2Tbl, apFormatTextList2Cnt, 0, 1, CStr(xDetailFormat), "0", "変換なし") %>
				</select>
<%			Case 4 %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList3(apFormatTextList4Tbl, apFormatTextList4Cnt, 0, 1, CStr(xDetailFormat), "0", "変換なし") %>
				</select>
<%			Case 5 %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" class="sel_100per">
					<% Call csMakeTblList3(apFormatTextList5Tbl, apFormatTextList5Cnt, 0, 1, CStr(xDetailFormat), "0", "変換なし") %>
				</select>			
<%			Case Else %>
				&nbsp;
<%			End Select %>
			</td>
			<td class="cell_field cell_button" nowrap>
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
	<div class="clearfix" style="width: 780px; margin-bottom: 10px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" />
		<%If Trim(Session("wk_ComType")) = CON_TENPO Then %>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION %>" name="imgChushutsu" alt="抽出条件設定" class="img_button right"/>
		<%Else %>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_TASK %>" name="imgOutputConfig" alt="定期出力設定" class="img_button right" />
		<%End If %>
	</div>

	<input type="hidden" name="hidStep" value="3">
	<input type="hidden" name="hidPatternShoriMode" value="<% = Request("hidPatternShoriMode") %>">
	<input type="hidden" name="hidDataType" value="<% = Request("hidDataType") %>">
	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidCreateDate" value="<% = apstrCreateDate %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidOutputConfigListCnt" id="hidOutputConfigListCnt" value="<% = apOutputConfigListFlg %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="hidDLOutput" value="<% = Request("rdoDLOutput") %>">
	<input type="hidden" name="hidBackFlg" value="0">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub

Sub asCreatePatternHtml_4()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_4
'*	機能概要		: 在庫パターン設定(定期出力設定)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
Dim xDLPatternName		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_在庫DLﾊﾟﾀｰﾝ].[出力形式]
Dim xPressType			'[M_在庫DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xOutputHeader		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_在庫DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_在庫DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xRecipeKubun		'[M_在庫DLﾊﾟﾀｰﾝ].[ﾚｼﾋﾟ区分]
Dim xViewName			'[M_在庫DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xDataMode           '[M_在庫DLﾊﾟﾀｰﾝ].[ﾃﾞｰﾀ種別]

Dim xConfigOutputSpan   '[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[出力間隔区分]
Dim xConfigOutputDate   '[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[毎月出力日]
Dim xConfigOutputWeekDate'[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[毎週出力曜日]
Dim xConfigOutputTime   '[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[出力時間]
Dim xConfigOutputTarget '[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[出力対象区分]
Dim xConfigOutputTargetDate'[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[出力対象開始日]
Dim xConfigAppendDateFlg'[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[ファイル名日付付加フラグ]
Dim xConfigOutputKbn    '[WM_在庫DLﾊﾟﾀｰﾝ定期出力設定].[空ファイル作成フラグ]
Dim xDLOutput

Dim xIdx
Dim xYear
Dim xMonth
Dim xDay

	xDLPatternName		= Request("txtDLPatternName")
	xOutputType			= Request("rdoOutputType")
	xPressType			= Request("rdoPressType")
	xOutputHeader		= Request("chkOutputHeader")
	xDLTarget			= Request("rdoDLTarget")
	xDLFileName			= Request("txtDLFileName")
	xRecipeKubun		= Request("rdoRecipe")
	xViewName			= Request("hidViewName")
	xDataMode           = Request("hidDataType")

	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If

	If apOutputConfigListFlg <> 0 Then
		'保存データ取得
		xConfigOutputSpan		= apOutputConfigListTbl(0,0)
		xConfigOutputDate		= cfNullToDefault(apOutputConfigListTbl(1,0),"")
		xConfigOutputWeekDate	= cfNullToDefault(apOutputConfigListTbl(2,0),"")
		xConfigOutputTime		= apOutputConfigListTbl(3,0)
		xConfigOutputTarget		= apOutputConfigListTbl(4,0)
		xConfigOutputTargetDate	= apOutputConfigListTbl(5,0)
		If Cint(Request("hidDataType")) = P_CON_DATA_MODE_ZAIKO Then
			xYear					= Left(apOutputConfigListTbl(5,0),4)
			xMonth					= Right(apOutputConfigListTbl(5,0),2)
		Else
			xYear					= Year(apOutputConfigListTbl(5,0))
			xMonth					= Month(apOutputConfigListTbl(5,0))
			xDay					= Day(apOutputConfigListTbl(5,0))		
		End If
		xConfigAppendDateFlg	= apOutputConfigListTbl(6,0)
		xConfigOutputKbn		= apOutputConfigListTbl(7,0)
		xDLOutput				= cfNullToDefault(Request("hidDLOutput"),"1")
	Else
		'初期データ取得
		xConfigOutputSpan		= 3
		xConfigOutputDate		= 0
		xConfigOutputWeekDate	= 0
		xConfigOutputTime		= 0
		xConfigOutputTarget		= 0
		xConfigOutputTargetDate	= Request("hidCreateDate")
		xYear					= Year(Request("hidCreateDate"))
		xMonth  				= Month(Request("hidCreateDate"))
		xDay					= Day(Request("hidCreateDate"))		
		xConfigAppendDateFlg	= 1
		xConfigOutputKbn		= 0
		xDLOutput				= 0
	End If
%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(4)
%>

	<div class="clearfix" style="width: 780px; margin-bottom: 10px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" />
        <table class="tbl_radius tbl_shadow tbl_border left" style="margin-left: 120px;">
		    <colgroup>
			    <col width="100px" />
			    <col width="200px" />
		    </colgroup>        
            <tr>
                <td class="cell_header">
                    定期出力
                </td>
                <td class="cell_field">
				    <label><input type="radio" name="rdoDLOutput" value="0" <% =cfCompareToChecked(0,xDLOutput)%>/>実施しない</label>
				    <label><input type="radio" name="rdoDLOutput" value="1" <% =cfCompareToChecked(1,xDLOutput)%>/>実施する</label>                    
                </td>
            </tr>
        </table>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION %>" name="imgChushutsu" alt="抽出条件設定" class="img_button right" />
	</div>

    <div>
        <table class="tbl_radius tbl_shadow tbl_border left" style="width: 800px;">
		    <colgroup>
			    <col width="100px" />
			    <col width="300px" />
			    <col width="100px" />
			    <col width="300px" />			    
		    </colgroup>        
            <tr>
				<td class="cell_header">
					出力間隔
				</td>
				<td class="cell_field">
					<label><input type="radio" name="rdoOutputSpan" value="1" <% =cfCompareToChecked(1,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%> />毎月</label>
					<select id="selOutputSpan_Date" name="selOutputSpan_Date" <% =afCompareToDisabled(2,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(3,xConfigOutputSpan)%>>
						<option value="-1" ></option>
<%				    For xIdx = 1 To 28%>
						<option value="<% = xIdx %>" <% =cfCompareToSelected(xIdx,xConfigOutputDate)%>><% = xIdx%></option>
<%				    Next%>
                        <option value="99" <% =cfCompareToSelected(99,xConfigOutputDate)%>>末</option>			
					</select>日
					<br />
					<label><input type="radio" name="rdoOutputSpan" value="2" <% =cfCompareToChecked(2,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>毎週</label>
					<select id="selOutputSpan_WeekDate" name="selOutputSpan_WeekDate" <% =afCompareToDisabled(1,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(3,xConfigOutputSpan)%>>
						<option value="0"></option>
						<option value="1" <% =cfCompareToSelected(1,xConfigOutputWeekDate)%>>日</option>						
						<option value="2" <% =cfCompareToSelected(2,xConfigOutputWeekDate)%>>月</option>
						<option value="3" <% =cfCompareToSelected(3,xConfigOutputWeekDate)%>>火</option>
						<option value="4" <% =cfCompareToSelected(4,xConfigOutputWeekDate)%>>水</option>
						<option value="5" <% =cfCompareToSelected(5,xConfigOutputWeekDate)%>>木</option>
						<option value="6" <% =cfCompareToSelected(6,xConfigOutputWeekDate)%>>金</option>
						<option value="7" <% =cfCompareToSelected(7,xConfigOutputWeekDate)%>>土</option>
					</select>曜日
					<br />
					<label><input type="radio" name="rdoOutputSpan" value="3" <% =cfCompareToChecked(3,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>毎日</label>
					<br />
				</td>
				<td class="cell_header">
					出力時間
				</td>
				<td class="cell_field">
					<select id="selOutputTime_H" name="selOutputTime_H" <% =afCompareToDisabled(0,xDLOutput)%>>
					    <option value="-1"></option>
<%				    For xIdx = 0 To 23%>
						<%If xIdx < 10 Then%>
							<%If xIdx <> 6 Then %>
							<option value="<% = "0" & xIdx %>" <% =cfCompareToSelected("0" & xIdx,Left(xConfigOutputTime,2))%>><% = xIdx%></option>
							<%End If %>
						<%Else %>
						<option value="<% = xIdx %>" <% =cfCompareToSelected(xIdx,Left(xConfigOutputTime,2))%>><% = xIdx%></option>
						<%End If %>
<%				    Next%>
					</select>：
					<select id="selOutputTime_M" name="selOutputTime_M" <% =afCompareToDisabled(0,xDLOutput)%>>
						<option value="-1"></option>
						<option value="00" <% =cfCompareToSelected("00",Right(xConfigOutputTime,2))%>>00</option>
						<option value="30" <% =cfCompareToSelected("30",Right(xConfigOutputTime,2))%>>30</option>
					</select>
				</td>
						
			</tr>
			<tr>
				<td class="cell_header">
					出力対象
				</td>
				<td class="cell_field" colspan="3">
					<label id="lblOutputTarget_1"><input type="radio" id="rdoOutputTarget_1" name="rdoOutputTarget" value="1" <% =cfCompareToChecked(1,xConfigOutputTarget)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>前回定期出力以降に追加・更新されたデータを出力</label><br />
					<label id="lblOutputTarget_2"><input type="radio" id="rdoOutputTarget_2" name="rdoOutputTarget" value="2" <% =cfCompareToChecked(2,xConfigOutputTarget)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>在庫締完了直後の定期出力時、締対象月度分のデータを一括で出力</label>  					
				</td>                
			</tr>
			<tr>
				<td class="cell_header">
					<%If Cint(Request("hidDataType")) <> P_CON_DATA_MODE_ZAIKO Then %>
					<label>出力対象日</label>
					<%Else %>
					<label>出力対象年月</label>
					<%End If %>
				</td>
				<td class="cell_field" colspan="3">
			        <select id="idSelYear_From" name="selYear_From"  style="HEIGHT: 20px; WIDTH: 65px" <% =afCompareToDisabled(0,xDLOutput)%>>
			            <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
			        </select>
				    年
				    <% '--- 月 %>
				    <select id="idSelMonth_From" name="selMonth_From" style="HEIGHT: 20px; WIDTH: 50px" <% =afCompareToDisabled(0,xDLOutput)%>>
					    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				    </select>
				    月
				    <%If Cint(Request("hidDataType")) <> P_CON_DATA_MODE_ZAIKO Then %>
				    <% '--- 日 %>
				    <select id="idSelDay_From" name="selDay_From" style="HEIGHT: 20px; WIDTH: 50px" <% =afCompareToDisabled(0,xDLOutput)%>>
					    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				    </select>	
				    日
				    <%End If %>
				    <label>以降のデータのみ出力</label>								
				</td>                
			</tr>
			<tr>
				<td class="cell_header" rowspan="2">
					動作区分
				</td>
				<td class="cell_field" colspan="3">
				    出力データが無い場合に空ファイルを作成するか
				    <label>：</label>
					<label><input type="radio" name="rdoEmptyFileKbn" value="1" <% =cfCompareToChecked(1,xConfigOutputKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>作成する</label>
					<label><input type="radio" name="rdoEmptyFileKbn" value="0" <% =cfCompareToChecked(0,xConfigOutputKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>作成しない</label>  					
				</td>      			
			</tr>
			<tr>
				<td class="cell_field" colspan="3">
				    出力ファイル名に処理実行日付を含めるか
				    <label>：</label>
					<label><input type="radio" name="rdoFileConfig" value="1" <% =cfCompareToChecked(1,xConfigAppendDateFlg)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>含める</label>
					<label><input type="radio" name="rdoFileConfig" value="0" <% =cfCompareToChecked(0,xConfigAppendDateFlg)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>含めない</label>  					
				</td>     			
			</tr>
        </table>    
    
    </div>

	<input type="hidden" id="hidStep"       name="hidStep"      value="4">
	<input type="hidden" id="hidDataType"   name="hidDataType"  value="<% = Request("hidDataType") %>">
	<input type="hidden" id="hidPatternShoriMode" name="hidPatternShoriMode" value="<% = Request("hidPatternShoriMode") %>">
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" >
	<input type="hidden" id="hidCreateDate" name="hidCreateDate"  value="<% = Request("hidCreateDate") %>" >

	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="rdoPressType" value="<% = xPressType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="rdoDLTarget" value="<% = xDLTarget %>">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">	
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="rdoRecipe" value="<% = xRecipeKubun %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="txtManual" value="<% = Request("txtManual") %>">
	<input type="hidden" name="hidDLTargetDate" id="hidDLTargetDate" value="<% = xConfigOutputTargetDate %>">
	<input type="hidden" name="hidBackFlg" value="0">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>	
<%	
End Sub

Sub asCreatePatternHtml_5()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_5
'*	機能概要		: 在庫パターン設定(抽出条件設定)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
Dim xIdx
	apintDataType = CInt(Request("hidDataType"))
%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(5)
%>

	<div class="clearfix" style="width: 690px; margin-bottom: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" />
	</div>

    <div style="width: 800px">

	
	<input type="hidden" name="hidStep" value="5">
	<input type="hidden" name="hidPatternShoriMode" value="<% = Request("hidPatternShoriMode") %>">	
	<input type="hidden" name="hidCreateDate" value="<% = Request("hidCreateDate") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="rdoOutputType" value="<% = Request("rdoOutputType") %>">
	<input type="hidden" name="rdoPressType" value="<% = Request("rdoPressType") %>">
	<input type="hidden" name="chkOutputHeader" value="<% = Request("chkOutputHeader") %>">
	<input type="hidden" name="rdoDLTarget" value="<% = Request("rdoDLTarget") %>">
	<input type="hidden" name="txtDLPatternName" value="<% = Request("txtDLPatternName") %>">	
	<input type="hidden" name="txtDLFileName" value="<% = Request("txtDLFileName") %>">
	<input type="hidden" name="rdoRecipe" value="<% = Request("rdoRecipe") %>">
	<input type="hidden" name="hidViewName" value="<% = Request("hidViewName") %>">	
	<input type="hidden" name="txtManual" value="<% = Request("txtManual") %>">
	<input type="hidden" name="hidDLOutput" value="<% = Request("rdoDLOutput") %>">
	<input type="hidden" name="hidBackFlg" value="0">
	<input type="hidden" name="hidResetFlg" value="0">
	
<%
    Call asCreateChushutsuConfigHtml(P_CON_DISPLAY_PERIOD_OFF)
    
%>
    </div>

</form>	

<%	
End Sub

Sub asCreateHtml_StepStatus(ByVal vCurrentStep)
'************************************************************************
'*	関数名			: Sub asCreateHtml_StepStatus
'*	機能概要		: 在庫パターン設定(定期出力設定)の処理画面作成
'*	引数			: vCurrentStep : 現在のステップ
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>

	<div class="div_sub_title clearfix" style="width:1100px">
		<div class="div_sub_title_item">
			<img src="<% = cfIIF(vCurrentStep=1, G_CON_IMG_ICON_STEP1_ON, G_CON_IMG_ICON_STEP1_OFF) %>" alt="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = cfIIF(vCurrentStep=2, G_CON_IMG_ICON_STEP2_ON, G_CON_IMG_ICON_STEP2_OFF) %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = cfIIF(vCurrentStep=3, G_CON_IMG_ICON_STEP3_ON, G_CON_IMG_ICON_STEP3_OFF) %>" alt="ステップ３：詳細設定" />
		</div>
		<%If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
		<div class="div_sub_title_item">
			<img src="<% = cfIIF(vCurrentStep=4, G_CON_IMG_ICON_STEP4_ON, G_CON_IMG_ICON_STEP4_OFF) %>" alt="ステップ４：定期出力設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = cfIIF(vCurrentStep=5, G_CON_IMG_ICON_STEP5_ON, G_CON_IMG_ICON_STEP5_OFF) %>" alt="ステップ５：抽出条件設定" />
		</div>		
		<%Else %>
		<div class="div_sub_title_item">
			<img src="<% = cfIIF(vCurrentStep=5, P_CON_IMG_ICON_STEP4_TENPO_ON, P_CON_IMG_ICON_STEP4_TENPO_OFF) %>" alt="ステップ４：抽出条件設定" />
		</div>		
		<%End If %>

	</div>

<%
End Sub
%>