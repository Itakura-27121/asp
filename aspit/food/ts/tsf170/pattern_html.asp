<!-- pattern_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Pattern(ByVal vStep)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern()
'*  機能概要    : パターン設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 17.8.22   No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 吉村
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

<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 800px;">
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
End Sub

Sub asCreatePatternHtml_1()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_1
'*	機能概要		: 仕入実績パターン設定(パターン選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xIdx
Dim xTrClasses
Dim xClasses
Dim xGroupKey
Dim xUseDLFlg
	xGroupKey = -99999
	
	If apstrMessage <> "" Then
		If apstrMessage = MSG_ERR001 Then
			Call asMake_MessageHtml(apstrMessage)
			Exit Sub
		Else
			Call asMake_MessageHtml_Height(apstrMessage, "40px")
		End If
	End If

%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(1)
%>
	
	<div id="divMeisaiBlock" style="width:100%;">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" >

		<tr>
			<td class="cell_header cell_center" style="width:150px;" nowrap>パターン名</td>
			<td class="cell_header cell_center" style="width:200px;" nowrap>出力形式</td>
			<td class="cell_header cell_center" style="width:182px;" nowrap>操作</td>
			<td class="cell_header cell_center" style="width:200px;" nowrap>説明</td>
			<td class="cell_header cell_center" style="width:45px;" nowrap>DL使用</td>
		</tr>
<%
	For xIdx = 0 To apPatternListCnt - 1
		If CLng(apPatternListTbl(4, xIdx)) = 0 And CLng(apPatternListTbl(5, xIdx)) = 0 Then
			If xGroupKey = -99999 Then
				xGroupKey = CLng(apPatternListTbl(1, xIdx))
				xTrClasses = "nodisp group_1"
%>
		<tr>
			<td class="cell_field2" colspan="5">
				<div class="divCellBlockButton" onclick="asjToggleTree(1)">
					<img src="<% = G_CON_IMG_ICON_TREE_CLOSE %>" class="img_tree_icon group_1 img_button"
						/><img src="<% = G_CON_IMG_ICON_TREE_OPEN %>" class="img_tree_icon group_1 img_button img_nodisp" />
					<span style="vertical-align: 8px;"><% = "ASPIT基本パターン" %></span>
				</div>
			</td>
		</tr>
<%				End If
		End If
		If apPatternListTbl(0, xIdx) = apstrLogonUserId And CLng(apPatternListTbl(4, xIdx)) <> 0 Then
			'ﾛｸﾞｵﾝﾕｰｻﾞIDが一致している時
			xClasses = "img_button"
		Else
			xClasses = "img_button img_hidden"
		End If
		If apPatternListTbl(7, xIdx) = "0" Then
			xUseDLFlg = True
		Else
			xUseDLFlg = False
		End If
%>
	<tr class="<%=xTrClasses %>">
		<td class="cell_field" nowrap>
			<span><% = apPatternListTbl(2, xIdx) %></span>
		</td>
		<td class="cell_field"  nowrap>
			<div class="patternText"><% = apPatternListTbl(6, xIdx) %></div>
		</td>
		<td class="cell_field cell_button" nowrap>
			<img src="<% = G_CON_IMG_BTN_SUB_EDIT %>" alt="編集" name="imgPatternEdit" class="<%=xClasses %>"
				onclick="asPatternEdit(<% = apPatternListTbl(1, xIdx) %>);" />
			<img src="<% = G_CON_IMG_BTN_SUB_COPY %>" alt="複写" name="imgPatternCopy" class="img_button"
				onclick="asPatternCopy(<% = apPatternListTbl(1, xIdx) %>);" />
			<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" alt="削除" name="imgPatternDelete" class="<%=xClasses %>"
				onclick="asPatternDelete(<% = apPatternListTbl(1, xIdx) %>,<% = xIdx %>);" />
		</td>
		<td class="cell_field" nowrap>
			<span><% = apPatternListTbl(3, xIdx) %></span>
		</td>			
		<td class="cell_field cell_center" nowrap>
			<input type="checkbox" id="chkUseDownload_<% = xIdx %>" name="chkUseDownload_<% = xIdx %>" value="1" <% = cfIIf(apPatternListTbl(8,xIdx) = "1","disabled",cfCompareToChecked(xUseDLFlg, True)) %> />
			<input type="hidden" id="hidPatternCd_<% = xIdx %>" name="hidPatternCd_<% = xIdx %>" value="<% = apPatternListTbl(1, xIdx) %>"/>
		</td>
	</tr>
<%
	Next

%>
		</table>
	</div>

	<input type="hidden" id="hidStep" name="hidStep" value="1">

	<input type="hidden" id="hidShoriMode" name="hidShoriMode" >
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" id="hidPatternShoriMode" name="hidPatternShoriMode" >
	<input type="hidden" id="hidSessionId" name="hidSessionId" value="<% = Session.SessionId %>">
	<input type="hidden" id="hidCreateDate" name="hidCreateDate" value="<% = cfSetDatetime() %>">	
	<input type="hidden" id="hidPatternListCnt" name="hidPatternListCnt" value="<% = apPatternListCnt %>" />
	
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
'*	機能概要		: 仕入実績パターン設定(項目選択画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'*					: Rev 15.4.15  本部単価,納品先,自社管理項目ﾌﾗｸﾞ追加 by 末永
'*				    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'*                  : Rev 19.7.24  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 藤本
'************************************************************************
Dim xDLPatternName		'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_仕入実績DLﾊﾟﾀｰﾝ].[出力形式]
Dim xPressType			'[M_仕入実績DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xOutputHeader		'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_仕入実績DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_仕入実績DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_仕入実績DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xManual				'[M_仕入実績DLﾊﾟﾀｰﾝ].[説明]
Dim xExistHeaderData	'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]
Dim xUseDownload		'[WM_仕入実績DLﾊﾟﾀｰﾝ].[DL使用設定ﾌﾗｸﾞ]
Dim xDetailColCd		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColSysType   '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ｼｽﾃﾑ項目型]
Dim xDetailColFixType	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailColFixValue	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatKbn    '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ形式区分]
Dim xDetailConvertKbn   '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailFractionFlg  '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[端数処理表示ﾌﾗｸﾞ]
Dim xDetailFractionKeta '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[端数処理桁数]
Dim xDetailFractionKbn  '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[端数処理区分]
Dim xDetailIsHeaderData	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分]
Dim xDetailHonbuTankaFlg'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[本部単価ﾌﾗｸﾞ]
Dim xDetailJishaKanriFlg'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[自社管理項目ﾌﾗｸﾞ]
Dim xDetailNohinsakiFlg	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[納品先項目ﾌﾗｸﾞ]
Dim xHeaderData	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分]と対応
Dim xIdx
Dim xClassName
Dim xFieldClass
Dim xExistHonbuTankaFlg
	xExistHonbuTankaFlg = 0
	xDLPatternName		= apPatternInfoTbl(0, 0)
	xOutputType			= apPatternInfoTbl(1, 0)
	xPressType			= apPatternInfoTbl(2, 0)
	xOutputHeader		= apPatternInfoTbl(3, 0)
	xDLTarget			= apPatternInfoTbl(4, 0)
	xDLFileName			= apPatternInfoTbl(5, 0)
	xViewName			= apPatternInfoTbl(6, 0)
	xManual				= apPatternInfoTbl(7, 0)
	xExistHeaderData	= apPatternInfoTbl(8, 0)
	xUseDownload		= apPatternInfoTbl(9, 0)
	If xOutputType <> "2" And xOutputType <> "3" Then
		xOutputType = "1"
	End If

	Select Case CLng(xExistHeaderData)
	Case 3
		xHeaderData = 4
	Case 1
		xHeaderData = 1
	Case Else
		xHeaderData = 0
	End Select
		
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>
<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(2)
%>

	<div class="clearfix" style="width: 810px; margin-bottom: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left"/>
		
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
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" name="imgDetailConfig" alt="詳細設定" class="img_button right"/>
	</div>
	<%If xExistHeaderData <> "0" Then%>
	<div>
		<label style="margin:10px;font-size:150%;font-weight:bold;" class="left">設定内容：</label>
		<%If xExistHeaderData = "3" Then %>
		<img src="<% = G_CON_IMG_BTN_FILE_HEADER_OFF %>" name="imgFileHeader" id="imgFileHeader" alt="ファイルヘッダ" class="img_button" style="margin:5px;" />
		<%End If %>
		<img src="<% = G_CON_IMG_BTN_DATA_HEADER_OFF %>" name="imgDataHeader" id="imgDataHeader" alt="伝票ヘッダ" class="img_button" style="margin:5px;" />
		<img src="<% = G_CON_IMG_BTN_DATA_MEISAI_OFF %>" name="imgDataMeisai" id="imgDataMeisai" alt="伝票明細" class="img_button" style="margin:5px;" />
		<%If xExistHeaderData = "3" Then %>
		<img src="<% = G_CON_IMG_BTN_FILE_FOOTER_OFF %>" name="imgFileFooter" id="imgFileFooter" alt="ファイルフッタ" class="img_button" style="margin:5px;" />
		<%End If %>
	</div>	
	<%End If %>
	<span style="color: red;" id="txtHonbuTankaInfo" class="nodisp">※背景色が黄色の項目は本部のみ閲覧可能な項目です。当項目を含むパターンは店舗には表示されません。</span>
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
			Select Case CLng(apColumnMotoListTbl(8, xIdx))
			Case 4
				xClassName = "rowFileHeader"
			Case -4
				xClassName = "rowFileFooter"
			Case 1
				xClassName = "rowDataHeader"
			Case 0
				xClassName = "rowDataMeisai"				
			End Select
			If CLng(cfNullToZero(apColumnMotoListTbl(10, xIdx))) = 1 Then
				xFieldClass = "cell_honbutanka"
				xExistHonbuTankaFlg = 1
			Else
				xFieldClass = ""
			End If 
%>
			<tr class="<% = xClassName %> nodisp">
				<td class="cell_field <% = xFieldClass%>">
					<% = apColumnMotoListTbl(1, xIdx) %>
				</td>
				<td class="cell_field cell_button cell_center <% = xFieldClass%>">
					<img src="<% = G_CON_IMG_BTN_SUB_ADD %>" alt="追加" class="img_button" onclick="asjChoiceColumn(<% = xIdx %>);" />
					<input type="hidden" id="hidColFixType_<% = xIdx %>" value="<% = apColumnMotoListTbl(0, xIdx) %>"  />
					<input type="hidden" id="hidColName_<% = xIdx %>" value="<% = apColumnMotoListTbl(1, xIdx) %>"  />
					<input type="hidden" id="hidColType_<% = xIdx %>" value="<% = apColumnMotoListTbl(2, xIdx) %>"  />
					<input type="hidden" id="hidFormatTarget_<% = xIdx %>" value="<% = apColumnMotoListTbl(4, xIdx) %>"  />
					<input type="hidden" id="hidColLength_<% = xIdx %>" value="<% = apColumnMotoListTbl(5, xIdx) %>"  />
					<input type="hidden" id="hidColScale_<% = xIdx %>" value="<% = apColumnMotoListTbl(6, xIdx) %>"  />
					<input type="hidden" id="hidColHasuFlg_<% = xIdx %>" value="<% = apColumnMotoListTbl(7, xIdx) %>"  />
					<input type="hidden" id="hidHonbuTankaFlg_<% = xIdx %>" value="<% = apColumnMotoListTbl(10, xIdx) %>"  />
					<input type="hidden" id="hidJishaKanriFlg_<% = xIdx %>" value="<% = apColumnMotoListTbl(11, xIdx) %>"  />
					<input type="hidden" id="hidNohinsakiFlg_<% = xIdx %>" value="<% = apColumnMotoListTbl(12, xIdx) %>"  />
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
			xDetailIsHeaderData = apPatternDetailListTbl(17, xIdx)
			xDetailHonbuTankaFlg= apPatternDetailListTbl(18, xIdx)
			xDetailJishaKanriFlg= apPatternDetailListTbl(19, xIdx)
			xDetailNohinsakiFlg	= apPatternDetailListTbl(20, xIdx)
			Select Case CLng(xDetailIsHeaderData)
			Case 4
				xClassName = "rowFileHeader"
			Case -4
				xClassName = "rowFileFooter"
			Case 1
				xClassName = "rowDataHeader"
			Case 0
				xClassName = "rowDataMeisai"
			End Select
			If CLng(xDetailHonbuTankaFlg) = 1 Then
				xFieldClass = "cell_honbutanka"
			Else
				xFieldClass = ""
			End If 			
%>
			<tr id="trPatternMeisai_<% = xIdx %>" class="<% = xClassName %> nodisp">
				<td class="cell_field cell_center <% = xFieldClass%>">
					<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum4 txtOrder_<% = xDetailIsHeaderData%>" maxlength="4"
					 value="<% = CLng(xDetailWkOrder) * 10 %>" />
				</td>
				<td class="cell_field <% = xFieldClass%>">
					<% = xDetailViewColName %>
				</td>
				<td class="cell_field cell_button cell_center <% = xFieldClass%>">
					<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button" onclick="asjDeletePatternMeisai(<% = xIdx %>);" />
					<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
					<input type="hidden" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" value="<% = xDetailHeadColName %>" />
					<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
					<input type="hidden" name="hidIsHeaderData_<% = xIdx %>" id="hidIsHeaderData_<% = xIdx %>" value="<% = xDetailIsHeaderData %>" />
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
					<input type="hidden" name="hidHonbuTankaFlg_<% = xIdx %>" id="hidHonbuTankaFlg_<% = xIdx %>" value="<% = xDetailHonbuTankaFlg %>" />
					<input type="hidden" name="hidJishaKanri<% = xIdx %>" id="hidJishaKanri<% = xIdx %>" value="<% = xDetailJishaKanriFlg %>" />
					<input type="hidden" name="hidNohinSakiFlg_<% = xIdx %>" id="hidNohinSakiFlg_<% = xIdx %>" value="<% = xDetailNohinsakiFlg %>" />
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
	<div class="clearfix" style="width: 810px; margin-top: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" style="margin:5px;" />
		
		<img src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" name="imgDetailConfig" alt="詳細設定" class="img_button right" style="margin:5px;" />
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
	<tbody id="tbodyAddBase">
	<tr>
		<td class="cell_field cell_center">
			<input type="text" class="txtNum4 txtOrder" id="Koumoku" maxlength="4" value="" disabled />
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
			<input type="hidden" class="hidIsHeaderData" value="" />
			<input type="hidden" class="hidHonbuTanka" value="" />
			<input type="hidden" class="hidJishaKanri" value="" />
			<input type="hidden" class="hidNohinsaki" value="" />
		</td>
	</tr>
	</tbody>
	</table>
	
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase_Honbu" style="display: none;">
	<tbody id="tbodyAddBase_Honbu">
	<tr>
		<td class="cell_field cell_honbutanka cell_center">
			<input type="text" class="txtNum4 txtOrder" id="Koumoku_Honbu" maxlength="4" value="" disabled />
		</td>
		<td class="cell_field cell_honbutanka">
			<span class="ColName"></span>
		</td>
		<td class="cell_field cell_honbutanka cell_button cell_center">
			<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button" onclick="asjRemoveColumn(this);" />
			<input type="hidden" class="hidViewColName" value="" />
			<input type="hidden" class="hidColType" value="" />
			<input type="hidden" class="hidColFixType" value="" />
			<input type="hidden" class="hidFormatTarget" value="" />
			<input type="hidden" class="hidColLength" value="" />
			<input type="hidden" class="hidColScale" value="" />
			<input type="hidden" class="hidColHasuFlg" value="" />
			<input type="hidden" class="hidIsHeaderData" value="" />
			<input type="hidden" class="hidHonbuTanka" value="" />
			<input type="hidden" class="hidJishaKanri" value="" />
			<input type="hidden" class="hidNohinsaki" value="" />
		</td>
	</tr>
	</tbody>
	</table>
		
	<input type="hidden" id="hidStep"       name="hidStep"      value="2">

	<input type="hidden" id="hidPatternShoriMode" name="hidPatternShoriMode" value="<%=Request("hidPatternShoriMode") %>">
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" >
	<input type="hidden" name="hidSessionId" value="<% = Session.SessionId %>">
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
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="txtManual" value="<% = xManual %>">
	<input type="hidden" name="hidDLOutput" value="<% = Request("hidDLOutput") %>">
	<input type="hidden" name="hidBackFlg" value="0">	
	<input type="hidden" name="hidExistHeaderData" value="<% = xExistHeaderData %>">
	<input type="hidden" name="hidExistHonbuTankaFlg" id="hidExistHonbuTankaFlg" value="<% = xExistHonbuTankaFlg %>">
	<input type="hidden" name="hidHeaderData" id="hidHeaderData" value="<% = xHeaderData %>">
	<input type="hidden" name="rdoUseDownload" id="rdoUseDownload" value="<% = xUseDownload %>">
	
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
'*	機能概要		: 仕入実績パターン設定(詳細設定画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'*                  : Rev 17.8.22 No.17_039 変換区分によって集計チェックボックスの状態が変わるように修正 by 松尾
'*                  : Rev 19.7.24  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 藤本
'************************************************************************
Dim xDLPatternName		'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_仕入実績DLﾊﾟﾀｰﾝ].[出力形式]
Dim xPressType			'[M_仕入実績DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xOutputHeader		'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_仕入実績DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_仕入実績DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_仕入実績DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xManual				'[M_仕入実績DLﾊﾟﾀｰﾝ].[説明]
Dim xExistHeaderData	'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]
Dim xUseDownload		'[WM_仕入実績DLﾊﾟﾀｰﾝ].[DL使用設定ﾌﾗｸﾞ]
Dim xDetailColCd		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColSysType	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ｼｽﾃﾑ項目型]
Dim xDetailColFixType	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailColFixValue	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailIsSummary	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailFormatKbn    '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ形式区分]
Dim xDetailConvertKbn   '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailFractionFlg  '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[端数処理表示ﾌﾗｸﾞ]
Dim xDetailFractionKeta '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[端数処理桁数]
Dim xDetailFractionKbn  '[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[端数処理区分]
Dim xDetailIsHeaderData	'[WM_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分]
Dim xIdx
Dim xIdx2
	If Request("hidDownloadMode") = "1" Then
		xDLPatternName		= apPatternInfoTbl(0, 0)
		xOutputType			= apPatternInfoTbl(1, 0)
		xPressType			= apPatternInfoTbl(2, 0)
		xOutputHeader		= apPatternInfoTbl(3, 0)
		xDLTarget			= apPatternInfoTbl(4, 0)
		xDLFileName			= apPatternInfoTbl(5, 0)
		xViewName			= apPatternInfoTbl(6, 0)
		xManual				= apPatternInfoTbl(7, 0)
		xExistHeaderData	= apPatternInfoTbl(8, 0)
		xUseDownload		= apPatternInfoTbl(9, 0)
	Else
		xDLPatternName		= Request("txtDLPatternName")
		xOutputType			= Request("rdoOutputType")
		xPressType			= Request("rdoPressType")
		xOutputHeader		= Request("chkOutputHeader")
		xDLTarget			= Request("rdoDLTarget")
		xDLFileName			= Request("txtDLFileName")
		xViewName			= Request("hidViewName")
		xManual				= Request("txtManual")
		xExistHeaderData	= Request("hidExistHeaderData")
		xUseDownload		= Request("rdoUseDownload")
	End If
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(3)
%>
	<div class="clearfix" style="width: 810px; margin-bottom: 10px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" />
		<%If Trim(Session("wk_ComType")) = CON_TENPO Then %>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION %>" name="imgChushutsu" alt="抽出条件設定" class="img_button right" />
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
			<col width="150px" />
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
				<% If xExistHeaderData = "0" Then%>
				<label><input type="checkbox" name="chkOutputHeader" value="1" <% = cfCompareToChecked(xOutputHeader, 1) %>/>ヘッダ出力</label>
				<% Else %>
				<label><input type="checkbox" name="chkOutputHeader" value="1" <% = cfCompareToChecked(xOutputHeader, 1) %> &nbsp; disabled />ヘッダ出力</label>
				<% End If %>
			</td>
			<td class="cell_header">ダウンロードパターン名</td>
			<td class="cell_field">
				<input type="text" name="txtDLPatternName" id="txtDLPatternName" class="txt_100per" maxlength="50" value="<% = xDLPatternName %>" />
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
			<td class="cell_field" colspan="2">
				<label><input type="radio" name="rdoPressType" value="<%=P_CON_PRESS_CAB %>" <% = cfCompareToChecked(xPressType, P_CON_PRESS_CAB) %> />CAB形式</label>
				<label style="display:none;"><input type="radio" name="rdoPressType" value="<%=P_CON_PRESS_ZIP %>" <% = cfCompareToChecked(xPressType, P_CON_PRESS_ZIP) %> />ZIP形式</label>
				<label><input type="radio" name="rdoPressType" value="<%=P_CON_PRESS_OFF %>" <% = cfCompareToChecked(xPressType, P_CON_PRESS_OFF) %> />非圧縮</label>
			</td>		
			<td class="cell_header">ダウンロード使用</td>
			<td class="cell_field" colspan="2">
				<label><input type="radio" name="rdoUseDownload" value="<%=P_CON_DOWNLOAD_USE%>" <% = cfCompareToChecked(xUseDownload, P_CON_DOWNLOAD_USE) %> />使用する</label>
				<label><input type="radio" name="rdoUseDownload" value="<%=P_CON_DOWNLOAD_NOT_USE %>" <% = cfCompareToChecked(xUseDownload, P_CON_DOWNLOAD_NOT_USE) %> />使用しない</label>
			</td>
		</tr>
<%	If apstrComType = CON_SV Then %>
		<input type="hidden" name="rdoDLTarget" value="2">
<%	Else %>
		<tr>
			<td class="cell_header">対象ユーザ</td>
			<td class="cell_field" colspan="4">
				<%	If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
				<label><input type="radio" name="rdoDLTarget" value="<% = P_CON_TARGET_ALL_TENPO %>" <% = cfCompareToChecked(xDLTarget, P_CON_TARGET_ALL_TENPO) %> />全店舗</label>
				<%
					Else
						If CLng(xDLTarget) = P_CON_TARGET_ALL_TENPO Then
							xDLTarget = P_CON_TARGET_LOGIN_TENPO
						End If
					End If %>
				<label><input type="radio" name="rdoDLTarget" value="<% = P_CON_TARGET_LOGIN_TENPO %>" <% = cfCompareToChecked(xDLTarget, P_CON_TARGET_LOGIN_TENPO) %> />ログイン店舗のみ</label>
				<label><input type="radio" name="rdoDLTarget" value="<% = P_CON_TARGET_LOGIN_USER %>" <% = cfCompareToChecked(xDLTarget, P_CON_TARGET_LOGIN_USER) %> />ログインユーザのみ</label>
			</td>
		</tr>
<%	End If %>
        <tr>
			<td class="cell_header">説明</td>
			<td class="cell_field" colspan="4">
				<input type="text" name="txtManual" id="txtManual" class="txt_100per" maxlength="100" value="<% = xManual %>"/>
			</td>	        
        </tr>
		</table>
	</div>
	<div id="divMeisaiBlock" style="width:1400px;">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<colgroup>
			<col />
			<%	If CLng(xExistHeaderData) > 0 Then %>
			<col width="90px" />
			<%	End If %>			
			<col width="170px" />
			<col width="150px" />
			<col width="52px" />
			<col width="30px" />
			<col width="60px" />
			<col width="60px" />
			<col width="120px" />
			<col width="160px" />
			<col width="100px" />
			<col width="26px" />
		</colgroup>
<%
Dim lineType
Dim types()
If CLng(xExistHeaderData) = 1 Then
	ReDim types(1)
	types(0) = 1
	types(1) = 0
ElseIf CLng(xExistHeaderData) = 3 Then
	ReDim types(3)
	types(0) = 4
	types(1) = 1
	types(2) = 0
	types(3) = -4
Else
	ReDim types(0)
	types(0) = 0
End If
For Each lineType in types
%>		
		<tr>
			<td class="cell_header cell_center" nowrap>項目順</td>
			<%	If CLng(xExistHeaderData) > 0 Then %>
			<td class="cell_header cell_center" nowrap>項目区分</td>
			<%	End If %>			
			<td class="cell_header cell_center" nowrap>ヘッダ項目名</td>
			<td class="cell_header cell_center" nowrap>項目名</td>
			<%	If lineType = 4 Then %>
			<td class="cell_header cell_center" colspan="2" nowrap>ヘッダ変換区分</td>
			<%	ElseIf lineType = -4 Then %>
			<td class="cell_header cell_center" colspan="2" nowrap>フッタ変換区分</td>
			<%	Else %>
			<td class="cell_header cell_center" nowrap>変換区分</td>
			<td class="cell_header cell_center" nowrap>集計</td>
			<%	End If %>
			<td class="cell_header cell_center" nowrap>型</td>
			<td class="cell_header cell_center" nowrap>桁・小数</td>
			<td class="cell_header cell_center" nowrap>小数点以下端数処理</td>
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
			xDetailColType		= apPatternDetailListTbl(4, xIdx)
			xDetailColSysType	= apPatternDetailListTbl(5, xIdx)
			xDetailColFixType	= apPatternDetailListTbl(6, xIdx)
			xDetailColFixValue	= apPatternDetailListTbl(7, xIdx)
			xDetailColLength	= apPatternDetailListTbl(8, xIdx)
			xDetailColScale		= apPatternDetailListTbl(9, xIdx)
			xDetailFormat		= apPatternDetailListTbl(10, xIdx)
			xDetailIsSummary	= apPatternDetailListTbl(11, xIdx)
			xDetailFormatKbn    = apPatternDetailListTbl(12, xIdx)
			xDetailConvertKbn   = cfNullToZero(apPatternDetailListTbl(13, xIdx))
            xDetailFractionFlg  = apPatternDetailListTbl(14, xIdx)
            xDetailFractionKeta = apPatternDetailListTbl(15, xIdx)
			xDetailFractionKbn  = apPatternDetailListTbl(16, xIdx)
			xDetailIsHeaderData	= apPatternDetailListTbl(17, xIdx)
			If CLng(xDetailColLength) = 0 Then
				xDetailColLength = NULL
			End if
			If CLng(xDetailColScale) = 0 Then
				xDetailColScale = NULL
			End if

			xDetailFormat = cfNullToDefault(xDetailFormat, "0")
			If CLng(xDetailIsHeaderData) = lineType Then			
%>
		<tr id="trPatternMeisai_<% = xIdx %>" nowrap>
			<td class="cell_field cell_center">
				<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
				<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum4" maxlength="4"
				 value="<% = CLng(xDetailWkOrder) * 10 %>" />
			</td>
			<%	If CLng(xExistHeaderData) > 0 Then %>
			<td class="cell_field cell_center" nowrap>
				<%
					Select Case CLng(xDetailIsHeaderData)
					Case 1
						Response.Write "伝票ヘッダ"
					Case 4
						Response.Write "ファイルヘッダ"
					Case -4
						Response.Write "ファイルフッタ"
					Case Else
						Response.Write "伝票明細"
					End Select
				%>
				<input type="hidden" name="hidIsHeaderData_<% = xIdx %>" id="hidIsHeaderData_<% = xIdx %>" value="<% = xDetailIsHeaderData %>" />
			</td>
			<%	End If %>			
			<td class="cell_field" nowrap>
				<input type="text" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailHeadColName %>" />
			</td>
			<td class="cell_field" nowrap>
				<% = xDetailViewColName %>
				<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
			</td>
<%			If CLng(xDetailIsHeaderData) = 0 Or CLng(xDetailIsHeaderData) = 1 Then%>			
			<td class="cell_field" nowrap>
<%				If xDetailViewColName <> "ダミー項目" Then %>
					<select id="idConvertKbn_<% = xIdx %>" name="selConvertKbn_<% = xIdx %>" onchange="asCheckConvertKbn(<% = xIdx %>);">
					<% Call csMakeTblList2(apConvertKbnListTbl, apConvertKbnListCnt, 0, 1, xDetailConvertKbn, "") %>
  					</select>
  					
<%				Else %>
					<input type="hidden" id="hidColFixType_<% = xIdx %>" name="hidColFixType_<% = xIdx %>" value="1" />
					&nbsp;
<%				End If %>
			</td>
			<td class="cell_field" nowrap>
<%		        If CLng(xDetailColSysType) = 0 Then %>			
					<label id="lblIsSummary_<% = xIdx %>">
						<input type="checkbox" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>" value="1" <% = cfCompareToChecked(xDetailIsSummary, 1) %> <% If xDetailConvertKbn <> "0" Then %> disabled <% End If %> />
					</label>
<%		        End If %>	
			</td>
<%			Else %>
			<td class="cell_field cell_center" colspan="2" nowrap>
				<select name="hidColFixType_<% = xIdx %>">
					<option value="1" <% = cfCompareToSelected(xDetailColFixType, 1) %>>固定値</option>
					<option value="2" <% = cfCompareToSelected(xDetailColFixType, 2) %>>データ処理日付</option>
					<option value="3" <% = cfCompareToSelected(xDetailColFixType, 3) %>>データ処理時間</option>
					<option value="4" <% = cfCompareToSelected(xDetailColFixType, 4) %>>対象期間From</option>
					<option value="5" <% = cfCompareToSelected(xDetailColFixType, 5) %>>対象期間To</option>
					<option value="6" <% = cfCompareToSelected(xDetailColFixType, 6) %>>企業コード</option>
<%					If CLng(xDetailIsHeaderData) = -4 Then %>
					<option value="7" <% = cfCompareToSelected(xDetailColFixType, 7) %>>レコード件数</option>
<%					End If %>					
              </select>
			</td>
<%			End If %>
			<td class="cell_field cell_center" nowrap>
				<select name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>">
				<%If lineType = -4 Or lineType = 4 Or xDetailViewColName = "ダミー項目" Or xDetailColSysType = "0" Then %>
					<option value="0" <% = cfCompareToSelected(xDetailColType, 0) %>>数値</option>
				<% End If %>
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
<%			If CLng(xDetailFractionFlg) = 1 Then %>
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
<%          If xDetailViewColName <> "ダミー項目" And CLng(xDetailIsHeaderData) <> 4 And CLng(xDetailIsHeaderData) <> -4 Then %>	
				&nbsp;
<%			Else %>
				<input type="text" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailColFixValue %>" />
				 
<%			End If %>
			</td>
			<td class="cell_field" nowrap>
				<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatKbn %>" />
<%			Select Case CLng(xDetailFormatKbn) %>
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
			End If
		Next
	End If
Next	
%>
		</table>
	</div>
	<div class="clearfix" style="width: 810px; margin-top: 10px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" />
		<%If Trim(Session("wk_ComType")) = CON_TENPO Then %>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION %>" name="imgChushutsu" alt="抽出条件設定" class="img_button right" />
		<%Else %>
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_TASK %>" name="imgOutputConfig" alt="定期出力設定" class="img_button right" />
		<%End If %>
	</div>
	
	<input type="hidden" name="hidStep" value="3">
	<input type="hidden" name="hidPatternShoriMode" value="<% = Request("hidPatternShoriMode") %>">

	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionId %>">
	<input type="hidden" name="hidCreateDate" value="<% = apstrCreateDate %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidOutputConfigListCnt" id="hidOutputConfigListCnt" value="<% = apOutputConfigListFlg %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="hidDLOutput" value="<% = Request("rdoDLOutput") %>">
	<input type="hidden" name="hidBackFlg" value="0">
	<input type="hidden" name="hidExistHeaderData" value="<% = xExistHeaderData %>">
	<input type="hidden" name="hidDownloadMode" value="0" />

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
'*	機能概要		: 仕入実績パターン設定(定期出力設定)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
Dim xDLPatternName		'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_仕入実績DLﾊﾟﾀｰﾝ].[出力形式]
Dim xPressType			'[M_仕入実績DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xOutputHeader		'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_仕入実績DLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_仕入実績DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_仕入実績DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]|
Dim xExistHeaderData	'[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]
Dim xUseDownload		'[WM_仕入実績DLﾊﾟﾀｰﾝ].[DL使用設定ﾌﾗｸﾞ]
Dim xConfigOutputSpan   '[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[出力間隔区分]
Dim xConfigOutputDate   '[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[毎月出力日]
Dim xConfigOutputWeekDate'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[毎週出力曜日]
Dim xConfigOutputTime   '[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[出力時間]
Dim xConfigOutputTarget '[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[出力対象区分]
Dim xConfigOutputTargetDate'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[出力対象開始日]
Dim xChushutsuKbn		'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[抽出区分]
Dim xConfigAppendDateFlg'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[ファイル名日付付加フラグ]
Dim xConfigOutputKbn    '[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[空ファイル作成フラグ]
Dim xConfigCreateFileKbn'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[ファイル作成区分]
Dim xConfigTenpoKbn		'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[ファイル作成店舗区分]
Dim xConfigMikenpinFlg	'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[未検品一覧表示ﾌﾗｸﾞ]
Dim xDataRenkeiFlg		'[WM_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[データ連結方法ﾌﾗｸﾞ]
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
	xViewName			= Request("hidViewName")
	xExistHeaderData	= Request("hidExistHeaderData")
	xUseDownload		= Request("rdoUseDownload")
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
	If Request("hidBackFlg") = "1" Then
		apSaishinKaikakeSumiFlg = Request("hidSaishinKaikakeSumiFlg")
	End If 
	If apOutputConfigListFlg <> 0 Then
		'保存データ取得
		If xDLTarget = 0 And (apOutputConfigListTbl(0,0) <> "4" Or Request("hidPatternShoriMode") <> "2") Then
			xConfigOutputSpan		= apOutputConfigListTbl(0,0)
		Else
			xConfigOutputSpan		= 3
		End If
		xConfigOutputDate		= cfNullToDefault(apOutputConfigListTbl(1,0),"")
		xConfigOutputWeekDate	= cfNullToDefault(apOutputConfigListTbl(2,0),"")
		xConfigOutputTime		= apOutputConfigListTbl(3,0)
		xConfigOutputTargetDate	= apOutputConfigListTbl(4,0)
		xYear					= Year(apOutputConfigListTbl(4,0))
		xMonth					= Month(apOutputConfigListTbl(4,0))
		xDay					= Day(apOutputConfigListTbl(4,0))	
		If apSaishinKaikakeSumiFlg = 1 Then
			xChushutsuKbn			= 2
		Else
			xChushutsuKbn			= apOutputConfigListTbl(5,0)
		End If
		xConfigOutputKbn		= apOutputConfigListTbl(6,0)
		xConfigCreateFileKbn	= apOutputConfigListTbl(7,0)
		xConfigTenpoKbn			= apOutputConfigListTbl(8,0)
		If Request("hidPatternShoriMode") <> "2" And (xDLTarget = 0 Or apOutputConfigListTbl(9,0) = "0") Then
			xConfigMikenpinFlg		= apOutputConfigListTbl(9,0)
		Else
			xConfigMikenpinFlg		= 0
		End If
		xDLOutput				= cfNullToDefault(Request("hidDLOutput"),"1")
	Else
		'初期データ取得
		xConfigOutputSpan		= 3
		xConfigOutputDate		= 0
		xConfigOutputWeekDate	= 0
		xConfigOutputTime		= 0
		xConfigOutputTargetDate	= Request("hidCreateDate")
		xYear					= Year(Request("hidCreateDate"))
		xMonth  				= Month(Request("hidCreateDate"))
		xDay					= Day(Request("hidCreateDate"))		
		If apSaishinKaikakeSumiFlg = 1 Then
			xChushutsuKbn			= 2
		Else
			xChushutsuKbn			= 1
		End If
		xConfigAppendDateFlg	= 1
		xConfigOutputKbn		= 0
		xConfigCreateFileKbn	= 1
		xConfigTenpoKbn			= 1
		xDataRenkeiFlg			= 0
		xConfigMikenpinFlg		= 0
		xDLOutput				= 0
	End If
%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(4)
%>

	<div class="clearfix" style="width: 810px; margin-bottom: 10px">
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
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION %>" name="imgChushutsu" alt="抽出条件設定" class="img_button right"/>
	</div>

    <div>
        <table class="tbl_radius tbl_shadow tbl_border left" style="width: 1050px;">
		    <colgroup>
			<%If apMikenpinDisplayConfig <> 0 Then %>
			    <col width="150px" />
			    <col width="200px" />
			    <col width="150px" />
			    <col width="200px" />		
			    <col width="150px" />
			    <col width="200px" />
			<% Else %>
			    <col width="150px" />
			    <col width="375px" />
			    <col width="150px" />
			    <col width="375px" />					
			<% End If %>
		    </colgroup>        
            <tr>
				<td class="cell_header">
					出力間隔
				</td>
				<td class="cell_field">
					<label><input type="radio" id="rdoOutputSpan_Date" name="rdoOutputSpan" value="1" <% =cfCompareToChecked(1,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%> />毎月</label>
					<select id="selOutputSpan_Date" name="selOutputSpan_Date" <% =afCompareToDisabled(2,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(3,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>>
						<option value="-1" ></option>
<%				    For xIdx = 1 To 28%>
						<option value="<% = xIdx %>" <% =cfCompareToSelected(xIdx,xConfigOutputDate)%>><% = xIdx%></option>
<%				    Next%>
                        <option value="99" <% =cfCompareToSelected(99,xConfigOutputDate)%>>末</option>			
					</select>日
					<br />
					<label><input type="radio" id="rdoOutputSpan_WeekDate" name="rdoOutputSpan" value="2" <% =cfCompareToChecked(2,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>毎週</label>
					<select id="selOutputSpan_WeekDate" name="selOutputSpan_WeekDate" <% =afCompareToDisabled(1,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(3,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>>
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
					<label><input type="radio" id="rdoOutputSpan_Everyday" name="rdoOutputSpan" value="3" <% =cfCompareToChecked(3,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>毎日</label>
					<br />
					<%If apMikenpinDisplayConfig <> 0 Then %>
					<label><input type="radio" id="rdoOutputSpan_Manual" name="rdoOutputSpan" value="4" <% =cfCompareToChecked(4,xConfigOutputSpan)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%> &nbsp; <% =afCompareToDisabled(1,apMikenpinDisplayConfig)%>/>手動のみ</label>
					<br />
					<%End If %>
				</td>
				<td class="cell_header">
					出力時間
				</td>
				<%If apMikenpinDisplayConfig <> 0 Then %>						
				<td class="cell_field">
				<%Else %>
				<td class="cell_field" colspan="3">
				<%End If %>
					<select id="selOutputTime_H" name="selOutputTime_H" <% =afCompareToDisabled(0,xDLOutput)%>  &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>>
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
					<select id="selOutputTime_M" name="selOutputTime_M" <% =afCompareToDisabled(0,xDLOutput)%>  &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>>
						<option value="-1"></option>
						<option value="00" <% =cfCompareToSelected("00",Right(xConfigOutputTime,2))%>>00</option>
						<option value="30" <% =cfCompareToSelected("30",Right(xConfigOutputTime,2))%>>30</option>
					</select>
				</td>
				<%If apMikenpinDisplayConfig <> 0 Then %>				
				<td class="cell_header">
					手動出力画面
				</td>			
				<td class="cell_field">
					<label><input type="checkbox" id="chkMikenpinIchiran" name="chkMikenpinIchiran" value="1" <% =cfCompareToChecked(1,xConfigMikenpinFlg)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%> &nbsp; <% =afCompareToDisabled(1,apMikenpinDisplayConfig)%>  &nbsp; <% =afCompareToDisabled(4,xConfigOutputSpan)%>/>未検品一覧</label>
				</td>
				<%End If %>
			</tr>
			<tr>
				<td class="cell_header">
					<label>出力対象日</label>
				</td>
				<td class="cell_field" colspan="5">
			        <select id="idSelYear_From" name="selYear_From"  style="HEIGHT: 20px; WIDTH: 65px" <% =afCompareToDisabled(0,xDLOutput)%>>
			            <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), Null, false) %>
			        </select>
				    年
				    <% '--- 月 %>
				    <select id="idSelMonth_From" name="selMonth_From" style="HEIGHT: 20px; WIDTH: 50px" <% =afCompareToDisabled(0,xDLOutput)%>>
					    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				    </select>
				    月
				    <% '--- 日 %>
				    <select id="idSelDay_From" name="selDay_From" style="HEIGHT: 20px; WIDTH: 50px" <% =afCompareToDisabled(0,xDLOutput)%>>
					    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				    </select>	
				    日
				    <label>以降のデータのみ出力</label>								
				</td>                
			</tr>
			<tr>
				<td class="cell_header">
					抽出区分
				</td>
				<td class="cell_field" colspan="5">
					<label><input type="radio" id="rdoChushutsuKbn_1" name="rdoChushutsuKbn" value="1" <% =cfCompareToChecked(1,xChushutsuKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>更新分のみ</label>
					<label><input type="radio" id="rdoChushutsuKbn_2" name="rdoChushutsuKbn" value="2" <% =cfCompareToChecked(2,xChushutsuKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>最新買掛済分</label>  					
					<label><input type="radio" id="rdoChushutsuKbn_3" name="rdoChushutsuKbn" value="3" <% =cfCompareToChecked(3,xChushutsuKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>修正不可伝票分</label>
					<label><input type="radio" id="rdoChushutsuKbn_4" name="rdoChushutsuKbn" value="4" <% =cfCompareToChecked(4,xChushutsuKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>未買掛締分</label>  					
				</td>			
			</tr>
			<tr>
				<td class="cell_header" rowspan="4">
					ファイル作成区分
				</td>
				<td class="cell_field" colspan="5">
					<label id="lblFileKbn_<% = P_CON_KBN_FILE_ADD %>"><input type="radio" id="rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>" name="rdoFileKbn" value="1" <% =cfCompareToChecked(1,xConfigCreateFileKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>追記</label>
					<label id="lblFileKbn_<% = P_CON_KBN_FILE_UPDATE %>"><input type="radio" id="rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>" name="rdoFileKbn" value="2" <% =cfCompareToChecked(2,xConfigCreateFileKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>上書き</label>
					<label id="lblFileKbn_<% = P_CON_KBN_FILE_CREATE %>"><input type="radio" id="rdoFileKbn_<% = P_CON_KBN_FILE_CREATE %>" name="rdoFileKbn" value="3" <% =cfCompareToChecked(3,xConfigCreateFileKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>別ファイル</label>					
				</td>				
   			
			</tr>
			<tr>
				<td class="cell_field" colspan="5">
				    出力データが無い場合に空ファイルを作成するか
				    <label>：</label>
					<label><input type="radio" name="rdoEmptyFileKbn" value="1" <% =cfCompareToChecked(1,xConfigOutputKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>作成する</label>
					<label><input type="radio" name="rdoEmptyFileKbn" value="0" <% =cfCompareToChecked(0,xConfigOutputKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>作成しない</label>  					
				</td>   
			</tr>
			<tr>
				<td class="cell_field" colspan="5">
					<label><input type="radio" name="rdoTenpoKbn" id="rdoTenpoKbn_<% = P_CON_FLG_CREATE_FILE_TENPOBETSU %>" value="0" <% =cfCompareToChecked(0,xConfigTenpoKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>店舗別</label>
					<label><input type="radio" name="rdoTenpoKbn" id="rdoTenpoKbn_<% = P_CON_FLG_CREATE_FILE_TENPOALL %>" value="1" <% =cfCompareToChecked(1,xConfigTenpoKbn)%> &nbsp; <% =afCompareToDisabled(0,xDLOutput)%>/>全店</label>  					
				</td>     			
			</tr>
			<tr>
				<td class="cell_field" colspan="5">
					<label>ファイル名：</label>
					<label id="lblFileName"></label>
					<label><% = "（9999は店舗コード、YYYYMMDDhhmmssはシステム日付になります）" %></label>
				</td>
			</tr>
        </table>    
    
    </div>

	<input type="hidden" id="hidStep"       name="hidStep"      value="4">

	<input type="hidden" id="hidPatternShoriMode" name="hidPatternShoriMode" value="<% = Request("hidPatternShoriMode") %>">
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" >
	<input type="hidden" name="hidSessionId" value="<% = Session.SessionId %>">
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
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="txtManual" value="<% = Request("txtManual") %>">
	<input type="hidden" id="hidDLTargetDate" name="hidDLTargetDate" value="<% = xConfigOutputTargetDate %>">
	<input type="hidden" name="hidBackFlg" value="0">
	<input type="hidden" name="hidExistHeaderData" value="<% = xExistHeaderData %>">
	<input type="hidden" name="rdoUseDownload" id="rdoUseDownload" value="<% = xUseDownload %>">
	<input type="hidden" id="hidMikenpinDisplayConfig" name="hidMikenpinDisplayConfig" value="<% = apMikenpinDisplayConfig %>">
	<input type="hidden" id="chkMikenpinIchiran_Value" name="chkMikenpinIchiran_Value">
	<input type="hidden" id="hidSaishinKaikakeSumiFlg" name="hidSaishinKaikakeSumiFlg" value="<% = apSaishinKaikakeSumiFlg %>">
	<input type="hidden" id="hidGaibuServerRenkeiFlg" name="hidGaibuServerRenkeiFlg" value="<% = apGaibuServerRenkeiFlg %>">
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
'*	機能概要		: 仕入実績パターン設定(抽出条件設定)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
Dim xIdx

%>

<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">

<% 
Call asCreateHtml_StepStatus(5)
%>

	<div class="clearfix" style="width: 690px; margin-bottom: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" name="imgBack" alt="戻る" class="img_button left" />
	</div>

    <div style="width: 800px">

	
	<input type="hidden" id="hidStep"       name="hidStep"      value="5">
	<input type="hidden" name="hidPatternShoriMode" value="<% = Request("hidPatternShoriMode") %>">	
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionId %>">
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
	<input type="hidden" name="hidViewName" value="<% = Request("hidViewName") %>">	
	<input type="hidden" name="txtManual" value="<% = Request("txtManual") %>">
	<input type="hidden" name="rdoKenpinDisplayKbn" value="<% = Request("rdoKenpinDisplayKbn") %>">
	<input type="hidden" name="hidDLOutput" value="<% = Request("rdoDLOutput") %>">
	<input type="hidden" name="hidBackFlg" value="0">
	<input type="hidden" name="hidResetFlg" value="0">
	<input type="hidden" name="hidExistHeaderData" value="<% = Request("hidExistHeaderData") %>">
	<input type="hidden" name="rdoUseDownload" id="rdoUseDownload" value="<% = Request("rdoUseDownload") %>">
	<input type="hidden" id="hidSaishinKaikakeSumiFlg" name="hidSaishinKaikakeSumiFlg" value="<% = Request("hidSaishinKaikakeSumiFlg") %>">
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
'*	機能概要		: 仕入実績パターン設定(定期出力設定)の処理画面作成
'*	引数			: vCurrentStep : 現在のステップ
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>

	<div class="div_sub_title clearfix" style="width:1020px;height:auto;">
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