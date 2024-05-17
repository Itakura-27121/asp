<!-- pattern_View2.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_View2.asp
'*  機能概要    : 会計連携ダウンロード：会計連携パターン設定HTML(項目選択画面)
'*  備考        : 
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 12.4.6   [DL前実行ｽﾄｱﾄﾞ名]追加 by 田坂
'*              : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) パターン名拡張 by 岩武
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************

Sub asCreatePatternHtml_2()
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml_2
'*  機能概要    : 会計連携パターン設定(項目選択画面)の処理画面作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 12.4.6   [DL前実行ｽﾄｱﾄﾞ名]追加 by 田坂
'*              : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) パターン名拡張 by 岩武
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
Dim xType				'[M_会計連携DLﾊﾟﾀｰﾝ].[区分]
Dim xDLPatternName		'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_会計連携DLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xKaikeiCd			'[M_会計連携DLﾊﾟﾀｰﾝ].[会計ｿﾌﾄCD]
Dim xDLFileName			'[M_会計連携DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_会計連携DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xIsSummary			'[M_会計連携DLﾊﾟﾀｰﾝ].[伝票集計]
Dim xOutputTani			'[M_会計連携DLﾊﾟﾀｰﾝ].[計上日集計]
Dim xBeforeDLStored		'[M_会計連携DLﾊﾟﾀｰﾝ].[DL前実行ｽﾄｱﾄﾞ名]
Dim xExistHeaderData	'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]
Dim xArchiveType		'[M_会計連携DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xTargetUser			'[M_会計連携DLﾊﾟﾀｰﾝ].[対象ユーザ]
Dim xManual				'[M_会計連携DLﾊﾟﾀｰﾝ].[説明]
Dim xKeihiKbnDispFlg	'[M_会計連携DLﾊﾟﾀｰﾝ].[経費区分表示ﾌﾗｸﾞ]
Dim xShiiresakiDispFlg	'[M_会計連携DLﾊﾟﾀｰﾝ].[仕入先表示ﾌﾗｸﾞ]
Dim xFcOwnerDispFlg		'[M_会計連携DLﾊﾟﾀｰﾝ].[FC企業表示ﾌﾗｸﾞ]
Dim xTenpoDispFlg		'[M_会計連携DLﾊﾟﾀｰﾝ].[店舗表示ﾌﾗｸﾞ]
Dim xOutSummaryType
Dim xDetailColCd		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColFixValue	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailConvertKbn	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailIsSummary	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailIsHeaderData	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分]
Dim xDetailColFixType	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailFormatTarget	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ対象]
Dim xDetailFurikomiShiteiKbn  '[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[振込指定区分]

Dim xDetailHasuDispKbn	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[端数処理表示区分]
Dim xDetailHasuKetasu	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[端数処理桁数]
Dim xDetailHasuShoriKbn	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[端数処理区分]
Dim xDetailSortJun		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[ｿｰﾄ優先順]
Dim xDetailSortKbn		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[ｿｰﾄ方法]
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
Dim xDetailStrName1		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列View項目名1]
Dim xDetailStrName2		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列View項目名2]
Dim xDetailStrName3		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列View項目名3]
Dim xDetailStrName4		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列View項目名4]
Dim xDetailStrName5		'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列View項目名5]
Dim xDetailStrInput1	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列入力値1]
Dim xDetailStrInput2	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列入力値2]
Dim xDetailStrInput3	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列入力値3]
Dim xDetailStrInput4	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列入力値4]
Dim xDetailStrInput5	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列入力値5]
Dim xDetailStrFormat1	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列ﾌｫｰﾏｯﾄ1]
Dim xDetailStrFormat2	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列ﾌｫｰﾏｯﾄ2]
Dim xDetailStrFormat3	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列ﾌｫｰﾏｯﾄ3]
Dim xDetailStrFormat4	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列ﾌｫｰﾏｯﾄ4]
Dim xDetailStrFormat5	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[文字列ﾌｫｰﾏｯﾄ5]
Dim xDetailGyoStratNum	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[行番号開始番号]
Dim xDetailGyoAddStep	'[WM_給与連携DLﾊﾟﾀｰﾝ詳細].[行番号加算ステップ]


Dim xHeaderData	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分]と対応
Dim xClassName
Dim xIdx
Dim xZipFlg '選択したパターンの圧縮形式がZipかどうか
Dim xTsvFlg '選択したパターンの出力形式がTsvかどうか
	If Request("hidBackFlg") = "1" Then
		xType				 = Request("hidType")
		xDLPatternName		 = Request("txtDLPatternName")
		xOutputType			 = Request("rdoOutputType")
		xOutputHeader		 = Request("chkOutputHeader")
		xKaikeiCd			 = Request("hidKaikeiCd")
		xDLFileName			 = Request("txtDLFileName")
		xViewName			 = Request("hidViewName")
		xIsSummary			 = Request("rdoIsSummary")
		xOutputTani			 = Request("rdoOutputTani")
		xOutSummaryType		 = Request("rdoOutSummaryType")
		xBeforeDLStored		 = Request("hidBeforeDLStored")
		xExistHeaderData	 = Request("hidExistHeaderData")
		xArchiveType		 = Request("rdoArchiveType")
		xTargetUser			 = Request("rdoTargetUser")
		xManual				 = Request("txtManual")
		xKeihiKbnDispFlg	 = Request("hidKeihiKbnDispFlg")
		xShiiresakiDispFlg	 = Request("hidShiiresakiDispFlg")
		xFcOwnerDispFlg		 = Request("hidFcOwnerDispFlg")
		xTenpoDispFlg		 = Request("hidTenpoDispFlg")
		xZipFlg				 = Request("hidZipFlg")
		xTsvFlg				 = Request("hidTsvFlg")
	Else
		xType				 = apPatternInfoTbl(0, 0)
		xDLPatternName		 = apPatternInfoTbl(1, 0)
		xOutputType			 = apPatternInfoTbl(2, 0)
		xOutputHeader		 = apPatternInfoTbl(3, 0)
		xKaikeiCd			 = apPatternInfoTbl(4, 0)
		xDLFileName			 = apPatternInfoTbl(5, 0)
		xViewName			 = apPatternInfoTbl(6, 0)
		xIsSummary			 = apPatternInfoTbl(7, 0)
		xOutputTani			 = apPatternInfoTbl(8, 0)
		xBeforeDLStored		 = apPatternInfoTbl(9, 0)
		xExistHeaderData	 = apPatternInfoTbl(10, 0)
		xArchiveType		 = apPatternInfoTbl(11, 0)
		xTargetUser			 = apPatternInfoTbl(12, 0)
		xManual				 = apPatternInfoTbl(13, 0)
		xKeihiKbnDispFlg	 = apPatternInfoTbl(14, 0)
		xShiiresakiDispFlg	 = apPatternInfoTbl(15, 0)
		xFcOwnerDispFlg		 = apPatternInfoTbl(16, 0)
		xTenpoDispFlg		 = apPatternInfoTbl(17, 0)
		If xOutputType <> "2" And xOutputType <> "3" And xOutputType <> "4" Then
			xOutputType = "1"
		End If
		'出力単位判定
		If CInt(xIsSummary) = 1 Then
			If CInt(xOutputTani) = 1 Then
				xOutSummaryType = 3
			Else
				xOutSummaryType = 2
			End If
		Else
			xOutSummaryType = 1
		End If
		'Zip圧縮かどうか判断
		If xArchiveType = "2" Then
			xZipFlg = 1
		Else
			xZipFlg = 0
		End If
		If xOutputType = "4" Then
			xTsvFlg = 1
		Else
			xTsvFlg = 0
		End If
	End If
	Select Case CInt(xExistHeaderData)
	Case 3
		xHeaderData = 4
	Case 1, 4
		xHeaderData = 1
	Case Else
		xHeaderData = 0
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
			<img src="<% = G_CON_IMG_ICON_STEP2_ON %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP4_OFF %>" alt="ステップ４：定期出力設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP5_OFF %>" alt="ステップ５：抽出条件設定" />
		</div>
	</div>
	<div class="clearfix" style="width: 780px; margin-bottom: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />

		<table id="tblPatternName" class="tbl_radius tbl_shadow tbl_border left" style="margin-left: 120px;">
		<tr>
			<td width="80px"  class="cell_header">パターン名</td>
			<td width="300px" class="cell_field"><% = xDLPatternName %></td>
		</tr>
		</table>
		
		<img id="SyosaiSettei" src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="詳細設定" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<%	If CInt(xExistHeaderData) > 0 Then %>
	<div id="divPhase" class="clearfix" style="width: 800px; margin-bottom:5px;">
		<div style="font-size: 18pt; float:left; margin-top:4px; margin-left:12px;">設定内容：</div>
		<%	If CInt(xExistHeaderData) = 3 Then %>
		<img id="imgSelectFileHeader" src="<% = G_CON_IMG_BTN_FILE_HEADER_OFF %>" alt="ファイルヘッダ" class="img_button" onclick="asjChangeHeaderData(4)" />
		<%	End If %>
		<img id="imgSelectDataHeader" src="<% = G_CON_IMG_BTN_DATA_HEADER_OFF %>" alt="伝票ヘッダ" class="img_button" onclick="asjChangeHeaderData(1)" />
		<img id="imgSelectDataMeisai" src="<% = G_CON_IMG_BTN_DATA_MEISAI_OFF %>" alt="明細" class="img_button" onclick="asjChangeHeaderData(0)" />
		<%	If CInt(xExistHeaderData) = 3 Or CInt(xExistHeaderData) = 4 Then %>
		<img id="imgSelectFileFooter" src="<% = G_CON_IMG_BTN_FILE_FOOTER_OFF %>" alt="ファイルフッタ" class="img_button" onclick="asjChangeHeaderData(-4)" />
		<%	End If %>
		<%	If CInt(xExistHeaderData) = 4 Then %>
		<img id="imgSelectFileEnd" src="<% = G_CON_IMG_BTN_FILE_END_OFF %>" alt="ファイルエンド" class="img_button" onclick="asjChangeHeaderData(-5)" />
		<%	End If %>
	</div>
	<%	End If %>
	<div id="divSort" class="clearfix" style="width: 840px; margin-bottom:5px;">
		<img src="<% = G_CON_IMG_BTN_SORT %>" alt="並び替え" class="img_button right" style="margin:5px;" onclick="asjSort();"/>
	</div>
	<div class="clearfix">
		<div id="divColmnList" class="left">
			<table id="tblColmnList" class="tbl_radius tbl_shadow tbl_border">
			<tr>
				<td width="300px" class="cell_header cell_center" nowrap>項目名</td>
				<td width="50px" class="cell_header cell_center" nowrap>追加</td>
			</tr>
<%
	If apColumnMotoListCnt > 0 Then
		For xIdx = 0 To UBound(apColumnMotoListTbl, 2)
			Select Case CInt(apColumnMotoListTbl(5, xIdx))
			Case 4
				xClassName = "rowFileHeader"
			Case -4
				xClassName = "rowFileFooter"
			Case -5
				xClassName = "rowFileEnd"
			Case 1
				xClassName = "rowDataHeader"
			Case 2
				xClassName = "rowDataMeisai"
			Case Else
				xClassName = "rowData"
			End Select
%>
			<tr class="<% = xClassName %> nodisp">
				<td width="300px" class="cell_field">
					<% = apColumnMotoListTbl(1, xIdx) %>
				</td>
				<td width="50px" class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_ADD %>" alt="追加" class="img_button" onclick="asjChoiceColumn(<% = xIdx %>);" />
					<input type="hidden" id="hidColFixType_<% = xIdx %>" value="<% = apColumnMotoListTbl(0, xIdx) %>"  />
					<input type="hidden" id="hidColName_<% = xIdx %>" value="<% = apColumnMotoListTbl(1, xIdx) %>"  />
					<input type="hidden" id="hidColType_<% = xIdx %>" value="<% = apColumnMotoListTbl(2, xIdx) %>"  />
					<input type="hidden" id="hidFormatTarget_<% = xIdx %>" value="<% = apColumnMotoListTbl(4, xIdx) %>"  />
					<input type="hidden" id="hidDataType_<% = xIdx %>" value="<% = apColumnMotoListTbl(5, xIdx) %>"  />
					<input type="hidden" id="hidKetaNum_<% = xIdx %>" value="<% = apColumnMotoListTbl(6,xIdx) %>" />
					<input type="hidden" id="hidScaleKetaNum_<% = xIdx %>" value="<% = apColumnMotoListTbl(7,xIdx) %>" />
					<input type="hidden" id="hidHasuFlg_<% = xIdx %>" value="<% = apColumnMotoListTbl(8,xIdx) %>" />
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
			<tbody id="tbodyChoiceList">
			<tr>
				<td width="45px" class="cell_header cell_center" nowrap>項目順</td>
				<td width="300px" class="cell_header cell_center" nowrap>項目名</td>
				<td width="39px" class="cell_header cell_center" nowrap>選択</td>
			</tr>
<%
	If apPatternDetailListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternDetailListTbl, 2)
			xDetailColCd		= apPatternDetailListTbl(0, xIdx)
			xDetailWkOrder		= apPatternDetailListTbl(1, xIdx)
			xDetailHeadColName	= apPatternDetailListTbl(2, xIdx)
			xDetailViewColName	= apPatternDetailListTbl(3, xIdx)
			xDetailColType		= apPatternDetailListTbl(4, xIdx)
			xDetailColFixValue	= apPatternDetailListTbl(5, xIdx)
			xDetailColLength	= apPatternDetailListTbl(6, xIdx)
			xDetailColScale		= apPatternDetailListTbl(7, xIdx)
			xDetailFormat		= apPatternDetailListTbl(8, xIdx)
			xDetailConvertKbn	= apPatternDetailListTbl(9, xIdx)
			xDetailIsSummary	= apPatternDetailListTbl(10, xIdx)
			xDetailIsHeaderData	= apPatternDetailListTbl(11, xIdx)
			xDetailColFixType	= apPatternDetailListTbl(12, xIdx)
			xDetailFormatTarget	= apPatternDetailListTbl(13, xIdx)
			xDetailHasuDispKbn	= apPatternDetailListTbl(14, xIdx)
			xDetailHasuKetasu	= apPatternDetailListTbl(15, xIdx)
			xDetailHasuShoriKbn	= apPatternDetailListTbl(16, xIdx)
			xDetailSortJun		= apPatternDetailListTbl(17, xIdx)
			xDetailSortKbn		= apPatternDetailListTbl(18, xIdx)
			xDetailCalcName1	= apPatternDetailListTbl(19, xIdx)
			xDetailCalcName2	= apPatternDetailListTbl(20, xIdx)
			xDetailCalcName3	= apPatternDetailListTbl(21, xIdx)
			xDetailCalcName4	= apPatternDetailListTbl(22, xIdx)
			xDetailCalcName5	= apPatternDetailListTbl(23, xIdx)
			xDetailOperater1	= apPatternDetailListTbl(24, xIdx)
			xDetailOperater2	= apPatternDetailListTbl(25, xIdx)
			xDetailOperater3	= apPatternDetailListTbl(26, xIdx)
			xDetailOperater4	= apPatternDetailListTbl(27, xIdx)
			xDetailLeftKakko1	= apPatternDetailListTbl(28, xIdx)
			xDetailLeftKakko2	= apPatternDetailListTbl(29, xIdx)
			xDetailLeftKakko3	= apPatternDetailListTbl(30, xIdx)
			xDetailLeftKakko4	= apPatternDetailListTbl(31, xIdx)
			xDetailRightKakko2	= apPatternDetailListTbl(32, xIdx)
			xDetailRightKakko3	= apPatternDetailListTbl(33, xIdx)
			xDetailRightKakko4	= apPatternDetailListTbl(34, xIdx)
			xDetailRightKakko5	= apPatternDetailListTbl(35, xIdx)
			xDetailCalcInput1	= apPatternDetailListTbl(36, xIdx)
			xDetailCalcInput2	= apPatternDetailListTbl(37, xIdx)
			xDetailCalcInput3	= apPatternDetailListTbl(38, xIdx)
			xDetailCalcInput4	= apPatternDetailListTbl(39, xIdx)
			xDetailCalcInput5	= apPatternDetailListTbl(40, xIdx)
			xDetailFormula	    = apPatternDetailListTbl(41, xIdx)
			xDetailStrName1		= apPatternDetailListTbl(42, xIdx)
			xDetailStrName2		= apPatternDetailListTbl(43, xIdx)
			xDetailStrName3		= apPatternDetailListTbl(44, xIdx)
			xDetailStrName4		= apPatternDetailListTbl(45, xIdx)
			xDetailStrName5		= apPatternDetailListTbl(46, xIdx)
			xDetailStrInput1	= apPatternDetailListTbl(47, xIdx)
			xDetailStrInput2	= apPatternDetailListTbl(48, xIdx)
			xDetailStrInput3	= apPatternDetailListTbl(49, xIdx)
			xDetailStrInput4	= apPatternDetailListTbl(50, xIdx)
			xDetailStrInput5	= apPatternDetailListTbl(51, xIdx)
			xDetailStrFormat1	= apPatternDetailListTbl(52, xIdx)
			xDetailStrFormat2	= apPatternDetailListTbl(53, xIdx)
			xDetailStrFormat3	= apPatternDetailListTbl(54, xIdx)
			xDetailStrFormat4	= apPatternDetailListTbl(55, xIdx)
			xDetailStrFormat5	= apPatternDetailListTbl(56, xIdx)
			xDetailGyoStratNum	= apPatternDetailListTbl(57, xIdx)
			xDetailGyoAddStep	= apPatternDetailListTbl(58, xIdx)
            xDetailFurikomiShiteiKbn = apPatternDetailListTbl(59, xIdx)
			Select Case CInt(xDetailIsHeaderData)
			Case 4
				xClassName = "rowFileHeader"
			Case -4
				xClassName = "rowFileFooter"
			Case -5
				xClassName = "rowFileEnd"
			Case 1
				xClassName = "rowDataHeader"
			Case 0
				xClassName = "rowDataMeisai"
			End Select
%>
			<tr id="trPatternMeisai_<% = xIdx %>" class="<% = xClassName %> nodisp">
				<td width="45px" class="cell_field cell_center">
					<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum4 txtOrder_<% = xDetailIsHeaderData%>" maxlength="4"
					 value="<% = CInt(xDetailWkOrder) * 10 %>" />
				</td>
				<td width="300px" class="cell_field">
					<span id="idColName_<% = xIdx %>"><% = xDetailViewColName %></span>
				</td>
				<td width="39px" class="cell_field cell_button">
					<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button" onclick="asjDeletePatternMeisai(<% = xIdx %>);" />
					<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
					<input type="hidden" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" value="<% = xDetailHeadColName %>" />
					<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
					<input type="hidden" name="hidIsHeaderData_<% = xIdx %>" id="hidIsHeaderData_<% = xIdx %>" value="<% = xDetailIsHeaderData %>" />
					<input type="hidden" name="selConvertKbn_<% = xIdx %>" id="selConvertKbn_<% = xIdx %>" value="<% = xDetailConvertKbn %>" />
					<input type="hidden" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>" value="<% = xDetailIsSummary %>" />
					<input type="hidden" name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>" value="<% = xDetailColType %>" />
					<input type="hidden" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" value="<% = xDetailColLength %>" />
					<input type="hidden" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" value="<% = xDetailColScale %>" />
<%			If xDetailViewColName <> "ダミー項目" And CInt(xDetailIsHeaderData) <> 4 And CInt(xDetailIsHeaderData) <> -4 And CInt(xDetailIsHeaderData) <> -5 Then %>
					<input type="hidden" name="hidColFixFlg_<% = xIdx %>" id="hidColFixFlg_<% = xIdx %>" value="0" />
<%			Else %>
					<input type="hidden" name="hidColFixFlg_<% = xIdx %>" id="hidColFixFlg_<% = xIdx %>" value="1" />
					<input type="hidden" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" value="<% = xDetailColFixValue %>" />
<%			End If %>
					<input type="hidden" name="selColFixType_<% = xIdx %>" id="selColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
					<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
					<input type="hidden" name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>" value="<% = xDetailFormat %>" />
					<input type="hidden" name="hidMeisaiDeleted_<% = xIdx %>" id="hidMeisaiDeleted_<% = xIdx %>" value="0" />
					<input type="hidden" name="hidHasuDispKbn_<% = xIdx %>" id="hidHasuDispKbn_<% = xIdx %>" value="<% = xDetailHasuDispKbn %>" />
					<input type="hidden" name="selHasuKetasu_<% = xIdx %>" id="selHasuKetasu_<% = xIdx %>" value="<% = xDetailHasuKetasu %>" />
					<input type="hidden" name="selHasuShoriKbn_<% = xIdx %>" id="selHasuShoriKbn_<% = xIdx %>" value="<% = xDetailHasuShoriKbn %>" />
					<input type="hidden" name="txtSortJun_<% = xIdx %>" id="txtSortJun_<% = xIdx %>" value="<% = xDetailSortJun %>" />
					<input type="hidden" name="selSortKbn_<% = xIdx %>" id="selSortKbn_<% = xIdx %>" value="<% = xDetailSortKbn %>"/>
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
					<input type="hidden" name="hidStrName1_<% = xIdx %>" id="hidStrName1_<% = xIdx %>" value="<% = xDetailStrName1 %>" />
					<input type="hidden" name="hidStrName2_<% = xIdx %>" id="hidStrName2_<% = xIdx %>" value="<% = xDetailStrName2 %>" />
					<input type="hidden" name="hidStrName3_<% = xIdx %>" id="hidStrName3_<% = xIdx %>" value="<% = xDetailStrName3 %>" />
					<input type="hidden" name="hidStrName4_<% = xIdx %>" id="hidStrName4_<% = xIdx %>" value="<% = xDetailStrName4 %>" />
					<input type="hidden" name="hidStrName5_<% = xIdx %>" id="hidStrName5_<% = xIdx %>" value="<% = xDetailStrName5 %>" />
					<input type="hidden" name="hidStrInput1_<% = xIdx %>" id="hidStrInput1_<% = xIdx %>" value="<% = xDetailStrInput1 %>" />
					<input type="hidden" name="hidStrInput2_<% = xIdx %>" id="hidStrInput2_<% = xIdx %>" value="<% = xDetailStrInput2 %>" />
					<input type="hidden" name="hidStrInput3_<% = xIdx %>" id="hidStrInput3_<% = xIdx %>" value="<% = xDetailStrInput3 %>" />
					<input type="hidden" name="hidStrInput4_<% = xIdx %>" id="hidStrInput4_<% = xIdx %>" value="<% = xDetailStrInput4 %>" />
					<input type="hidden" name="hidStrInput5_<% = xIdx %>" id="hidStrInput5_<% = xIdx %>" value="<% = xDetailStrInput5 %>" />
					<input type="hidden" name="hidStrFormat1_<% = xIdx %>" id="hidStrFormat1_<% = xIdx %>" value="<% = xDetailStrFormat1 %>" />
					<input type="hidden" name="hidStrFormat2_<% = xIdx %>" id="hidStrFormat2_<% = xIdx %>" value="<% = xDetailStrFormat2 %>" />
					<input type="hidden" name="hidStrFormat3_<% = xIdx %>" id="hidStrFormat3_<% = xIdx %>" value="<% = xDetailStrFormat3 %>" />
					<input type="hidden" name="hidStrFormat4_<% = xIdx %>" id="hidStrFormat4_<% = xIdx %>" value="<% = xDetailStrFormat4 %>" />
					<input type="hidden" name="hidStrFormat5_<% = xIdx %>" id="hidStrFormat5_<% = xIdx %>" value="<% = xDetailStrFormat5 %>" />
					<input type="hidden" name="txtGyoStartNum_<% = xIdx %>" id="txtGyoStartNum_<% = xIdx %>" value="<% = xDetailGyoStratNum %>"/>
					<input type="hidden" name="txtGyoAddStep_<% = xIdx %>" id="txtGyoAddStep_<% = xIdx %>" value="<% = xDetailGyoAddStep %>"/>
					
                    <input type="hidden" name="selFurikomiShiteiKbn_<% = xIdx %>" id="selFurikomiShiteiKbn_<% = xIdx %>" value="<% = xDetailFurikomiShiteiKbn %>"/>
				</td>
			</tr>
<%
		Next
	End If
%>
			</tbody>
			</table>
		</div>
	<div id="div1" class="clearfix" style="width: 840px; margin-top:5px;">
		<img src="<% = G_CON_IMG_BTN_SORT %>" alt="並び替え" class="img_button right" style="margin-top:10px;" onclick="asjSort();" />
	</div>
	</div>

	<div class="clearfix" style="width: 780px; margin-top: 10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToSelect();" />
		
		<img id="SyosaiSetteiBottom" src="<% = G_CON_IMG_BTN_SUB_GO_DETAIL %>" alt="詳細設定" class="img_button right" style="margin:5px;" onclick="asjGoDetail();" />
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
	<tbody id="tbodyAddBase">
	<tr>
		<td class="cell_field cell_center">
			<input type="text" class="txtNum3 txtOrder" id="Koumoku" maxlength="3" value="" disabled />
		</td>
		<td class="cell_field">
			<span class="ColName"></span>
		</td>
		<td class="cell_field cell_button">
			<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" class="img_button" onclick="asjRemoveColumn(this);" />
			<input type="hidden" class="hidViewColName" value="" />
			<input type="hidden" class="hidIsHeaderData" value="" />
			<input type="hidden" class="hidColType" value="" />
			<input type="hidden" class="hidColFixType" value="" />
			<input type="hidden" class="hidFormatTarget" value="" />
			<input type="hidden" class="hidKetaNum" value="" />
		</td>
	</tr>
	</tbody>
	</table>
	<input type="hidden" name="hidDispMode" value="1">
	<input type="hidden" name="hidStep">
	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionId %>">
	<input type="hidden" name="hidCreateDate" value="<% = apstrCreateDate %>">
	<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="hidType" value="<% = xType %>">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="hidKaikeiCd" value="<% = xKaikeiCd %>">
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="rdoOutSummaryType" value="<% = xOutSummaryType %>">
	<input type="hidden" name="hidBeforeDLStored" value="<% = xBeforeDLStored %>">
	<input type="hidden" name="hidExistHeaderData" value="<% = xExistHeaderData %>">
	<input type="hidden" name="rdoArchiveType" value="<% = xArchiveType %>">
	<input type="hidden" name="rdoTargetUser" value="<% = xTargetUser %>">
	<input type="hidden" name="txtManual" value="<% = xManual %>">
	<input type="hidden" name="hidKeihiKbnDispFlg" value="<% = xKeihiKbnDispFlg %>">
	<input type="hidden" name="hidShiiresakiDispFlg" value="<% = xShiiresakiDispFlg %>">
	<input type="hidden" name="hidFcOwnerDispFlg" value="<% = xFcOwnerDispFlg %>"/>
	<input type="hidden" name="hidTenpoDispFlg" value="<% = xTenpoDispFlg %>"/>
	<input type="hidden" id="hidHeaderData" value="<% = xHeaderData %>">
	<input type="hidden" name="rdoDLOutput" value="<% = Request("rdoDLOutput") %>">
	<input type="hidden" name="hidZipFlg" value="<% = xZipFlg %>">
	<input type="hidden" name="hidTsvFlg" value="<% = xTsvFlg %>">
	<input type="hidden" name="hidBackFlg" value="0">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>