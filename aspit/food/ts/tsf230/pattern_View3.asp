<!-- pattern_View3.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_View3.asp
'*  機能概要    : 会計連携ダウンロード：会計連携パターン設定HTML(詳細設定画面)
'*  備考        : 
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 12.4.6   [DL前実行ｽﾄｱﾄﾞ名]追加 by 田坂
'*              : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*              : Rev 12.5.9   yymmdd(和暦)フォーマットに対応（商奉行対応） by 吉村
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'*              : Rev 23.1.11  V2A9-486 売上日報入力の機能追加リリース後対応 by tamura
'************************************************************************

Sub asCreatePatternHtml_3()
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml_3
'*  機能概要    : 会計連携パターン設定(詳細設定画面)の処理画面作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 12.4.6   [DL前実行ｽﾄｱﾄﾞ名]追加 by 田坂
'*              : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*              : Rev 12.5.9   yymmdd(和暦)フォーマットに対応（商奉行対応） by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'*              : Rev 23.1.11  V2A9-486 売上日報入力の機能追加リリース後対応 by tamura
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

Dim xIdx
Dim xIdx2
Dim xZipFlg
Dim xTsvFlg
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
	If xZipFlg = 1 And Request("hidShoriMode") = "2" Then
		xArchiveType = "3"
	End If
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
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP4_OFF %>" alt="ステップ４：定期出力設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP5_OFF %>" alt="ステップ５：抽出条件設定" />
		</div>
	</div>
	<div class="clearfix" style="width: 798px; margin-bottom: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" style="margin:5px;" onclick="asjBackToChoice();" />
		<img src="<% = G_CON_IMG_BTN_SETTING_DOWNLOAD_TASK %>" alt="定期出力設定" class="img_button right" style="margin:5px;" onclick="asjGoStep4();"/>
	</div>
	<div id="divPatternInfo" class="clearfix" style="width:1000px">
		<input type="hidden" name="hidType" value="<% = xType %>">
		<input type="hidden" name="hidKaikeiCd" value="<% = xKaikeiCd %>">
		<input type="hidden" name="hidViewName" value="<% = xViewName %>">
		<input type="hidden" name="hidBeforeDLStored" value="<% = xBeforeDLStored %>">
		<input type="hidden" name="hidExistHeaderData" value="<% = xExistHeaderData %>">
		<input type="hidden" name="hidKeihiKbnDispFlg" value="<% = xKeihiKbnDispFlg %>">
		<input type="hidden" name="hidShiiresakiDispFlg" value="<% = xShiiresakiDispFlg %>">
		<input type="hidden" name="hidFcOwnerDispFlg" value="<% = xFcOwnerDispFlg %>"/>	
		<input type="hidden" name="hidTenpoDispFlg" value="<% = xTenpoDispFlg %>"/>	
		<input type="hidden" name="rdoDLOutput" value="<% = Request("rdoDLOutput") %>">
		<input type="hidden" name="hidZipFlg" value="<% = xZipFlg %>">
		<input type="hidden" name="hidTsvFlg" value="<% = xTsvFlg %>">
		<table id="tblPatternInfo" class="tbl_radius tbl_shadow tbl_border left">

		<tr>
			<td width="80px" class="cell_header" rowspan="2">出力形式</td>
			<td width="120px" class="cell_field" rowspan="2">
				<label><input type="radio" name="rdoOutputType" value="1" <% = cfCompareToChecked(xOutputType, 1) %> />CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="2" <% = cfCompareToChecked(xOutputType, 2) %> />固定長CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="3" <% = cfCompareToChecked(xOutputType, 3) %> />固定長</label><br />
				<% If xTsvFlg = 1 Then %>
				<label><input type="radio" name="rdoOutputType" value="4" <% = cfCompareToChecked(xOutputType, 4) %> />TSV形式</label>
				<% End If %>
			</td>
			<td width="100px" class="cell_field" rowspan="2">
				<%	If CInt(xExistHeaderData) > 0 Then %>
				<label><input type="checkbox" value="1" disabled />ヘッダ出力</label>
				<input type="hidden" name="chkOutputHeader" value="0">
				<%	Else %>
				<label><input type="checkbox" name="chkOutputHeader" value="1" <% = cfCompareToChecked(xOutputHeader, 1) %> />ヘッダ出力</label>
				<%	End If %>
			</td>
			<td width="140px" class="cell_header">ダウンロードパターン名</td>
			<td width="400px" class="cell_field">
				<input type="text" name="txtDLPatternName" id="txtDLPatternName" class="txt_100per" maxlength="30" value="<% = xDLPatternName %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header">ダウンロードファイル名</td>
			<td class="cell_field">
				<input type="text" name="txtDLFileName" id="txtDLFileName" class="txt_100per" maxlength="50" value="<% = xDLFileName %>" />
			</td>
		</tr>
<%	If xType = "1" Or xType = "2" Or xType = "3" Then %>
		<tr>
			<td class="cell_header">出力単位</td>
			<td class="cell_field" colspan="4">
				<label><input type="radio" name="rdoOutSummaryType" value="1" <% = cfCompareToChecked(xOutSummaryType, 1) %> <%= afZenginDisabled(xViewName)%> />伝票単位</label>
				<label><input type="radio" name="rdoOutSummaryType" value="2" <% = cfCompareToChecked(xOutSummaryType, 2) %> <%= afZenginDisabled(xViewName)%> />計上日集計</label>
				<label><input type="radio" name="rdoOutSummaryType" value="3" <% = cfCompareToChecked(xOutSummaryType, 3) %> />期間集計</label>
			</td>
		</tr>
<%	ElseIf xViewName = "VS_会計連携売上日報明細データ" Then '期間集計固定にする%>
		<tr>
			<td class="cell_header">出力単位</td>
			<td class="cell_field" colspan="4">
				<label><input type="radio" name="rdoOutSummaryType" value="1" disabled />伝票単位</label>
				<label><input type="radio" name="rdoOutSummaryType" value="2" disabled />計上日集計</label>
				<label><input type="radio" name="rdoOutSummaryType" value="3" checked  />期間集計</label>
			</td>
		</tr>
<%	Else %>
		<input type="hidden" name="rdoOutSummaryType" value="1">
<%	End If %>
		<tr>
			<td class="cell_header">圧縮形式</td>
			<td class="cell_field" colspan="4">
				<%
				' Zip圧縮設定かつ編集モードの場合のみ、Zip圧縮を表示
				%>
				<input type="radio" name="rdoArchiveType"id="rdoArchiveType_1"  value="1" <% = cfCompareToChecked(xArchiveType, "1") %> /><label for="rdoArchiveType_1">圧縮（CAB形式）</label>
				<% If xZipFlg = 1 And Request("hidShoriMode") = "1" Then %>
				<input type="radio" name="rdoArchiveType"id="rdoArchiveType_2"  value="2" <% = cfCompareToChecked(xArchiveType, "2") %> /><label for="rdoArchiveType_2">圧縮（ZIP形式）</label>
				<% End If %>
				<input type="radio" name="rdoArchiveType"id="rdoArchiveType_3"  value="3" <% = cfCompareToChecked(xArchiveType, "3") %> /><label for="rdoArchiveType_3">非圧縮（指定出力形式）</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">対象ユーザ</td>
			<td class="cell_field" colspan="4">
				<input type="radio" name="rdoTargetUser"id="rdoTargetUser_0"  value="0" <% = cfCompareToChecked(xTargetUser, "0") %> /><label for="rdoTargetUser_0">全店舗</label>
				<input type="radio" name="rdoTargetUser"id="rdoTargetUser_1"  value="1" <% = cfCompareToChecked(xTargetUser, "1") %> /><label for="rdoTargetUser_1">ﾛｸﾞｲﾝ店舗のみ</label>
				<input type="radio" name="rdoTargetUser"id="rdoTargetUser_2"  value="2" <% = cfCompareToChecked(xTargetUser, "2") %> /><label for="rdoTargetUser_2">ﾛｸﾞｲﾝﾕｰｻﾞのみ</label>
			</td>
		</tr>
		<tr>
			<td class="cell_header">説明</td>
			<td class="cell_field" colspan="4">
				<input type="text" name="txtManual" id="txtManual" class="txt_100per" maxlength="100" value="<% = xManual %>"/>
			</td>
		</tr>
		</table>
	</div>
	<div id="divMeisaiBlock" style="width:1750px;">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">

<%
Dim lineType
Dim types()
If CInt(xExistHeaderData) = 1 Then
	ReDim types(1)
	types(0) = 1
	types(1) = 0
ElseIf CInt(xExistHeaderData) = 3 Then
	ReDim types(3)
	types(0) = 4
	types(1) = 1
	types(2) = 0
	types(3) = -4
ElseIf CInt(xExistHeaderData) = 4 Then
	ReDim types(3)
	types(0) = 1
	types(1) = 0
	types(2) = -4
	types(3) = -5
Else
	ReDim types(0)
	types(0) = 0
End If
For Each lineType in types
%>
		<tr>
			<td width="45px" class="cell_header cell_center" nowrap>項目順</td>
			<%	If CInt(xExistHeaderData) > 0 Then %>
			<td width="80px" class="cell_header cell_center" nowrap>項目区分</td>
			<%	End If %>
			<td width="160px" class="cell_header cell_center" nowrap>ヘッダ項目名</td>
			<td width="180px" class="cell_header cell_center" nowrap>項目名</td>
			<%	If lineType = 4 Then %>
			<td width="130px" class="cell_header cell_center" colspan="2" nowrap>ヘッダ変換区分</td>
			<%	ElseIf lineType = -4 Then %>
			<td width="130px" class="cell_header cell_center" colspan="2" nowrap>フッタ変換区分</td>
			<%	ElseIf lineType = -5 Then %>
			<td width="130px" class="cell_header cell_center" colspan="2" nowrap>エンド変換区分</td>
			<%	Else %>
			<td width="130px" class="cell_header cell_center" nowrap>変換区分</td>
			<td class="cell_header cell_center" nowrap>集計区分</td>
			<%	End If %>
			<td width="60px" class="cell_header cell_center" nowrap>型</td>
			<td width="55px" class="cell_header cell_center" nowrap>桁・小数</td>
			<td width="100px" class="cell_header cell_center" nowrap>小数点以下<br />桁数処理</td>
			<td width="60px" class="cell_header cell_center" nowrap>固定値</td>
			<td width="55px" class="cell_header cell_center" nowrap>連番開始<br />番号</td>
			<td width="55px" class="cell_header cell_center" nowrap>連番加算<br />ステップ</td>
			<td width="100px" class="cell_header cell_center" nowrap>フォーマット</td>
			<td width="80px" class="cell_header cell_center" nowrap>計算式</td>
			<td width="80px" class="cell_header cell_center" nowrap>文字列結合</td>
			<td width="85px" class="cell_header cell_center" nowrap>ソート順</td>
            <%  If InStr(xViewName, "全銀" ) > 0 Then %>
                <td width="85px" class="cell_header cell_center" nowrap>振込指定区分</td>
            <%  End If %>
			<td width="26px" class="cell_header cell_center" nowrap>選択</td>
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
			xDetailConvertKbn	 = apPatternDetailListTbl(9, xIdx)
			xDetailIsSummary	 = apPatternDetailListTbl(10, xIdx)
			xDetailIsHeaderData	 = apPatternDetailListTbl(11, xIdx)
			xDetailColFixType	 = apPatternDetailListTbl(12, xIdx)
			xDetailFormatTarget	 = apPatternDetailListTbl(13, xIdx)
			xDetailHasuDispKbn	 = apPatternDetailListTbl(14, xIdx)
			xDetailHasuKetasu	 = apPatternDetailListTbl(15, xIdx)
			xDetailHasuShoriKbn	 = apPatternDetailListTbl(16, xIdx)
			xDetailSortJun		 = cfIIf(apPatternDetailListTbl(18, xIdx) = "0","",apPatternDetailListTbl(17, xIdx))
			xDetailSortKbn		 = apPatternDetailListTbl(18, xIdx)
			xDetailCalcName1	 = apPatternDetailListTbl(19, xIdx)
			xDetailCalcName2	 = apPatternDetailListTbl(20, xIdx)
			xDetailCalcName3	 = apPatternDetailListTbl(21, xIdx)
			xDetailCalcName4	 = apPatternDetailListTbl(22, xIdx)
			xDetailCalcName5	 = apPatternDetailListTbl(23, xIdx)
			xDetailOperater1	 = apPatternDetailListTbl(24, xIdx)
			xDetailOperater2	 = apPatternDetailListTbl(25, xIdx)
			xDetailOperater3	 = apPatternDetailListTbl(26, xIdx)
			xDetailOperater4	 = apPatternDetailListTbl(27, xIdx)
			xDetailLeftKakko1	 = apPatternDetailListTbl(28, xIdx)
			xDetailLeftKakko2	 = apPatternDetailListTbl(29, xIdx)
			xDetailLeftKakko3	 = apPatternDetailListTbl(30, xIdx)
			xDetailLeftKakko4	 = apPatternDetailListTbl(31, xIdx)
			xDetailRightKakko2	 = apPatternDetailListTbl(32, xIdx)
			xDetailRightKakko3	 = apPatternDetailListTbl(33, xIdx)
			xDetailRightKakko4	 = apPatternDetailListTbl(34, xIdx)
			xDetailRightKakko5	 = apPatternDetailListTbl(35, xIdx)
			xDetailCalcInput1	 = apPatternDetailListTbl(36, xIdx)
			xDetailCalcInput2	 = apPatternDetailListTbl(37, xIdx)
			xDetailCalcInput3	 = apPatternDetailListTbl(38, xIdx)
			xDetailCalcInput4	 = apPatternDetailListTbl(39, xIdx)
			xDetailCalcInput5	 = apPatternDetailListTbl(40, xIdx)
			xDetailFormula	     = apPatternDetailListTbl(41, xIdx)
			xDetailStrName1		 = apPatternDetailListTbl(42, xIdx)
			xDetailStrName2		 = apPatternDetailListTbl(43, xIdx)
			xDetailStrName3		 = apPatternDetailListTbl(44, xIdx)
			xDetailStrName4		 = apPatternDetailListTbl(45, xIdx)
			xDetailStrName5		 = apPatternDetailListTbl(46, xIdx)
			xDetailStrInput1	 = apPatternDetailListTbl(47, xIdx)
			xDetailStrInput2	 = apPatternDetailListTbl(48, xIdx)
			xDetailStrInput3	 = apPatternDetailListTbl(49, xIdx)
			xDetailStrInput4	 = apPatternDetailListTbl(50, xIdx)
			xDetailStrInput5	 = apPatternDetailListTbl(51, xIdx)
			xDetailStrFormat1	 = apPatternDetailListTbl(52, xIdx)
			xDetailStrFormat2	 = apPatternDetailListTbl(53, xIdx)
			xDetailStrFormat3	 = apPatternDetailListTbl(54, xIdx)
			xDetailStrFormat4	 = apPatternDetailListTbl(55, xIdx)
			xDetailStrFormat5	 = apPatternDetailListTbl(56, xIdx)
			xDetailGyoStratNum	 = apPatternDetailListTbl(57, xIdx)
			xDetailGyoAddStep	 = apPatternDetailListTbl(58, xIdx)
            xDetailFurikomiShiteiKbn = apPatternDetailListTbl(59, xIdx)
			
            If Not IsNull(xDetailColFixType) Then
			    If CStr(xDetailColFixType) = P_CON_DL_FIX_TYPE_KBN_TARGET_PERIOD_LAST_DAY Then
			        xDetailFormatTarget = True
			    End If
            End If
			
			If xOutputType = 1 Or xOutputType = 4 Then
				If CInt(xDetailColLength) = 0 Then
					xDetailColLength = NULL
				End if
			End if
			If CInt(xDetailColScale) = 0 Then
				xDetailColScale = NULL
			End if
			If CInt(xDetailIsHeaderData) = lineType Then
%>
		<tr id="trPatternMeisai_<% = xIdx %>">
			<td class="cell_field cell_center" nowrap>
				<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
				<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum4" maxlength="4"
				 value="<% = CInt(xDetailWkOrder) * 10 %>" />
			</td>
			<%	If CInt(xExistHeaderData) > 0 Then %>
			<td class="cell_field cell_center" nowrap>
				<%
					Select Case CInt(xDetailIsHeaderData)
					Case 1
						Response.Write "伝票ヘッダ"
					Case 4
						Response.Write "ファイルヘッダ"
					Case -4
						Response.Write "ファイルフッタ"
					Case -5
						Response.Write "ファイルエンド"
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
			<%	If lineType = 4 Or lineType = -4 Or lineType = -5 Then %>
			<td class="cell_field" colspan="2" nowrap>
                <select name="selColFixType_<% = xIdx %>" id="selColFixType_<% = xIdx %>" class="sel_100per">
                    <option value="0" <% = cfCompareToSelected(xDetailColFixType, 0) %>>固定値</option>
                    <%  If lineType = 4 Or lineType = -4 Then %>
                    <option value="1" <% = cfCompareToSelected(xDetailColFixType, 1) %>>データ処理日付</option>
                    <option value="2" <% = cfCompareToSelected(xDetailColFixType, 2) %>>データ処理時間</option>
                    <option value="3" <% = cfCompareToSelected(xDetailColFixType, 3) %>>企業コード</option>
                    <%  End If %>
                    <%  If lineType = -4 Then %>
                    <option value="4" <% = cfCompareToSelected(xDetailColFixType, 4) %>>レコード件数</option>
                        <%  If InStr(xViewName, "全銀" ) > 0 Then %>
                        <option value="5" <% = cfCompareToSelected(xDetailColFixType, 5) %>>合計金額(振込指定区分適用)</option>
                        <%  End If %>
                    <%  End If %>
                </select>
			</td>
			<%	Else %>
			<td class="cell_field" nowrap>
<%			If IsNull(xDetailColFixType) Then %>
				<select name="selConvertKbn_<% = xIdx %>" id="selConvertKbn_<% = xIdx %>">
					<% Call csMakeTblList2(apConvertKbnListTbl, apConvertKbnListCnt, 0, 1, xDetailConvertKbn, "") %>
				</select>
<%			Else %>
				&nbsp;
<%			End If %>
				<input type="hidden" name="selColFixType_<% = xIdx %>" id="selColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
			</td>
			<td class="cell_field" nowrap>
<%			If ( IsNull(xDetailColFixType) Or xDetailViewColName ="計算式" ) And xDetailColType <> "1" Then %>
				<label id="lblIsSummary_<% = xIdx %>">
					<input type="checkbox" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>"
					 value="1" <% = cfCompareToChecked(xDetailIsSummary, 1) %> />集計
				</label>
<%			Else %>
				&nbsp;
<%			End If %>
			</td>
			<%	End If %>
			<td class="cell_field" nowrap>
				<% If xDetailViewColName <> "改行" Then %>
				<select name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>" style="width:64px;">
					<%'常にどちらかを選択可能に %>
					<%' If ( xDetailColType = "0" Or xDetailViewColName = "ダミー項目" Or xDetailViewColName = "連番" Or xDetailViewColName = "連番(前回出力時の番号を保持)" Or xDetailViewColName = "計算式" ) And xDetailViewColName <> "文字列結合" Then %>
					<option value="0" <% = cfCompareToSelected(xDetailColType, 0) %>>数値</option>
					<%' End If %>
					<%' If xDetailViewColName <> "連番" And xDetailViewColName <> "連番(前回出力時の番号を保持)" And xDetailViewColName <> "計算式" Then %>
					<option value="1" <% = cfCompareToSelected(xDetailColType, 1) %>>文字列</option>
					<%' End If %>
				</select>
				<% End If %>
			</td>
			<td class="cell_field cell_center" nowrap>
				<% If xDetailViewColName <> "改行" Then %>
				<input type="text" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailColLength %>" />
				<input type="text" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" class="txtNum1" style="width:15px;" maxlength="1"
				 value="<% = xDetailColScale %>" onblur="asChangeScale(<% = xIdx %>)"/>
				<% End If %>
			</td>
			<td class="cell_field" nowrap>
				<input type="hidden" name="hidHasuDispKbn_<% = xIdx %>" id="hidHasuDispKbn_<% = xIdx %>" value="<%= xDetailHasuDispKbn %>">
				<% If xDetailHasuDispKbn = "1" Or xDetailViewColName = "計算式" Then %>
				<select name="selHasuKetasu_<% = xIdx %>" id="selHasuKetasu_<% = xIdx %>">
					<option value="0" <% = cfCompareToSelected(xDetailHasuKetasu, 0) %>></option>
					<option value="1" <% = cfCompareToSelected(xDetailHasuKetasu, 1) %>>第一位</option>
					<option value="2" <% = cfCompareToSelected(xDetailHasuKetasu, 2) %>>第二位</option>
					<option value="3" <% = cfCompareToSelected(xDetailHasuKetasu, 3) %>>第三位</option>
					<option value="4" <% = cfCompareToSelected(xDetailHasuKetasu, 4) %>>第四位</option>
					<option value="5" <% = cfCompareToSelected(xDetailHasuKetasu, 5) %>>第五位</option>
				</select>
				<select name="selHasuShoriKbn_<% = xIdx %>" id="selHasuShoriKbn_<% = xIdx %>">
					<option value="0" <% = cfCompareToSelected(xDetailHasuShoriKbn, 0) %>></option>
					<option value="1" <% = cfCompareToSelected(xDetailHasuShoriKbn, 1) %>>切り上げ</option>
					<option value="2" <% = cfCompareToSelected(xDetailHasuShoriKbn, 2) %>>四捨五入</option>
					<option value="3" <% = cfCompareToSelected(xDetailHasuShoriKbn, 3) %>>切り捨て</option>
				</select>
				<% End If %>
			</td>
			<td class="cell_field" nowrap>
<%			If xDetailViewColName <> "ダミー項目" And CInt(xDetailIsHeaderData) <> 4 And CInt(xDetailIsHeaderData) <> -4 And CInt(xDetailIsHeaderData) <> -5 Then %>
				<input type="hidden" name="hidColFixFlg_<% = xIdx %>" id="hidColFixFlg_<% = xIdx %>" value="0" />
				&nbsp;
<%			Else %>
				<input type="hidden" name="hidColFixFlg_<% = xIdx %>" id="hidColFixFlg_<% = xIdx %>" value="1" />
				<input type="text" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" maxlength="30"
				 value="<% = xDetailColFixValue %>" />
<%			End If %>
			</td>
<%			If xDetailViewColName = "連番" Or xDetailViewColName = "連番(前回出力時の番号を保持)" Then %>
			<td class="cell_field cell_center" nowrap>
				<input type="text" name="txtGyoStartNum_<% = xIdx %>" id="txtGyoStartNum_<% = xIdx %>" class="txtNum9" maxlength="9" value="<% = xDetailGyoStratNum %>" />
			</td>
			<td class="cell_field cell_center" nowrap>
				<input type="text" name="txtGyoAddStep_<% = xIdx %>" id="txtGyoAddStep_<% = xIdx %>" class="txtNum2" maxlength="2" value="<% = xDetailGyoAddStep %>" >
			</td>
<%			Else %>
			<td class="cell_field" nowrap></td>
			<td class="cell_field" nowrap></td>
<%			End If %>
			<td class="cell_field" nowrap>
				<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
<%			If xDetailFormatTarget Then %>
				<select name="selColFormat_<% = xIdx %>" id="selColFormat_<% = xIdx %>">
					<option value="0" <% = cfCompareToSelected(xDetailFormat, 0) %>>変換なし</option>
					<option value="3" <% = cfCompareToSelected(xDetailFormat, 3) %>>yyyy/mm/dd</option>
					<option value="4" <% = cfCompareToSelected(xDetailFormat, 4) %>>yyyy.mm.dd </option>
					<option value="5" <% = cfCompareToSelected(xDetailFormat, 5) %>>hyy/mm/dd(和暦)</option>
					<option value="6" <% = cfCompareToSelected(xDetailFormat, 6) %>>hyy.mm.dd(和暦)</option>
					<option value="7" <% = cfCompareToSelected(xDetailFormat, 7) %>>yyyymmdd</option>
					<option value="8" <% = cfCompareToSelected(xDetailFormat, 8) %>>yymmdd</option>
					<option value="9" <% = cfCompareToSelected(xDetailFormat, 9) %>>yyyy</option>
					<option value="10" <% = cfCompareToSelected(xDetailFormat, 10) %>>yy</option>
					<option value="11" <% = cfCompareToSelected(xDetailFormat, 11) %>>hyy(和暦)</option>
					<option value="12" <% = cfCompareToSelected(xDetailFormat, 12) %>>mm</option>
					<option value="13" <% = cfCompareToSelected(xDetailFormat, 13) %>>dd</option>
					<option value="14" <% = cfCompareToSelected(xDetailFormat, 14) %>>yymmdd(和暦)</option>
					<option value="15" <% = cfCompareToSelected(xDetailFormat, 15) %>>yymmdd(和暦・空白埋め)</option>
				</select>
<%			Else %>
				&nbsp;
<%			End If %>
			</td>
			<td class="cell_field" nowrap>
				<% If xDetailViewColName = "計算式" Then %>
				<img src="<% = G_CON_IMG_BTN_SUB_CONFIG_FORMULA %>" alt="計算式設定" class="img_button"
				 onclick="asjOpenPopup_ConfigFormula(<% = xIdx %>);" />					
				<% End If %>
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
			<td class="cell_field" nowrap>
				<% If xDetailViewColName = "文字列結合" Then %>
				<img src="<% = G_CON_IMG_BTN_SUB_CONFIG_STRING %>" alt="文字列設定" class="img_button"
				 onclick="asjOpenPopup_ConfigString(<% = xIdx %>);" />					
				<% End If %>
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
			</td>
			<td class="cell_field" nowrap>
				<% If IsNull(xDetailColFixType) Then %>
				<input type="text" class="txtNum3" id="txtSortJun_<% = xIdx %>" name="txtSortJun_<% = xIdx %>" maxlength="3" value="<% = xDetailSortJun %>" nowrap/>
				<select id="selSortKbn_<% = xIdx %>" name="selSortKbn_<% = xIdx %>">
					<option <% = cfCompareToSelected(xDetailSortKbn, 0)%>></option>
					<option value="1" <% = cfCompareToSelected(xDetailSortKbn, 1) %>>昇順</option>
					<option value="2" <% = cfCompareToSelected(xDetailSortKbn, 2) %>>降順</option>					
				</select>
				<% End If %>
			</td>
            <%  If InStr(xViewName, "全銀" ) > 0 Then %>
                <td class="cell_field" nowrap>
                    <% If xDetailFurikomiShiteiKbn > "0" Then %>
                        <select id="selFurikomiShiteiKbn_<% = xIdx %>" name="selFurikomiShiteiKbn_<% = xIdx %>">
                            <option value="1" <% = cfCompareToSelected(xDetailFurikomiShiteiKbn, 1)%>>電信</option>
                            <option value="2" <% = cfCompareToSelected(xDetailFurikomiShiteiKbn, 2)%>>文書</option>
                        </select>
                    <% End If %>
                </td>
            <% End If %>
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
	<div class="clearfix" style="width: 850px; margin-top: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" onclick="asjBackToChoice();" />
	</div>
	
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
			<td width="160px" class="cell_header cell_left">ヘッダ項目名</td>
			<td class="cell_field"><span id="idConfigFormulaLayerMeisai_HeadColName"></span></td>
		</tr>
		</table>
		
		<table width="650px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<tr>
			<td width="160px" class="cell_header cell_left">計算項目１</td>
			<td width="380px" class="cell_field">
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
			<td class="cell_header cell_left">計算項目１～２の計算記号</td>
			<td class="cell_field" colspan="2">
			    <table>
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
			<td class="cell_header cell_left">計算項目２</td>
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
			<td class="cell_header cell_left">計算項目２～３の計算記号</td>
			<td class="cell_field" colspan="2">
			    <table>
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
			<td class="cell_header cell_left">計算項目３</td>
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
			<td class="cell_header cell_left">計算項目３～４の計算記号</td>
			<td class="cell_field" colspan="2">
			    <table>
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
			<td class="cell_header cell_left">計算項目４</td>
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
			<td class="cell_header cell_left">計算項目４～５の計算記号</td>
			<td class="cell_field" colspan="2">
			    <table>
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
			<td class="cell_header cell_left">計算項目５</td>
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
			<td class="cell_field cell_left" style="vertical-align: middle;"><span id="idConfigFormulaLayerMeisai_Formula"></span></td>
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
'--------------------------------------------------
' 文字列項目追加画面（レイヤ）
'--------------------------------------------------
%>
<div id="divConfigStringLayer" class="PopupWrapper">
	<div id="div_convert_sub_title_StringLayer" class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">文字列項目追加</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<div id="idConfigStringLayerMeisai" class="clearfix" style="padding: 5px;">
		<table width="650px" class="tbl_radius tbl_shadow tbl_border">

		<tr align="left">
			<td width="80px" class="cell_header cell_left">ヘッダ項目名</td>
			<td class="cell_field"><span id="idConfigStringLayerMeisai_HeadColName"></span></td>
		</tr>
		</table>

		<table width="650px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<tr>
			<td width="80px" class="cell_header cell_left">文字列項目１</td>
			<td width="370px" class="cell_field">
				<select id="selConfigStringLayerMeisai_StrName1" style="width:200px" onchange="asjTxtDisabled_String(this);asjFormatString_ConfigString();">
					<% Call csMakeTblList2(apStringItemNameTbl, apStringItemNameCnt, 0, 0, "", "") %>
				</select>
				<% Call csMakeFormatListHtml(1,xDetailStrFormat1) %>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigStringLayerMeisai_Input1" class="txt_100per" maxlength="30" onblur="asjFormatString_ConfigString();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">文字列項目２</td>
			<td class="cell_field">
				<select id="selConfigStringLayerMeisai_StrName2" style="width:200px" onchange="asjTxtDisabled_String(this);asjFormatString_ConfigString();">
					<% Call csMakeTblList2(apStringItemNameTbl, apStringItemNameCnt, 0, 0, "", "") %>
				</select>
				<% Call csMakeFormatListHtml(2,xDetailStrFormat2) %>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigStringLayerMeisai_Input2" class="txt_100per" maxlength="30" onblur="asjFormatString_ConfigString();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">文字列項目３</td>
			<td class="cell_field">
				<select id="selConfigStringLayerMeisai_StrName3" style="width:200px" onchange="asjTxtDisabled_String(this);asjFormatString_ConfigString();">
					<% Call csMakeTblList2(apStringItemNameTbl, apStringItemNameCnt, 0, 0, "", "") %>
				</select>
				<% Call csMakeFormatListHtml(3,xDetailStrFormat3) %>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigStringLayerMeisai_Input3" class="txt_100per" maxlength="30" onblur="asjFormatString_ConfigString();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">文字列項目４</td>
			<td class="cell_field">
				<select id="selConfigStringLayerMeisai_StrName4" style="width:200px" onchange="asjTxtDisabled_String(this);asjFormatString_ConfigString();">
					<% Call csMakeTblList2(apStringItemNameTbl, apStringItemNameCnt, 0, 0, "", "") %>
				</select>
				<% Call csMakeFormatListHtml(4,xDetailStrFormat4) %>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigStringLayerMeisai_Input4" class="txt_100per" maxlength="30" onblur="asjFormatString_ConfigString();" maxlength="10" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">文字列項目５</td>
			<td class="cell_field">
				<select id="selConfigStringLayerMeisai_StrName5" style="width:200px" onchange="asjTxtDisabled_String(this);asjFormatString_ConfigString();">
					<% Call csMakeTblList2(apStringItemNameTbl, apStringItemNameCnt, 0, 0, "", "") %>
				</select>
				<% Call csMakeFormatListHtml(5,xDetailStrFormat5) %>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigStringLayerMeisai_Input5" class="txt_100per" maxlength="30" onblur="asjFormatString_ConfigString();" maxlength="10" value="" disabled />
			</td>
		</tr>
		</table>

		<table width="650px" height="50px" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
		<tr>
			<td class="cell_field cell_left" style="vertical-align: middle;"><span id="idConfigStringLayerMeisai_String"></span></td>
		</tr>
		</table>

		<div style="width: 95%; margin-top:10px;">
			<input type="hidden" id="hidConfigStringLayerMeisai_Index" />
			<img src="<% = G_CON_IMG_BTN_SUB_SETTEI %>" id="imgConvertSubSave_String" alt="設定" class="img_right img_button" onclick="asjSave_ConfigString();" />
		</div>
	</div>
	<%
	For xIdx = 1 To apStringItemNameCnt
	%>
	<input type="hidden" id="hidStringItem_<% = xIdx %>" value="<% = apStringItemNameTbl(1,xIdx-1) %>" />
	<%
	Next
		
	%>
	<input type="hidden" name="hidConfigStringErrNo" id="hidConfigStringErrNo" value="0" />
	<input type="hidden" name="hidSetItemName_String" id="hidSetItemName_String" value="<%=apSetItemName %>" />
	<input type="hidden" name="hidStringItemList" id="hidStringItemList" value="<%=apStringItemNameCnt %>" />
</div>
<%
End Sub


Sub csMakeFormatListHtml(ByVal vIdx, ByVal vDetailStrFormat)
'************************************************************************
'*	関数名			: Sub csMakeFormatListHtml
'*	機能概要		: フォーマットリスト作成
'*	引数			: ByVal:vIdx 項目Index
'*					: ByVal:vDetailStrFormat 文字列フォーマット
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
	<select id="selConfigStringLayerMeisai_StrFormat<% = vIdx %>" width="180px" disabled>
		<option value="0" <% = cfCompareToSelected(vDetailStrFormat, 0) %>>変換なし</option>
		<option value="3" <% = cfCompareToSelected(vDetailStrFormat, 3) %>>yyyy/mm/dd</option>
		<option value="4" <% = cfCompareToSelected(vDetailStrFormat, 4) %>>yyyy.mm.dd </option>
		<option value="5" <% = cfCompareToSelected(vDetailStrFormat, 5) %>>hyy/mm/dd(和暦)</option>
		<option value="6" <% = cfCompareToSelected(vDetailStrFormat, 6) %>>hyy.mm.dd(和暦)</option>
		<option value="7" <% = cfCompareToSelected(vDetailStrFormat, 7) %>>yyyymmdd</option>
		<option value="8" <% = cfCompareToSelected(vDetailStrFormat, 8) %>>yymmdd</option>
		<option value="9" <% = cfCompareToSelected(vDetailStrFormat, 9) %>>yyyy</option>
		<option value="10" <% = cfCompareToSelected(vDetailStrFormat, 10) %>>yy</option>
		<option value="11" <% = cfCompareToSelected(vDetailStrFormat, 11) %>>hyy(和暦)</option>
		<option value="12" <% = cfCompareToSelected(vDetailStrFormat, 12) %>>mm</option>
		<option value="13" <% = cfCompareToSelected(vDetailStrFormat, 13) %>>dd</option>
		<option value="14" <% = cfCompareToSelected(vDetailStrFormat, 14) %>>yymmdd(和暦)</option>
		<option value="15" <% = cfCompareToSelected(vDetailStrFormat, 15) %>>yymmdd(和暦・空白埋め)</option>
	</select>
<%
End Sub
%>