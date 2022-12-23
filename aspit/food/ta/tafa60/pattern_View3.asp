<!-- pattern_View3.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View3.asp
'*	機能概要		: 売上データダウンロード：売上データパターン設定HTML(詳細設定画面)
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 18.6.20  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*                  : Rev 20.6.18  No.119 【売上データダウンロード】FL管理用データの計算式に応援時間と人件費追加させる（s-1051）by 力久
'*              	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'*                  : Rev 22.12.21 V2A9-405 レスポンス向上対応（s-1180） by 白水
'************************************************************************

Sub asCreatePatternHtml_3()
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml_3
'*	機能概要		: 売上データパターン設定(詳細設定画面)の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'* 					: Rev 16.8.18  項目順の入力可能範囲を修正 by 藤本
'*                  : Rev 18.6.20  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*              	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'*                  : Rev 22.12.21 V2A9-405 レスポンス向上対応（s-1180） by 白水
'************************************************************************
Dim xDLPatternName		'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xDLTarget			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[DL対象]
Dim xDLFileName			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xTenpoDateCntControl '[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[店舗日付件数制御]
Dim xDLFileKbn			'[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[区分]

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

Dim xDetailConvKbn		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailKirisuteBubun'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾃﾞｰﾀ切捨て部分]
Dim xDetailKirisuteKeta	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾃﾞｰﾀ切捨て桁数]
Dim xDetailKirisuteHoho	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾃﾞｰﾀ切捨て方法]
Dim xDetailSort			'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ｿｰﾄ優先順]
Dim xDetailSortType		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ｿｰﾄ方法]
Dim xDetailColType_Sys	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ｼｽﾃﾑ項目型]
    
Dim xCalcHiritsu	    '[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算実施区分]
Dim xDetailCalcName1	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名1]
Dim xDetailCalcName2	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名2]
Dim xDetailCalcName3	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名3]
Dim xDetailCalcName4	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名4]
Dim xDetailCalcName5	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名5]
Dim xDetailCalcName6	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名6]
Dim xDetailOperater1	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子1]
Dim xDetailOperater2	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子2]
Dim xDetailOperater3	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子3]
Dim xDetailOperater4	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子4]
Dim xDetailOperater5	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子5]

Dim xDetailLeftKakko1	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧1]
Dim xDetailLeftKakko2	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧2]
Dim xDetailLeftKakko3	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧3]
Dim xDetailLeftKakko4	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧4]
Dim xDetailLeftKakko5	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧5]
Dim xDetailRightKakko2	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧2]
Dim xDetailRightKakko3	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧3]
Dim xDetailRightKakko4	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧4]
Dim xDetailRightKakko5	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧5]
Dim xDetailRightKakko6	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧6]
Dim xDetailCalcInput1	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値1]
Dim xDetailCalcInput2	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値2]
Dim xDetailCalcInput3	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値3]
Dim xDetailCalcInput4	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値4]
Dim xDetailCalcInput5	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値5]
Dim xDetailCalcInput6	'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値6]

Dim xDetailCdDes		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[CD指定]
Dim xDetailCdDesKbn		'[WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[CD指定区分]

Dim xIdx
Dim xIdx2

	xDLPatternName		 = Request("txtDLPatternName")
	xOutputType			 = Request("rdoOutputType")
	xOutputHeader		 = Request("chkOutputHeader")
	xDLFileName			 = Request("txtDLFileName")
	xViewName			 = Request("hidViewName")
	xDLFileKbn			 = Request("hidDLFileKbn")
    xDLTarget            = CLng(Request("rdoDLTarget"))
    xTenpoDateCntControl = CLng(Request("hidTenpoDateCntControl"))
	
	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>

<%'Ajaxメッセージ用%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>

<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
	<div class="div_sub_title clearfix">
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP1_OFF %>" alt="ステップ１：パターン選択" title="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_OFF %>" alt="ステップ２：項目選択" title="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_ON %>" alt="ステップ３：詳細設定" title="ステップ３：詳細設定" />
		</div>
	</div>
	<div class="clearfix" style="width: 850px; margin-bottom: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" title="戻る" class="img_button left" onclick="asjBackToChoice();" />
	</div>
	<div id="divPatternInfo" class="clearfix" style="width: 850px">
		<input type="hidden" name="hidViewName" value="<% = xViewName %>">
		<input type="hidden" name="hidDLFileKbn" value="<% = xDLFileKbn %>">
		<table id="tblPatternInfo" class="tbl_radius tbl_shadow tbl_border left">
		<tr>
			<td class="common_search_cell_header" rowspan="2" style="width:100px;">出力形式</td>
			<td class="cell_field" rowspan="2" style="width:160px;">
				<label><input type="radio" name="rdoOutputType" value="<% cwStr(P_CON_OUTPUT_TYPE_CSV) %>" <% = cfCompareToChecked(xOutputType, P_CON_OUTPUT_TYPE_CSV) %> />CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="<% cwStr(P_CON_OUTPUT_TYPE_FIXEDCSV) %>" <% = cfCompareToChecked(xOutputType, P_CON_OUTPUT_TYPE_FIXEDCSV) %> />固定長CSV形式</label><br />
				<label><input type="radio" name="rdoOutputType" value="<% cwStr(P_CON_OUTPUT_TYPE_FIXED) %>" <% = cfCompareToChecked(xOutputType, P_CON_OUTPUT_TYPE_FIXED) %> />固定長</label>
			</td>
			
			<td class="cell_field" rowspan="2"  style="width:110px;">
				<label><input type="checkbox" name="chkOutputHeader" value="1" <% = cfCompareToChecked(xOutputHeader, 1) %>/>ヘッダ出力</label>
			</td>
			<td class="common_search_cell_header"  style="width:150px;">ダウンロードパターン名</td>
			<td class="cell_field" style="width:215px;">
				<input type="text" name="txtDLPatternName" id="txtDLPatternName" class="txt_100per" maxlength="50" value="<% = xDLPatternName %>" />
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">ダウンロードファイル名</td>
			<td class="cell_field">
				<input type="text" name="txtDLFileName" id="txtDLFileName" class="txt_100per" maxlength="50" value="<% = xDLFileName %>" />
			</td>
		</tr>
<%	If apstrComType = CON_SV Then %>
		<input type="hidden" name="rdoDLTarget" value="2">
<%	Else %>
		<tr>
			<td class="common_search_cell_header">対象ユーザ</td>
			<td class="cell_field" colspan="4">
				<%	If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
				<label><input type="radio" name="rdoDLTarget" value="<% = P_CON_TARGET_ALL_TENPO %>" <% = cfCompareToChecked(xDLTarget, P_CON_TARGET_ALL_TENPO) %> />全店舗利用可能</label>
				<%
					Else
						If xDLTarget = P_CON_TARGET_ALL_TENPO Then
							xDLTarget = P_CON_TARGET_LOGIN_TENPO
						End If
					End If %>
				<label><input type="radio" name="rdoDLTarget" value="<% = P_CON_TARGET_LOGIN_TENPO %>" <% = cfCompareToChecked(xDLTarget, P_CON_TARGET_LOGIN_TENPO) %> />作成した店舗のみ利用可能</label>
				<label><input type="radio" name="rdoDLTarget" value="<% = P_CON_TARGET_LOGIN_USER %>" <% = cfCompareToChecked(xDLTarget, P_CON_TARGET_LOGIN_USER) %> />作成したユーザーのみ利用可能</label>
			</td>
		</tr>
<%	End If %>
		</table>
	</div>
	<div id="divMeisaiBlock">
		<table id="tblPatternMeisai" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;width:1760px;">
		<tr>
			<td class="common_search_cell_header cell_center" >項目順</td>
			<td class="common_search_cell_header cell_center" >ヘッダ項目名</td>
			<td class="common_search_cell_header cell_center" >項目名</td>
			<td class="common_search_cell_header cell_center" >変換区分</td>
			<td class="common_search_cell_header cell_center" >集計区分</td>
			<td class="common_search_cell_header cell_center" >型</td>
			<td class="common_search_cell_header cell_center" >データ切捨て</td>
			<td class="common_search_cell_header cell_center" >桁・小数</td>
			<td class="common_search_cell_header cell_center" >固定出力区分</td>
			<td class="common_search_cell_header cell_center" >固定値</td>
			<td class="common_search_cell_header cell_center" >フォーマット</td>
			<td class="common_search_cell_header cell_center" >計算式</td>
			<td class="common_search_cell_header cell_center" >CD指定</td>
			<td class="common_search_cell_header cell_center" >ソート順</td>
			<td class="common_search_cell_header cell_center" >選択</td>
		</tr>
<%
	If apPatternDetailListCnt > 0 Then
		For xIdx = 0 To UBound(apPatternDetailListTbl, 2)
			xDetailColCd		 = apPatternDetailListTbl(0, xIdx)	'項目CD
			xDetailWkOrder		 = apPatternDetailListTbl(1, xIdx)	'wk項目順
			xDetailHeadColName	 = apPatternDetailListTbl(2, xIdx)	'ﾍｯﾀﾞ項目名
			xDetailViewColName	 = apPatternDetailListTbl(3, xIdx)	'対象View項目名
			xDetailColType		 = apPatternDetailListTbl(4, xIdx)	'項目型
			xDetailColFixType	 = CLng(apPatternDetailListTbl(5, xIdx))	'固定出力区分
			
			xDetailColFixValue	 = apPatternDetailListTbl(6, xIdx)	'固定出力内容
			xDetailColLength	 = CLng(apPatternDetailListTbl(7, xIdx))	'出力桁数
			xDetailColScale		 = CLng(apPatternDetailListTbl(8, xIdx))	'出力小数点桁数
			xDetailFormat		 = apPatternDetailListTbl(9, xIdx)	'出力ﾌｫｰﾏｯﾄ
			xDetailIsSummary	 = apPatternDetailListTbl(10, xIdx)	'集計対象
			xDetailFormatTarget	 = CLng(cfNullToDefault(apPatternDetailListTbl(11, xIdx),0)) 'ﾌｫｰﾏｯﾄ対象

			'変換区分
			if (IsNull(apPatternDetailListTbl(12, xIdx))) then
				xDetailConvKbn	= ""
			else
				xDetailConvKbn	= apPatternDetailListTbl(12, xIdx)	
			end if
			
				
			'ﾃﾞｰﾀ切捨て部分
			If (apPatternDetailListTbl(13, xIdx) = "0" or IsNull(apPatternDetailListTbl(13, xIdx))) Then
				xDetailKirisuteBubun	= "0"
			Else
				xDetailKirisuteBubun	= apPatternDetailListTbl(13, xIdx)	
			End If			
			
			
			'ﾃﾞｰﾀ切捨て桁数
			If (apPatternDetailListTbl(14, xIdx) = "0" or IsNull(apPatternDetailListTbl(14, xIdx))) Then
				xDetailKirisuteKeta	= ""
			Else
				xDetailKirisuteKeta	= apPatternDetailListTbl(14, xIdx)	
			End If
						
			'ﾃﾞｰﾀ切捨て方法
			If (apPatternDetailListTbl(15, xIdx) = "0" or IsNull(apPatternDetailListTbl(15, xIdx))) Then
				xDetailKirisuteHoho			= "0"
			Else
				xDetailKirisuteHoho			= apPatternDetailListTbl(15, xIdx)	
			End If
						
			'ｿｰﾄ優先順
			If (apPatternDetailListTbl(16, xIdx) = "0" or IsNull(apPatternDetailListTbl(16, xIdx))) Then
				xDetailSort			= ""
			Else
				xDetailSort			= apPatternDetailListTbl(16, xIdx)	
			End If

			'ｿｰﾄ方法
			If (apPatternDetailListTbl(17, xIdx) ="0" or IsNull(apPatternDetailListTbl(17, xIdx))) Then
				xDetailSortType		= "0"
			Else
				xDetailSortType		= apPatternDetailListTbl(17, xIdx)	
			End If
				
			xDetailColType_Sys		= CLng(apPatternDetailListTbl(18, xIdx))	'ｼｽﾃﾑ項目型
		
            '計算式項目
            xCalcHiritsu         = apPatternDetailListTbl(19, xIdx)
			xDetailCalcName1	 = apPatternDetailListTbl(20, xIdx)
			xDetailCalcName2	 = apPatternDetailListTbl(21, xIdx)
			xDetailCalcName3	 = apPatternDetailListTbl(22, xIdx)
			xDetailCalcName4	 = apPatternDetailListTbl(23, xIdx)
			xDetailCalcName5	 = apPatternDetailListTbl(24, xIdx)
            xDetailCalcName6	 = apPatternDetailListTbl(25, xIdx)
			xDetailOperater1	 = apPatternDetailListTbl(26, xIdx)
			xDetailOperater2	 = apPatternDetailListTbl(27, xIdx)
			xDetailOperater3	 = apPatternDetailListTbl(28, xIdx)
			xDetailOperater4	 = apPatternDetailListTbl(29, xIdx)
            xDetailOperater5     = apPatternDetailListTbl(30, xIdx)

			xDetailLeftKakko1	 = apPatternDetailListTbl(31, xIdx)
			xDetailLeftKakko2	 = apPatternDetailListTbl(32, xIdx)
			xDetailLeftKakko3	 = apPatternDetailListTbl(33, xIdx)
			xDetailLeftKakko4	 = apPatternDetailListTbl(34, xIdx)
            xDetailLeftKakko5	 = apPatternDetailListTbl(35, xIdx)
			xDetailRightKakko2	 = apPatternDetailListTbl(36, xIdx)
			xDetailRightKakko3	 = apPatternDetailListTbl(37, xIdx)
			xDetailRightKakko4	 = apPatternDetailListTbl(38, xIdx)
			xDetailRightKakko5	 = apPatternDetailListTbl(39, xIdx)
            xDetailRightKakko6	 = apPatternDetailListTbl(40, xIdx)
			xDetailCalcInput1	 = apPatternDetailListTbl(41, xIdx)
			xDetailCalcInput2	 = apPatternDetailListTbl(42, xIdx)
			xDetailCalcInput3	 = apPatternDetailListTbl(43, xIdx)
			xDetailCalcInput4	 = apPatternDetailListTbl(44, xIdx)
			xDetailCalcInput5	 = apPatternDetailListTbl(45, xIdx)
            xDetailCalcInput6	 = apPatternDetailListTbl(46, xIdx)

            xDetailCdDes		 = apPatternDetailListTbl(47, xIdx)	' CD指定
            xDetailCdDesKbn		 = apPatternDetailListTbl(48, xIdx)	' CD指定区分

			If xOutputType = 1 Then
				If xDetailColLength = 0 Then
					xDetailColLength = NULL
				End if
			End if
			If xDetailColScale = 0 Then
				xDetailColScale = NULL
			End if
			xDetailFormat = cfNullToDefault(xDetailFormat, "0")
%>
		<tr id="trPatternMeisai_<% = xIdx %>">
			<!-- wk項目順 -->
			<td class="cell_field cell_center">
				<input type="hidden" name="hidColCd_<% = xIdx %>" id="hidColCd_<% = xIdx %>" value="<% = xDetailColCd %>" />
				<input type="text" name="txtOrder_<% = xIdx %>" id="txtOrder_<% = xIdx %>" class="txtNum5" maxlength="5"
				 value="<% = xDetailWkOrder %>" />
			</td>
			<!-- ﾍｯﾀﾞ項目名 -->
			<td class="cell_field">
				<input type="text" name="txtHeadColName_<% = xIdx %>" id="txtHeadColName_<% = xIdx %>" style="width:210px;" maxlength="50"
				 value="<% = xDetailHeadColName %>" />
			</td>
			<!-- 対象View項目名 -->
			<td class="cell_field">
				<% = xDetailViewColName %>
				<input type="hidden" name="hidViewColName_<% = xIdx %>" id="hidViewColName_<% = xIdx %>" value="<% = xDetailViewColName %>" />
			</td>
			<!-- 変換区分 -->
			<td class="cell_field">
			<% If xDetailColFixType = 0 Then %>
				<select name="selConvKbn_<% = xIdx %>" id="selConvKbn_<% = xIdx %>" onchange="asCheckConvertKbn(<% = xIdx %>);">
					<option value="" <% = cfCompareToSelected(xDetailConvKbn, "") %>></option>				
				<% For xIdx2 = 0 To apConvKbnListCnt - 1 %>
					<option value="<% = apConvKbnListTbl(0, xIdx2) %>" <% = cfCompareToSelected(xDetailConvKbn, apConvKbnListTbl(0, xIdx2)) %>><% = apConvKbnListTbl(1, xIdx2) %></option>
				<% Next %>
				</select>			
			<% Else %>
				&nbsp;
			<% End If %>

			</td>			
			<!-- 集計区分 -->
			<td class="cell_field">
            <% Select Case CLng(xDetailColFixType) %>
            <% Case P_CON_DETAIL_COL_FIX_TYPE_DB_VALUE  'DB出力項目%>
				<label id="lblIsSummary_<% = xIdx %>">
					<input type="checkbox" name="chkIsSummary_<% = xIdx %>" id="chkIsSummary_<% = xIdx %>"
					 value="1" <% = cfCompareToChecked(xDetailIsSummary, 1) %> <% If xDetailConvKbn <> "" Then %> disabled <% End If %> />集計
				</label>
            <% Case Else %>
				&nbsp;
            <% End Select %>
			</td>
			<!-- 項目型 -->
			<td class="cell_field">
				<select name="selColType_<% = xIdx %>" id="selColType_<% = xIdx %>"  style="width:66px;">
					<% If xDetailColType_Sys <> P_CON_DETAIL_COL_SYS_TYPE_STRING Or xDetailColFixType = P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE Then%>
						<option value="<% cwStr(P_CON_DETAIL_COL_TYPE_NUMERIC) %>" <% = cfCompareToSelected(xDetailColType, P_CON_DETAIL_COL_TYPE_NUMERIC) %>>数値</option>
					<% End If %>
					<% If xDetailColFixType <> P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE Then %>
					<option value="<% cwStr(P_CON_DETAIL_COL_TYPE_STRING) %>" <% = cfCompareToSelected(xDetailColType, P_CON_DETAIL_COL_TYPE_STRING) %>>文字列</option>
					<% End If %>
				</select>
			</td>
			<!-- ﾃﾞｰﾀ切捨て -->
			<td class="cell_field">
            <% Select Case CLng(xDetailColFixType) %>
            <% Case P_CON_DETAIL_COL_FIX_TYPE_DB_VALUE  'DB出力項目%>
				<select name="selKirisuteBubun_<% = xIdx %>" id="selKirisuteBubun_<% = xIdx %>">
					<option value="<% cwStr(P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_NASHI) %>" <% = cfCompareToSelected(xDetailKirisuteBubun, P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_NASHI) %>></option>
					<option value="<% cwStr(P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_HEAD) %>" <% = cfCompareToSelected(xDetailKirisuteBubun, P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_HEAD) %>>先頭</option>
					<option value="<% cwStr(P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_END) %>" <% = cfCompareToSelected(xDetailKirisuteBubun, P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_END) %>>末尾</option>
				</select>
				から
				<input type="text" name="txtKirisuteKeta_<% = xIdx %>" id="txtKirisuteKeta_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailKirisuteKeta %>" />
				 桁を
				<select name="selKirisuteHoho_<% = xIdx %>" id="selKirisuteHoho_<% = xIdx %>">
					<option value="<% cwStr(P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_NASHI) %>" <% = cfCompareToSelected(xDetailKirisuteHoho, P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_NASHI) %>></option>
					<option value="<% cwStr(P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_RIYOU) %>" <% = cfCompareToSelected(xDetailKirisuteHoho, P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_RIYOU) %>>利用</option>
					<option value="<% cwStr(P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_KIRISUTE) %>" <% = cfCompareToSelected(xDetailKirisuteHoho, P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_KIRISUTE) %>>切捨て</option>
				</select>		
			
			<% Case Else %>
				&nbsp;
			<% End Select %>				

			</td>			
			<!-- 出力桁・小数 -->
			<td class="cell_field cell_center">
				<input type="text" name="txtColLength_<% = xIdx %>" id="txtColLength_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailColLength %>" />
				<input type="text" name="txtColScale_<% = xIdx %>" id="txtColScale_<% = xIdx %>" class="txtNum1" maxlength="1"
				 value="<% = xDetailColScale %>" />
			</td>
			<!-- 固定出力区分 -->
			<td class="cell_field">
            <% Select Case CLng(xDetailColFixType) %>
            <% Case P_CON_DETAIL_COL_FIX_TYPE_DB_VALUE , P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE  'DB出力項目%>
				<input type="hidden" name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>" value="<% = xDetailColFixType %>" />
				&nbsp;
            <% Case Else %>
				<select name="hidColFixType_<% = xIdx %>" id="hidColFixType_<% = xIdx %>">
					<option value="<% cwStr(P_CON_DETAIL_COL_FIX_TYPE_TAISHO_KIKAN_FROM) %>" <% = cfCompareToSelected(xDetailColFixType, P_CON_DETAIL_COL_FIX_TYPE_TAISHO_KIKAN_FROM) %>>対象期間From</option>
					<option value="<% cwStr(P_CON_DETAIL_COL_FIX_TYPE_TAISHO_KIKAN_TO) %>" <% = cfCompareToSelected(xDetailColFixType, P_CON_DETAIL_COL_FIX_TYPE_TAISHO_KIKAN_TO) %>>対象期間To</option>
					<option value="<% cwStr(P_CON_DETAIL_COL_FIX_TYPE_SYSTEM_DATE) %>" <% = cfCompareToSelected(xDetailColFixType, P_CON_DETAIL_COL_FIX_TYPE_SYSTEM_DATE) %>>システム日付</option>
					<option value="<% cwStr(P_CON_DETAIL_COL_FIX_TYPE_KOTEI_VALUE) %>" <% = cfCompareToSelected(xDetailColFixType, P_CON_DETAIL_COL_FIX_TYPE_KOTEI_VALUE) %>>固定値</option>
				</select>
            <% End Select %>
			</td>
			<!-- 固定出力内容 -->
			<td class="cell_field">
            <% Select Case CLng(xDetailColFixType) %>
            <% Case P_CON_DETAIL_COL_FIX_TYPE_DB_VALUE , P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE  'DB出力項目%>
				&nbsp;
            <% Case Else %>
				<input type="text" name="txtColFixValue_<% = xIdx %>" id="txtColFixValue_<% = xIdx %>" class="txt_100per" maxlength="30"
				 value="<% = xDetailColFixValue %>" />
<%			End Select %>
			</td>
			<!-- ﾌｫｰﾏｯﾄ対象 -->
			<td class="cell_field">
				<input type="hidden" name="hidColFormatTarget_<% = xIdx %>" id="hidColFormatTarget_<% = xIdx %>" value="<% = xDetailFormatTarget %>" />
<%			Select Case xDetailFormatTarget %>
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
			<!-- 計算式 -->
			<td class="cell_field cell_center">
<%			If xDetailColFixType = P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE Then %>
				<img src="<% = G_CON_IMG_BTN_SUB_CONFIG_FORMULA %>" alt="計算式設定" class="img_button"
				 onclick="asjOpenPopup_ConfigFormula(<% = xIdx %>);" />
<%			End If %>
				<input type="hidden" name="hidCalcHiritsu_<% = xIdx %>" id="hidCalcHiritsu_<% = xIdx %>" value="<% = xCalcHiritsu %>" />
				<input type="hidden" name="hidCalcName1_<% = xIdx %>" id="hidCalcName1_<% = xIdx %>" value="<% = xDetailCalcName1 %>" />
				<input type="hidden" name="hidCalcName2_<% = xIdx %>" id="hidCalcName2_<% = xIdx %>" value="<% = xDetailCalcName2 %>" />
				<input type="hidden" name="hidCalcName3_<% = xIdx %>" id="hidCalcName3_<% = xIdx %>" value="<% = xDetailCalcName3 %>" />
				<input type="hidden" name="hidCalcName4_<% = xIdx %>" id="hidCalcName4_<% = xIdx %>" value="<% = xDetailCalcName4 %>" />
				<input type="hidden" name="hidCalcName5_<% = xIdx %>" id="hidCalcName5_<% = xIdx %>" value="<% = xDetailCalcName5 %>" />
                <input type="hidden" name="hidCalcName6_<% = xIdx %>" id="hidCalcName6_<% = xIdx %>" value="<% = xDetailCalcName6 %>" />
				<input type="hidden" name="hidOperater1_<% = xIdx %>" id="hidOperater1_<% = xIdx %>" value="<% = xDetailOperater1 %>" />
				<input type="hidden" name="hidOperater2_<% = xIdx %>" id="hidOperater2_<% = xIdx %>" value="<% = xDetailOperater2 %>" />
				<input type="hidden" name="hidOperater3_<% = xIdx %>" id="hidOperater3_<% = xIdx %>" value="<% = xDetailOperater3 %>" />
				<input type="hidden" name="hidOperater4_<% = xIdx %>" id="hidOperater4_<% = xIdx %>" value="<% = xDetailOperater4 %>" />
                <input type="hidden" name="hidOperater5_<% = xIdx %>" id="hidOperater5_<% = xIdx %>" value="<% = xDetailOperater5 %>" />

				<input type="hidden" name="hidLeftKakko1_<% = xIdx %>" id="hidLeftKakko1_<% = xIdx %>" value="<% = xDetailLeftKakko1 %>" />
				<input type="hidden" name="hidLeftKakko2_<% = xIdx %>" id="hidLeftKakko2_<% = xIdx %>" value="<% = xDetailLeftKakko2 %>" />
				<input type="hidden" name="hidLeftKakko3_<% = xIdx %>" id="hidLeftKakko3_<% = xIdx %>" value="<% = xDetailLeftKakko3 %>" />
				<input type="hidden" name="hidLeftKakko4_<% = xIdx %>" id="hidLeftKakko4_<% = xIdx %>" value="<% = xDetailLeftKakko4 %>" />
                <input type="hidden" name="hidLeftKakko5_<% = xIdx %>" id="hidLeftKakko5_<% = xIdx %>" value="<% = xDetailLeftKakko5 %>" />
				<input type="hidden" name="hidRightKakko2_<% = xIdx %>" id="hidRightKakko2_<% = xIdx %>" value="<% = xDetailRightKakko2 %>" />
				<input type="hidden" name="hidRightKakko3_<% = xIdx %>" id="hidRightKakko3_<% = xIdx %>" value="<% = xDetailRightKakko3 %>" />
				<input type="hidden" name="hidRightKakko4_<% = xIdx %>" id="hidRightKakko4_<% = xIdx %>" value="<% = xDetailRightKakko4 %>" />
				<input type="hidden" name="hidRightKakko5_<% = xIdx %>" id="hidRightKakko5_<% = xIdx %>" value="<% = xDetailRightKakko5 %>" />
                <input type="hidden" name="hidRightKakko6_<% = xIdx %>" id="hidRightKakko6_<% = xIdx %>" value="<% = xDetailRightKakko6 %>" />
				<input type="hidden" name="hidCalcInput1_<% = xIdx %>" id="hidCalcInput1_<% = xIdx %>" value="<% = xDetailCalcInput1 %>" />
				<input type="hidden" name="hidCalcInput2_<% = xIdx %>" id="hidCalcInput2_<% = xIdx %>" value="<% = xDetailCalcInput2 %>" />
				<input type="hidden" name="hidCalcInput3_<% = xIdx %>" id="hidCalcInput3_<% = xIdx %>" value="<% = xDetailCalcInput3 %>" />
				<input type="hidden" name="hidCalcInput4_<% = xIdx %>" id="hidCalcInput4_<% = xIdx %>" value="<% = xDetailCalcInput4 %>" />
				<input type="hidden" name="hidCalcInput5_<% = xIdx %>" id="hidCalcInput5_<% = xIdx %>" value="<% = xDetailCalcInput5 %>" />
                <input type="hidden" name="hidCalcInput6_<% = xIdx %>" id="hidCalcInput6_<% = xIdx %>" value="<% = xDetailCalcInput6 %>" />
			</td>
			<!-- CD指定 -->
			<td class="cell_field">
            <% If xDetailCdDesKbn = "0" Then %>
				&nbsp;
            <% Else %>
				<input type="text" name="txtCdDes_<% = xIdx %>" id="txtCdDes_<% = xIdx %>" class="txtNum8" maxlength="8" value="<% = xDetailCdDes %>" />
			<% End If %>
			</td>
			<!-- ソート順 -->
			<td class="cell_field cell_button">
				<input type="text" name="txtSort_<% = xIdx %>" id="txtSort_<% = xIdx %>" class="txtNum3" maxlength="3"
				 value="<% = xDetailSort %>" />	
				 		
				<select name="selSortType_<% = xIdx %>" id="selSortType_<% = xIdx %>">
					<option value="<% cwStr(P_CON_DETAIL_COL_SORT_TYPE_NASHI) %>" <% = cfCompareToSelected(xDetailSortType, P_CON_DETAIL_COL_SORT_TYPE_NASHI) %>></option>
					<option value="<% cwStr(P_CON_DETAIL_COL_SORT_TYPE_ASC) %>" <% = cfCompareToSelected(xDetailSortType, P_CON_DETAIL_COL_SORT_TYPE_ASC) %>>昇順</option>
					<option value="<% cwStr(P_CON_DETAIL_COL_SORT_TYPE_DESC) %>" <% = cfCompareToSelected(xDetailSortType, P_CON_DETAIL_COL_SORT_TYPE_DESC) %>>降順</option>
				</select>
			</td>			
			<!-- 選択 -->
			<td class="cell_field cell_button">
				<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" alt="解除" title="解除" class="img_button"
				 onclick="asjDeletePatternMeisai_View3(<% = xIdx %>);" />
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
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" title="戻る" class="img_button left" onclick="asjBackToChoice();" />
	</div>
	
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
	<input type="hidden" name="hidBackFlg" value="0">
	<input type="hidden" name="hidTenpoDateCntControl" value="<% cwStr(xTenpoDateCntControl) %>">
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
		<table width="630px" style="margin-bottom: 15px;" class="tbl_radius tbl_shadow tbl_border">
		<tr align="left">
			<td class="common_search_cell_header" width="160px">ヘッダ項目名</td>
			<td class="cell_field"><span id="idConfigFormulaLayerMeisai_HeadColName"></span></td>
		</tr>
		</table>
		<div style="width:630px; text-align:left; margin-bottom:3px;">※計算項目は最大６つまで設定できます。</div>
		<table width="630px" class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="common_search_cell_header" width="160px">計算項目１</td>
			<td class="cell_field" width="380px">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko1" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
			                <option value="2">((</option>
			                <option value="3">(((</option>
                            <option value="4">((((</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName1" class="sel_100per" onchange="asjTxtDisabled(1);asjFormatFormula_ConfigFormula();">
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
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input1" class="txtNum7" onblur="asjFormatFormula_ConfigFormula();" maxlength="7" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">計算項目１～２の計算記号</td>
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
			<td class="common_search_cell_header">計算項目２</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko2" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
			                <option value="2">((</option>
			                <option value="3">(((</option>
                            <option value="4">((((</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName2" class="sel_100per" onchange="asjTxtDisabled(2);asjFormatFormula_ConfigFormula();">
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
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input2" class="txtNum7" onblur="asjFormatFormula_ConfigFormula();" maxlength="7" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">計算項目２～３の計算記号</td>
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
			<td class="common_search_cell_header">計算項目３</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko3" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
			                <option value="2">((</option>
                            <option value="3">(((</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName3" class="sel_100per" onchange="asjTxtDisabled(3);asjFormatFormula_ConfigFormula();">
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
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input3" class="txtNum7" onblur="asjFormatFormula_ConfigFormula();" maxlength="7" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">計算項目３～４の計算記号</td>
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
			<td class="common_search_cell_header">計算項目４</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko4" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
                            <option value="2">((</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName4" class="sel_100per" onchange="asjTxtDisabled(4);asjFormatFormula_ConfigFormula();">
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
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input4" class="txtNum7" onblur="asjFormatFormula_ConfigFormula();" maxlength="7" value="" disabled />
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">計算項目４～５の計算記号</td>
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
			<td class="common_search_cell_header">計算項目５</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_LeftKakko5" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">(</option>
				        </select>
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName5" class="sel_100per" onchange="asjTxtDisabled(5);asjFormatFormula_ConfigFormula();">
					        <% Call csMakeTblList2(apCaluculateItemNameTbl, apCaluculateItemNameCnt, 0, 0, "", "") %>
				        </select>
		            </td>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_RightKakko5" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">)</option>
			                <option value="2">))</option>
			                <option value="3">)))</option>
                            <option value="4">))))</option>
				        </select>
		            </td>
		        </tr>
		        </table>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input5" class="txtNum7" onblur="asjFormatFormula_ConfigFormula();" maxlength="7" value="" disabled />
			</td>
		</tr>
        <tr>
			<td class="common_search_cell_header">計算項目５～６の計算記号</td>
			<td class="cell_field" colspan="3">
			    <table width="100%">
		        <tr>
		            <td width="40px">&nbsp;</td>
		            <td>
		                <select id="selConfigFormulaLayerMeisai_Operater5" class="selNum1" onchange="asjFormatFormula_ConfigFormula();">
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
			<td class="common_search_cell_header">計算項目６</td>
			<td class="cell_field">
			    <table width="100%">
		        <tr>
		            <td width="40px">
				        &nbsp;
		            </td>
		            <td>
				        <select id="selConfigFormulaLayerMeisai_CalcName6" class="sel_100per" onchange="asjTxtDisabled(6);asjFormatFormula_ConfigFormula();">
					        <% Call csMakeTblList2(apCaluculateItemNameTbl, apCaluculateItemNameCnt, 0, 0, "", "") %>
				        </select>
		            </td>
		            <td width="40px">
				        <select id="selConfigFormulaLayerMeisai_RightKakko6" class="sel_100per" onchange="asjFormatFormula_ConfigFormula();">
			                <option value="0" selected></option>
			                <option value="1">)</option>
			                <option value="2">))</option>
			                <option value="3">)))</option>
                            <option value="4">))))</option>
				        </select>
		            </td>
		        </tr>
		        </table>
			</td>
			<td class="cell_field">
			    <input type="text" id="txtConfigFormulaLayerMeisai_Input6" class="txtNum7" onblur="asjFormatFormula_ConfigFormula();" maxlength="7" value="" disabled />
			</td>
		</tr>
		</table>

        <div style="width:630px; margin-top: 20px; margin-bottom:3px; text-align:left;">設定した内容の計算式が表示されます</div>
		<table width="630px" height="50px" class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="cell_field" style="vertical-align: middle;"><span id="idConfigFormulaLayerMeisai_Formula"></span></td>
		</tr>
		</table>
		
		<div style="width: 95%; margin-top:10px;text-align:left;">
            <div style="float:left;"> 
                <label><input type="checkbox" name="chkCulcHiritsu" style="vertical-align:middle;" value="<% cwStr(P_CON_CALC_JISSHI_KUBUN_AFTER_GROUPING) %>"/>比率などの計算を行う</label>    
                <div style="line-height:15px; padding: 10px 0px 15px 3px;"> 
                    各計算項目を集計して計算するか、集計せずに計算するかを選択します。<br />
                    ※集計した値を使用して計算式を生成したい場合はチェックを入れてください。<br />
                    ※単日ごとで計算する場合、どちらの場合も同じ結果となります。<br />
                </div>   
                <input type="hidden" id="hidConfigFormulaLayerMeisai_Index" />
            </div>
		    <img src="<% = G_CON_IMG_BTN_SUB_SETTEI %>" style="margin-top:10px;" id="imgConvertSubSave" alt="設定" class="img_right img_button" onclick="asjSave_ConfigFormula();" />
		</div>
	</div>
</div>
<%
End Sub
%>