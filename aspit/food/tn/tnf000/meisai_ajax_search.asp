<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 機能追加 by 末永
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'*              : Rev 16.2.9    No.15_044 国分発注代行アップロード 納品日での絞込対応 by 末永
'************************************************************************
	'■変数宣言
	Dim apTableMeisaiSearchHeight
	Dim xintKeywordCount
	Dim xstrKeyword
	Dim xIdx
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	aplngKigyo					= apRequestDataMap.GetLng("lngKigyo", 0)
	apintTenpo					= apRequestDataMap.GetInt("intTenpo", 0)
	apstrHacchuMotoDenpyoNo		= apRequestDataMap.GetStr("strHacchuMotoDenpyoNo")
	apintNouhinbiKubun			= apRequestDataMap.GetInt("intNouhinbiKubun", P_CON_NOUHINBI_KUBUN_SHITEIBI)
	apdateNouhinbi				= apRequestDataMap.GetStr("dateNouhinbi")
	apstrShiiresakiCodeFrom		= apRequestDataMap.GetStr("strShiiresakiCodeFrom")
	apstrShiiresakiCodeTo		= apRequestDataMap.GetStr("strShiiresakiCodeTo")
	apstrShiiresakiCode			= apRequestDataMap.GetStr("strShiiresakiCode")
	apintShiiresakiCodeMethod	= apRequestDataMap.GetInt("intShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrShiiresakiName			= apRequestDataMap.GetStr("strShiiresakiName")
	apintDaiBunrui				= apRequestDataMap.GetInt("intDaiBunrui", 0)
	apintChuBunrui				= apRequestDataMap.GetInt("intChuBunrui", 0)
	apintShoBunrui				= apRequestDataMap.GetInt("intShoBunrui", 0)
	apintShokuzaiCodeKubun		= apRequestDataMap.GetInt("hidShokuzaiCodeKubun", apRequestDataMap.GetInt("intShokuzaiCodeKubun", P_CON_SHOKUZAI_CODE_KUBUN_JISHA))
	apstrShokuzaiCodeFrom		= apRequestDataMap.GetStr("strShokuzaiCodeFrom")
	apstrShokuzaiCodeTo			= apRequestDataMap.GetStr("strShokuzaiCodeTo")
	apstrShokuzaiCode			= apRequestDataMap.GetStrNullToDefault("hidShokuzaiCodeShiteiCsv",apRequestDataMap.GetStr("strShokuzaiCode"))
	apintShokuzaiCodeMethod		= apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	xintKeywordCount			= apRequestDataMap.GetInt("intKeywordCount", 0)
	apTableMeisaiSearchHeight	= apRequestDataMap.GetStr("apTableMeisaiSearchHeight")
	Erase apstrKeyword
	apintKeywordCount = 0
	For xIdx = 0 To xintKeywordCount - 1
		xstrKeyword				= Replace(apRequestDataMap.GetStr("strKeyword_" & xIdx), "　", " ")
		If xstrKeyword <> "" Then
			ReDim Preserve apstrKeyword(apintKeywordCount)
			apstrKeyword(apintKeywordCount) = xstrKeyword
			apintKeywordCount = apintKeywordCount + 1
		End If
	Next
	apintOrderbookKubun			= apRequestDataMap.GetInt("intOrderbookKubun", P_CON_ORDERBOOK_KUBUN_INCLUDE)
	apblnIncludeDiscon			= apRequestDataMap.GetBool("blnIncludeDiscon")
	apintUseMonth				= apRequestDataMap.GetInt("intUseMonth", 0)
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintDisplayOrder			= apRequestDataMap.GetInt("intDisplayOrder", P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT)
	apdateObKijunbi				= apRequestDataMap.GetStr("dateObKijunbi")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apintOrderExistsOnly        = apRequestDataMap.GetInt("intOrderExistsOnly", 0)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apblnIsHoliday = False
	If apdateNouhinbi <> "9999/99/99" Then
		apstrNouhinbiWeek		= Left(WeekDayName(Weekday(apdateNouhinbi)), 2)
	End If
	If apdateObKijunbi = "" Then
		apdateObKijunbi		= "0000/00/00"
	End If
	'直近発注締の発注日と発注時間を取得する
	Call asGetChokkinHacchuShimeDateTime(apstrChokkinHacchuShimeDate, apstrChokkinHacchuShimeTime)
	apstrChokkinHacchuShimeWeek	= Left(WeekDayName(Weekday(apstrChokkinHacchuShimeDate)), 2)
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":apstrChokkinHacchuShimeDate=" & (apstrChokkinHacchuShimeDate), apblnConst_DebugMode)
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":apstrChokkinHacchuShimeTime=" & (apstrChokkinHacchuShimeTime), apblnConst_DebugMode)
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":apstrChokkinHacchuShimeWeek=" & (apstrChokkinHacchuShimeWeek), apblnConst_DebugMode)
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_MeisaiSearch()
	Case G_CON_RESULT_CODE_NO_DATA
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_NoData()
	Case Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End Select
	Set apRequestDataMap = Nothing


Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 機能追加 by 末永
'************************************************************************
	
	If apstrSourceId = "" Then
		
		'--------------------------------------------------------
		' 必須データがセットされている事を確認
		'   ⇒基本的にはセットされているはずだが、セットされていない場合があったため（原因不明）
		'--------------------------------------------------------
		If apintTenpo = 0 Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 発注元伝票番号に関するチェックを実施
		'--------------------------------------------------------
		If apstrHacchuMotoDenpyoNo = "" Then
			If Not afValidateRequireDenpyoNo() Then
				Exit Sub
			End If
		Else
			'If Not afValidateShimeSumiDenpyoNo() Then
			'	Exit Sub
			'End If
		End If
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		Select Case apintNouhinbiKubun
		Case P_CON_NOUHINBI_KUBUN_SHITEIBI
			'１．明細ワーク登録
			If Not afInsertMeisaiWork_Code() Then
				Exit Sub
			End If
			If Not afInsertMeisaiWork_NoCode() Then
				Exit Sub
			End If
			
			'２．仕入先別ワーク登録
			If Not afInsertShiiresakiWork_Siteibi(0) Then
				Exit Sub
			End If
			'2-2．明細ワーク削除
			If Not afDeleteMeisaiWork_NoShiiresaki() Then
				Exit Sub
			End If
			
			'３．直近納品日計算
			'・締区分を指定日納品不可に更新
			If Not afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled() Then
				Exit Sub
			End If
			'・締区分を締済に更新
			If Not afUpdateShiiresakiWork_ShimeKubun_Shimesumi() Then
				Exit Sub
			End If
			'・直近の発注可能日を算出する更新処理
			If Not afUpdateShiiresakiWork_Hacchubi() Then
				Exit Sub
			End If
			'・直近の納品可能日を算出する更新処理
			If Not afUpdateShiiresakiWork_ShimeKubun() Then
				Exit Sub
			End If
		Case P_CON_NOUHINBI_KUBUN_CHOKKIN
			'１．仕入先別ワーク登録
			If Not afInsertShiiresakiWork_Chokkin() Then
				Exit Sub
			End If
			
			'２．直近納品日計算
			'・直近の発注可能日を算出する更新処理
			If Not afUpdateShiiresakiWork_Hacchubi() Then
				Exit Sub
			End If
			'・直近の納品可能日を算出する更新処理
			If Not afUpdateShiiresakiWork_ShimeKubun() Then
				Exit Sub
			End If
			
			'３．明細ワーク登録
			If Not afInsertMeisaiWork_Code() Then
				Exit Sub
			End If
			If Not afInsertMeisaiWork_NoCode() Then
				Exit Sub
			End If
		End Select
	Else
		Select Case apstrSourceId
		Case "imgDelete_MeisaiSearch"
			'レコード削除
			If Not afDeleteMeisaiWork(apRequestDataMap.GetInt("intIndex", 0)) Then
				Exit Sub
			End If			
		End Select
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' ワークテーブルを更新
	'--------------------------------------------------------	
    If Not afUpdateWorkDataList() Then
        Exit Sub
    End If		
    
	'--------------------------------------------------------
	' 画面指定に応じてワークテーブルの行番号を更新
	'--------------------------------------------------------
	If apstrSourceId = "" Or apstrSourceId = "idInsertRecordLayer" Or apstrSourceId = "imgDelete_MeisaiSearch" Or apstrSourceId = "idOrder_ExistsOnly" Then
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------

    If Not afGetWorkDataList() Then
	    Exit Sub
    End If	

	If apstrSourceId = "" Then
		'アクションログ出力
		Call csPutUserActionLog(apstrLogName, "□検索処理開始")
		Call csPutUserActionLog(apstrLogName, "  [納品先企業]       ：" & aplngKigyo)
		Call csPutUserActionLog(apstrLogName, "  [納品先店舗]       ：" & apintTenpo)
		Call csPutUserActionLog(apstrLogName, "  [発注元伝票番号]   ：" & apstrHacchuMotoDenpyoNo)
		Select Case apintNouhinbiKubun
		Case P_CON_NOUHINBI_KUBUN_SHITEIBI
			Call csPutUserActionLog(apstrLogName, "  [納品日]           ：" & apdateNouhinbi)
		Case P_CON_NOUHINBI_KUBUN_CHOKKIN
			Call csPutUserActionLog(apstrLogName, "  [納品日]           ：直近")
		End Select
		Call csPutUserActionLog(apstrLogName, "  [直近発注締発注日] ：" & apstrChokkinHacchuShimeDate)
		Call csPutUserActionLog(apstrLogName, "  [直近発注締時間]   ：" & apstrChokkinHacchuShimeTime)
		Call csPutUserActionLog(apstrLogName, "  [検索結果明細件数] ：" & aplngDataCount)
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	Else
		apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	End If
	
End Sub


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_SHIIRESAKI_CODE					= 12
	Const IDX_SHIIRESAKI_NAME					= 13
	Const IDX_HACCHUBI							= 25
	Const IDX_SHIME_TIME						= 26
	Const IDX_SHIME_KUBUN						= 28
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xShowShimeTimeAlert
	Dim xShiiresakiCode
	Dim xShiiresakiName
	Dim xIdx
	
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	xShowShimeTimeAlert = False
	For xIdx = 0 To aplngRecordCnt - 1
		If cfTryCStr(aparrRecordTbl(IDX_SHIME_KUBUN, xIdx)) = "1" And _
			cfTryCStr(aparrRecordTbl(IDX_HACCHUBI, xIdx)) = apstrChokkinHacchuShimeDate And _
			cfTryCStr(aparrRecordTbl(IDX_SHIME_TIME, xIdx)) = apstrChokkinHacchuShimeTime Then
			xShowShimeTimeAlert = True
			Exit For
		End If
	Next
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td rowspan="2">
			<div class="divKensakuJyoken" style="height: 40px; margin : 5px;">
				<table>
				<colgroup>
					<col width="50px">
					<col width="*">
					<col width="*" style="min-width:180px;">
				</colgroup>
				<tr>
					<td>納品先</td>
					<td>：</td>
					<td nowrap><% = cfHtmlEncode(apstrNouhinsakiName) %></td>
				</tr>
				<% If apstrHacchuMotoDenpyoNo <> "" Then %>
				<tr>
					<td>発注元伝票番号</td>
					<td>：</td>
					<td><% = cfHtmlEncode(apstrHacchuMotoDenpyoNo) %></td>
				</tr>
				<% End If %>
				<tr>
					<td>納品日</td>
					<td>：</td>
					<td>
					<%
					Select Case apintNouhinbiKubun
					Case P_CON_NOUHINBI_KUBUN_SHITEIBI
						Response.Write apdateNouhinbi
					Case P_CON_NOUHINBI_KUBUN_CHOKKIN
						Response.Write "直近納品日"
					End Select
					%>
					</td>
				</tr>
				</table>
			</div>
		</td>
		<% If xShowShimeTimeAlert Then %>
		<td valign="top">
			<div class="divAlertFrame forMessage">
				締時間が「<% = apstrChokkinHacchuShimeTime %>」の仕入先が存在します
			</div>
		</td>
		<% End If %>
	</tr>
	<tr>
		<td style="padding: 0px 0px 5px 5px;">
			<table>
			<tr>
				<td>
					<table class="tbl_radius tbl_shadow tbl_border">
					<tr>
						<td class="cell_field cell_field_orange" style="width:40px; height:20px;">&nbsp;</td>
					</tr>
					</table>
				</td>
				<td>
					・・・食材コード無し
				</td>
				<td>
					<table class="tbl_radius tbl_shadow tbl_border">
					<tr>
						<td class="cell_field cell_field_gray" style="width:40px; height:20px;">&nbsp;</td>
					</tr>
					</table>
				</td>
				<td>
					・・・発注不可
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<table>
	<tr>
		<td width="160px">
			<img src="<% = P_CON_IMG_BTN_INSERT_RECORD %>" id="imgInsertRecord_MeisaiSearch" class="img_button" alt="食材コード無し行追加" title="食材コード無し行追加"
			 onclick="asOpenPopupInsertRecordLayer();" />
		</td>
		<td width="130px">
			<img src="<% = P_CON_IMG_BTN_INPUT_BIKOU %>" id="imgInputBikou_MeisaiSearch" class="img_button" alt="発注書備考入力" title="発注書備考入力"
			 onclick="asOpenPopupInputBikouLayer();" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td>
			<label for="intOrder_ExistsOnly">
				<input type="checkbox" id="idOrder_ExistsOnly" value="<%=apintOrderExistsOnly %>" onclick = "asReDisplay_MeisaiSearch(this);" <% = cfIIf(apintOrderExistsOnly,"checked","") %>/>発注有りのみ表示
			</label>	
		</td>
	</tr>
	</table>
</div>
<% If aplngRecordCnt > 0 Then %>
<div id="divResult_MeisaiSearch" style="margin-top: 5px;">
	<table class="tbl_radius tbl_shadow tbl_border" style="border:0px;width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH %>"><%'ヘッダ固定style'%>
	<%
	xShiiresakiCode = ""
	xShiiresakiName = ""
	Call asCreateHtml_MeisaiSearch_TableHeader()
	%>
	<tbody style="float:left;overflow:auto;height:<% = apTableMeisaiSearchHeight %>;"><%'ヘッダ固定style'%>
	<%
	For xIdx = 0 To aplngRecordCnt - 1
		If apintDisplayOrder = P_CON_DISPLAY_ORDER_SHIIRESAKI Then
			If xShiiresakiCode <> CStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, xIdx)) Or xShiiresakiName <> CStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME, xIdx)) Then
				Call asCreateHtml_MeisaiSearch_TableFieldShiiresaki(xIdx)
				xShiiresakiCode = CStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, xIdx))
				xShiiresakiName = CStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME, xIdx))
			End If
		End If
		Call asCreateHtml_MeisaiSearch_TableField(xIdx)
	Next
	%>
	</tbody>
	</table>
</div>

<% Else 
	Call asCreateHtml_MeisaiSearch_NoHacchuData()
End If 

	Call asCreateHtml_MeisaiSearch_CommonHidden(xMaxPage)

End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
<colgroup>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_01 %>"><%'企業食材コード%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_02 %>"><%'食材コード%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_03 %>"><%'食材名%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_04 %>"><%'規格%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_05 %>"><%'入数%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_06 %>"><%'発注済数量%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_07 %>"><%'発注数量%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_08 %>"><%'単位%>
	<% If apintDisplayOrder <> P_CON_DISPLAY_ORDER_SHIIRESAKI Then %>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_09 %>"><%'仕入先名%>
	<% End If %>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_10 %>"><%'直倉区分%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_11 %>"><%'納品日%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_12 %>"><%'備考%>
	<col style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_13 %>"><%'締時間%>
</colgroup>
<thead>
<tr style="float:left;"><%'ヘッダ固定style'%>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_01 %>" nowrap>企業食材ｺｰﾄﾞ</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_02 %>" nowrap>食材ｺｰﾄﾞ</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_03 %>" nowrap>食材名</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_04 %>" nowrap>規格</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_05 %>" nowrap>入数</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_06 %>" nowrap>発注済数量</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_07 %>" nowrap>発注数量</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_08 %>" nowrap>単位</td>
	<% If apintDisplayOrder <> P_CON_DISPLAY_ORDER_SHIIRESAKI Then %>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_09 %>" nowrap>仕入先名</td>
	<% End If %>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_10 %>" nowrap>直倉区分</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_11 %>" nowrap>納品日</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_12 %>" nowrap>備考</td>
	<td class="cell_header cell_center" style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_13 %>" nowrap>締時間</td>
</tr>
</thead>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_MOTO_SHIIRESAKI					= 0
	Const IDX_SHOKUZAI_CODE						= 1
	Const IDX_SHOKUZAI_NAME						= 2
	Const IDX_KIKAKU							= 3
	Const IDX_IRISUU							= 4
	Const IDX_KIGYO_SHOKUZAI_CODE				= 5
	Const IDX_HACCHU_AMOUNT						= 6
	Const IDX_HACCHU_ZUMI_AMOUNT				= 7
	Const IDX_TANNI_NAME_CASE					= 8
	Const IDX_TANNI_NAME_BARA					= 9
	Const IDX_TANNI_KUBUN						= 10
	Const IDX_SAKI_SHIIRESAKI					= 11
	Const IDX_SHIIRESAKI_CODE					= 12
	Const IDX_SHIIRESAKI_NAME					= 13
	Const IDX_CHOKU_KURA_KUBUN_MASTER			= 15
	Const IDX_CHOKU_KURA_KUBUN					= 16
	Const IDX_BIKOU								= 17
	Const IDX_FLAG_DISCON						= 18
	Const IDX_HACCHUBI							= 25
	Const IDX_SHIME_TIME						= 26
	Const IDX_NOUHINBI							= 27
	Const IDX_SHIME_KUBUN						= 28
	Dim xClass
	Dim xShimeTime
	Dim xChokuKuraKubun
	If cfTryCInt(aparrRecordTbl(IDX_FLAG_DISCON, vIdx), 0) = 1 Then
		xClass = "cell_field cell_field_gray"
	Else
		Select Case cfTryCInt(aparrRecordTbl(IDX_SHIME_KUBUN, vIdx), 0)
		Case 2, 3
			xClass = "cell_field cell_field_gray"
		Case Else
			If cfTryCStr(aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx)) = "" Then
				xClass = "cell_field cell_field_orange"
			Else
				xClass = "cell_field"
			End If
		End Select
	End If
	
	xShimeTime = cfHtmlEncode(aparrRecordTbl(IDX_SHIME_TIME, vIdx))
	If apstrChokkinHacchuShimeDate = cfTryCStr(aparrRecordTbl(IDX_HACCHUBI, vIdx)) Then
		If apstrChokkinHacchuShimeTime = xShimeTime Then
			xShimeTime = "<span class='red'>" & xShimeTime & "</span>"
		End If
	Else
		xShimeTime = ""
	End If
%>
<tr id="idMeisaiRecord_<% = vIdx %>">
	<%'企業食材コード%>
	<td class="<% = xClass %> cell_left"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_01 %>">
		<input type="hidden" id="lngMotoShiiresaki_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_MOTO_SHIIRESAKI, vIdx) %>" />
		<input type="hidden" id="lngSakiShiiresaki_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SAKI_SHIIRESAKI, vIdx) %>" />
		<input type="hidden" id="strHacchusaki_<% = vIdx %>" value="<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %>" />
		<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
		<input type="hidden" id="strShokuzaiName_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>" />
		<input type="hidden" id="strNouhinDate_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_NOUHINBI, vIdx) %>" />

		<% = cfHtmlEncode(aparrRecordTbl(IDX_KIGYO_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材コード%>
	<% If xClass = "cell_field cell_field_orange" Then %>
	<td class="<% = xClass %> cell_center"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_02 %>">
		<img src="<% = P_CON_IMG_BTN_SUB_DELETE_OFF %>" id="imgDelete_MeisaiSearch_<% = vIdx %>" class="img_button imgMeisaiDelete" title="削除"
			 onclick="asDelete_MeisaiSearch(<% = vIdx %>);" />
	</td>
	<% Else %>
	<td class="<% = xClass %> cell_left"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_02 %>">
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材名%>
	<% End If %>
	<td class="<% = xClass %> cell_left"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_03 %>">
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %>
	</td>
	<%'規格%>
	<td class="<% = xClass %> cell_left"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_04 %>">
		<% = cfHtmlEncode(aparrRecordTbl(IDX_KIKAKU, vIdx)) %>
	</td>
	<%'入数%>
	<td class="<% = xClass %> cell_right"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_05 %>">
		<% If Not IsNull(aparrRecordTbl(IDX_IRISUU, vIdx)) Then %>
		<% = afFormatAmount(aparrRecordTbl(IDX_IRISUU, vIdx)) %>
		<% End If %>
	</td>
	<%'発注済数量%>
	<td class="<% = xClass %> cell_right"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_06 %>">
		<% If cfTryCCur(aparrRecordTbl(IDX_HACCHU_ZUMI_AMOUNT, vIdx), 0) <> 0 Then %>
		<span class="forLinkText" onclick="asOpenPopupDisplayAmountOrderedLayer(<% = vIdx %>);">
			<% = afFormatAmount(aparrRecordTbl(IDX_HACCHU_ZUMI_AMOUNT, vIdx)) %>
		</span>
		<% End If %>
	</td>
	<%'発注数量%>
	<td class="<% = xClass %> cell_center"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_07 %>">
		<% If xClass = "cell_field cell_field_gray" Then %>
		<%	If cfTryCInt(aparrRecordTbl(IDX_FLAG_DISCON, vIdx), 0) = 1 Then
				Response.Write "取扱終了"
			Else
				Select Case cfTryCInt(aparrRecordTbl(IDX_SHIME_KUBUN, vIdx), 0)
				Case 2
					Response.Write "締済"
				Case 3
					Response.Write "納品不可"
				End Select
			End If
		%>
		<input type="hidden" id="curHacchuAmount_<% = vIdx %>" value="<% = cfHtmlEncode(aparrRecordTbl(IDX_HACCHU_AMOUNT, vIdx)) %>">
		<% Else %>
		<input type="text" id="curHacchuAmount_<% = vIdx %>" class="txtNum7" maxlength="5"
		 value="<% = cfHtmlEncode(aparrRecordTbl(IDX_HACCHU_AMOUNT, vIdx)) %>">
		<% End If %>
	</td>
	<%'単位%>
	<td class="<% = xClass %> cell_center"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_08 %>">
		<% If xClass = "cell_field cell_field_gray" Or cfTryCCur(aparrRecordTbl(IDX_HACCHU_ZUMI_AMOUNT, vIdx), 0) <> 0 Then %>
		<%
		If xClass <> "cell_field cell_field_gray" Or cfTryCCur(aparrRecordTbl(IDX_HACCHU_AMOUNT, vIdx), 0) <> 0 Then
			Select Case cfTryCInt(aparrRecordTbl(IDX_TANNI_KUBUN, vIdx),0)
			Case P_CON_TANI_KUBUN_CASE
				Response.Write cfHtmlEncode(aparrRecordTbl(IDX_TANNI_NAME_CASE, vIdx))
			Case P_CON_TANI_KUBUN_BARA
				Response.Write cfHtmlEncode(aparrRecordTbl(IDX_TANNI_NAME_BARA, vIdx))
			End Select
		End If
		%>
		<input type="hidden" id="intTaniKubun_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_TANNI_KUBUN, vIdx) %>">
		<% Else %>
		<select id="intTaniKubun_<% = vIdx %>">
			<option value="<% = P_CON_TANI_KUBUN_CASE %>" <% = cfCompareToSelected(aparrRecordTbl(IDX_TANNI_KUBUN, vIdx), P_CON_TANI_KUBUN_CASE) %>>
				<% = cfHtmlEncode(aparrRecordTbl(IDX_TANNI_NAME_CASE, vIdx)) %>
			</option>
			<option value="<% = P_CON_TANI_KUBUN_BARA %>" <% = cfCompareToSelected(aparrRecordTbl(IDX_TANNI_KUBUN, vIdx), P_CON_TANI_KUBUN_BARA) %>>
				<% = cfHtmlEncode(aparrRecordTbl(IDX_TANNI_NAME_BARA, vIdx)) %>
			</option>
		</select>
		<% End If %>
	</td>
	<%'仕入先名%>
	<% If apintDisplayOrder <> P_CON_DISPLAY_ORDER_SHIIRESAKI Then %>
	<td class="<% = xClass %> cell_left"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_09 %>">
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %>
	</td>
	<% End If %>
	<%'直倉区分%>
	<td class="<% = xClass %> cell_center"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_10 %>">
		<% If xClass = "cell_field cell_field_gray" Or xClass = "cell_field cell_field_orange" Then %>
		<%
		If xClass <> "cell_field cell_field_gray" Or cfTryCCur(aparrRecordTbl(IDX_HACCHU_AMOUNT, vIdx), 0) <> 0 Then
			xChokuKuraKubun = cfTryCInt(aparrRecordTbl(IDX_CHOKU_KURA_KUBUN, vIdx), P_CON_CHOKU_KURA_KUBUN_MASTER)
			If xChokuKuraKubun = P_CON_CHOKU_KURA_KUBUN_MASTER Then
				xChokuKuraKubun = cfTryCInt(aparrRecordTbl(IDX_CHOKU_KURA_KUBUN_MASTER, vIdx), P_CON_CHOKU_KURA_KUBUN_MASTER)
			End If
			Response.Write afGetChokuKuraKubunName(xChokuKuraKubun)
		End If
		%>
		<input type="hidden" id="intChokuKuraKubun_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_CHOKU_KURA_KUBUN, vIdx) %>">
		<% Else %>
		<select id="intChokuKuraKubun_<% = vIdx %>" style="width:99%">
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_MASTER %>"
			 <% = cfCompareToSelected(aparrRecordTbl(IDX_CHOKU_KURA_KUBUN, vIdx), P_CON_CHOKU_KURA_KUBUN_MASTER) %>>
				&nbsp;
			</option>
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_CHOKUSOU %>"
			 <% = cfCompareToSelected(aparrRecordTbl(IDX_CHOKU_KURA_KUBUN, vIdx), P_CON_CHOKU_KURA_KUBUN_CHOKUSOU) %>>
				直送
			</option>
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_KURADASHI %>"
			 <% = cfCompareToSelected(aparrRecordTbl(IDX_CHOKU_KURA_KUBUN, vIdx), P_CON_CHOKU_KURA_KUBUN_KURADASHI) %>>
				倉出
			</option>
		</select>
		<% End If %>
	</td>
	<%'納品日%>
	<td class="<% = xClass %> cell_center"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_11 %>">
		<% = Right(cfHtmlEncode(aparrRecordTbl(IDX_NOUHINBI, vIdx)), 5) %>
	</td>
	<%'備考%>
	<td class="<% = xClass %> cell_left"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_12 %>">
		<% = cfHtmlEncode(aparrRecordTbl(IDX_BIKOU, vIdx)) %>
	</td>
	<%'締時間%>
	<td class="<% = xClass %> cell_center"  style="width:<% = P_CON_TABLE_MEISAI_SEARCH_WIDTH_13 %>">
		<% If xClass <> "cell_field cell_field_gray" Then %>
		<% = xShimeTime %>
		<% End If %>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableFieldShiiresaki(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldShiiresaki()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(表示順が仕入先コードでのキーブレーク時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_SHIIRESAKI_CODE					= 12
	Const IDX_SHIIRESAKI_NAME					= 13
	Dim xText
	xText = aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx) & "：" & aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)
%>
<tr>
	<td class="cell_break_level1 cell_left" nowrap colspan="12"><% = xText %></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_NoHacchuData()
%>
<div style="width:900px; margin-top:50px; margin-bottom:50px;">
	<div class="forMessage" style="text-align:center;"><%= MSG_INF007 %></div>
</div>
<%
	Call asCreateHtml_MeisaiSearch_CommonHidden(0)
%>
<input type="hidden" id="intCurrentPage"		value="1" />
<input type="hidden" id="intMeisaiDisplayCount"	value="<% = apintDisplayCount %>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_NoData()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_NoData()
'*  機能概要    : データ無しエラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td rowspan="2">
			<div class="divKensakuJyoken" style="height: 40px; margin : 5px;">
				<table>
				<colgroup>
					<col width="50px">
					<col width="*">
					<col width="*">
				</colgroup>
				<tr>
					<td>納品先</td>
					<td>：</td>
					<td nowrap><% = cfHtmlEncode(apstrNouhinsakiName) %></td>
				</tr>
				<% If apstrHacchuMotoDenpyoNo <> "" Then %>
				<tr>
					<td>発注元伝票番号</td>
					<td>：</td>
					<td><% = cfHtmlEncode(apstrHacchuMotoDenpyoNo) %></td>
				</tr>
				<% End If %>
				<tr>
					<td>納品日</td>
					<td>：</td>
					<td>
					<%
					Select Case apintNouhinbiKubun
					Case P_CON_NOUHINBI_KUBUN_SHITEIBI
						Response.Write apdateNouhinbi
					Case P_CON_NOUHINBI_KUBUN_CHOKKIN
						Response.Write "直近納品日"
					End Select
					%>
					</td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	</table>
	<table>
	<tr>
		<td width="160px">
			<img src="<% = P_CON_IMG_BTN_INSERT_RECORD %>" id="imgInsertRecord_MeisaiSearch" class="img_button" title="食材コード無し行追加"
			 onclick="asOpenPopupInsertRecordLayer();" />
		</td>
	</tr>
	</table>
</div>
<div style="width:900px; margin-top:50px; margin-bottom:50px;">
	<div class="forMessage" style="text-align:center;"><%= MSG_INF007 %></div>
</div>
<%
	Call asCreateHtml_MeisaiSearch_CommonHidden(0)
%>
<input type="hidden" id="intCurrentPage"		value="1" />
<input type="hidden" id="intMeisaiDisplayCount"	value="<% = apintDisplayCount %>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_CommonHidden(ByVal vMaxPage)
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<input type="hidden" id="hidCurrentTime"		value="<% = cfFormatDateTime(Now) %>" />
<input type="hidden" id="hidLastUpdateDate"		value="<% = apstrObLastUpdateDateText %>" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = vMaxPage %>" />
<input type="hidden" id="hidKigyo"				value="<% = aplngKigyo %>" />
<input type="hidden" id="hidTenpo"				value="<% = apintTenpo %>" />
<input type="hidden" id="hidHacchuMotoDenpyoNo"	value="<% = apstrHacchuMotoDenpyoNo %>" />
<input type="hidden" id="hidNouhinbiKubun"		value="<% = apintNouhinbiKubun %>" />
<input type="hidden" id="hidNouhinbi"			value="<% = apdateNouhinbi %>" />
<input type="hidden" id="hidDisplayOrder"		value="<% = apintDisplayOrder %>" />
<input type="hidden" id="blnIsHoliday"			value="<% = cfIIf(apblnIsHoliday, 1, 0) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="strNouhinsaki"			value="<% = cfHtmlEncode(apstrNouhinsakiName) %>" />
<input type="hidden" id="hidShokuzaiCodeShiteiCsv"	value="<% = cfHtmlEncode(apstrShokuzaiCode) %>" />
<input type="hidden" id="hidShokuzaiCodeKubun"  value="<% = cfHtmlEncode(apintShokuzaiCodeKubun) %>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
