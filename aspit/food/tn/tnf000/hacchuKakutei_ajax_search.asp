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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : hacchuKakutei_ajax_search.asp
'*  機能概要    : 発注確定明細表示処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   納品先店舗が空白時の処理追加 by 末永
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言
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
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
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
	Call asMain_HacchuKakutei()
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_HacchuKakutei()
	Case G_CON_RESULT_CODE_NO_DATA
		Response.Clear()
		Call asCreateHtml_HacchuKakutei_NoData()
	Case Else
		Response.Clear()
		Call asCreateHtml_HacchuKakutei_Error()
	End Select
	Set apRequestDataMap = Nothing

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
Sub asMain_HacchuKakutei()
'************************************************************************
'*  関数名      : Sub asMain_HacchuKakutei()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' 発注確定用のワークテーブル作成
		'--------------------------------------------------------
		If Not afCreateWorkData_HacchuKakutei() Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Sub
		End If
	Else
		'--------------------------------------------------------
		' 画面の内容を発注確定用のワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_HacchuKakutei() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 発注確定用の明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkData_HacchuKakutei() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub


Sub asCreateHtml_HacchuKakutei()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakutei()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   納品先店舗が空白時の処理追加 by 末永
'************************************************************************
	Const IDX_REMAINING_TIME	= 4
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xShowShimeTimeAlert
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
		If CInt(aparrRecordTbl(IDX_REMAINING_TIME, xIdx)) <= 30 Then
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
		<td>
			<div class="divKensakuJyoken" style="margin : 5px;">
				<table>
				<colgroup>
					<col width="40px">
					<col width="*">
					<col width="*" style="min-width:180px;">
				</colgroup>
				<tr>
					<td>企業</td>
					<td>：</td>
					<td nowrap><% = cfHtmlEncode(apstrNouhinsakiName) %></td>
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
	</table>
	
	<table>
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll_HacchuKakuteiSearch" class="img_button" alt="全選択" title="全選択"
			 onclick="$('#divResult_HacchuKakutei input.blnKakuteiFlg').prop('checked',true);" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel_HacchuKakuteiSearch" class="img_button" alt="全選択解除" title="全選択解除"
			 onclick="$('#divResult_HacchuKakutei input.blnKakuteiFlg').prop('checked',false);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_HacchuKakuteiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_HacchuKakuteiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_HacchuKakuteiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_HacchuKakuteiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_HacchuKakuteiSearch(this);">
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
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_HacchuKakuteiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_HacchuKakuteiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_HacchuKakuteiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_HacchuKakuteiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_HacchuKakuteiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<% If aplngRecordCnt > 0 Then %>
<div id="divResult_HacchuKakutei" style="margin-top: 5px;">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_HacchuKakutei_TableHeader()
	For xIdx = 0 To aplngRecordCnt - 1
	    If apintTenpo = 0 Then
	        If xIdx = 0 Then
	            Call asCreateHtml_HacchuKakutei_TableTenpoHeader(xIdx)
	        Else
	            If CLng(aparrRecordTbl(9,xIdx - 1)) <> CLng(aparrRecordTbl(9,xIdx)) Then
	                Call asCreateHtml_HacchuKakutei_TableTenpoHeader(xIdx)
	            End If
	        End If
	    End If
		Call asCreateHtml_HacchuKakutei_TableField(xIdx)
	Next
	%>
	</table>
</div>
<% End If %>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="hidCurrentTime"		value="<% = cfFormatDateTime(Now) %>" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="hidKigyo"				value="<% = aplngKigyo %>" />
<input type="hidden" id="hidTenpo"				value="<% = apintTenpo %>" />
<input type="hidden" id="strChokkinHacchuShimeTime"			value="<% = apstrChokkinHacchuShimeTime %>" />
<input type="hidden" id="strChokkinHacchuShimeDate"			value="<% = apstrChokkinHacchuShimeDate %>" />
<input type="hidden" id="strChokkinHacchuShimeWeek"			value="<% = apstrChokkinHacchuShimeWeek %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_HacchuKakutei_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakutei_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
<colgroup>
	<col width="50px"><%'確定'%>
	<col width="*" style="min-width:180px;"><%'仕入先名'%>
	<col width="130px"><%'締実行まで残り時間'%>
	<col width="110px"><%'発注書送信方法'%>
	<col width="110px"><%'発注元伝票番号'%>
	<col width="60px"><%'納品日'%>
	<col width="60px"><%'ｺｰﾄﾞ有'%>
	<col width="60px"><%'ｺｰﾄﾞ無'%>
	<col width="60px"><%'発注元伝票番号・納品日変更'%>
</colgroup>
<tr>
	<td class="cell_header cell_center" rowspan="2" nowrap>確定</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>仕入先名</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>締実行まで残り時間</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>発注書送信方法</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>発注元伝票番号</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>納品日</td>
	<td class="cell_header cell_center" colspan="2" nowrap>発注行数</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>発注元伝票番号<br>納品日変更</td>
</tr>
<tr>
	<td class="cell_header cell_center" nowrap>ｺｰﾄﾞ有</td>
	<td class="cell_header cell_center" nowrap>ｺｰﾄﾞ無</td>
</tr>
<%
End Sub

Sub asCreateHtml_HacchuKakutei_TableTenpoHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakutei_TableTenpoHeader()
'*  機能概要    : 検索処理結果の店舗ヘッダHTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注3次) 新規作成 by 末永
'************************************************************************
%>
<tr>
    <td class="cell_field2 cell_left" colspan=10 nowrap><%=aparrRecordTbl(10,vIdx) %></td>
</tr>
<%
End Sub

Sub asCreateHtml_HacchuKakutei_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakutei_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_KAKUTEI_FLG		= 0
	Const IDX_SAKI_SHIIRESAKI	= 1
	Const IDX_NOUHINBI			= 2
	Const IDX_SHIIRESAKI_NAME	= 3
	Const IDX_REMAINING_TIME	= 4
	Const IDX_SEND_METHOD		= 5
	Const IDX_COUNT_HAS_CODE	= 6
	Const IDX_COUNT_NO_CODE		= 7
	Const IDX_MOTO_DENPYO_NO	= 8
	Const IDX_TENPO_CODE        = 9
	Dim xstrNouhinsakiName
    If Not afGetNouhinsaki_ChangeDenpyoLayer(aplngKigyo,aparrRecordTbl(IDX_TENPO_CODE,vIdx),aparrRecordTbl(1,vIdx))	Then
        Exit Sub
    End If
%>
<tr>
	<td class="cell_field cell_center" nowrap>
		<input type="hidden" id="lngSakiShiiresaki_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SAKI_SHIIRESAKI, vIdx) %>" />
		<input type="hidden" id="strSakiShiiresakiName_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx) %>" />
		<input type="hidden" id="intNouhinsakiTenpoCd_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_TENPO_CODE,vIdx) %>" />
		<input type="hidden" id="strNouhinsakiName_<% = vIdx %>" value="<% = apstrNouhinsakiName_Layer %>" />
		<input type="hidden" id="strHacchuMotoDenpyoNo_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_MOTO_DENPYO_NO, vIdx) %>" />
		<input type="hidden" id="strNouhinbi_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_NOUHINBI, vIdx) %>" />		
		<input type="checkbox" id="blnKakuteiFlg_<% = vIdx %>" value="1" class="blnKakuteiFlg"
		 <% = cfCompareToChecked(CInt(aparrRecordTbl(IDX_KAKUTEI_FLG, vIdx)), "1") %> />
	</td>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<% = afFormatRemainingTime(aparrRecordTbl(IDX_REMAINING_TIME, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<% = afGetSendMethodName(aparrRecordTbl(IDX_SEND_METHOD, vIdx)) %>
	</td>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_MOTO_DENPYO_NO, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<% = Right(aparrRecordTbl(IDX_NOUHINBI, vIdx), 5) %>
	</td>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_COUNT_HAS_CODE, vIdx)) %>
	</td>
	<td class="cell_field cell_right" nowrap>
		<span class="red"><% = cfHtmlEncode(aparrRecordTbl(IDX_COUNT_NO_CODE, vIdx)) %></span>
	</td>
	<td class="cell_field cell_center" >
		<img src="<% = P_CON_IMG_BTN_SYUSEI %>" id="imgHenkou_Data_<%=vIdx%>" class="img_button"   onMouseOver="imgDenpyoSyuseiOver(<%=vIdx%>)" onMouseOut="imgDenpyoSyuseiOut(<%=vIdx%>)" onclick="asOpenPopupDenpyoChangeLayer(<%=vIdx %>);" />
	</td>	
</tr>
<%
End Sub

Function afFormatRemainingTime(ByVal vintRemainingTime)
'************************************************************************
'*  関数名      : Function afFormatRemainingTime()
'*  機能概要    : 残り時間の表示書式を整形する
'*  引数        : ByVal vintRemainingTime : 残り時間
'*  戻り値      : 残り時間
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xHour
	Dim xMinute
On Error Resume Next
	afFormatRemainingTime = ""
	xHour = Int(CInt(vintRemainingTime) / 60)
	xMinute = CInt(vintRemainingTime) Mod 60
	If xHour >= 24 Then
		afFormatRemainingTime = "24時間以上"
	ElseIf xHour > 0 Then
		If xMinute = 0 Then
			afFormatRemainingTime = xHour & "時間"
		Else
			afFormatRemainingTime = xHour & "時間" & xMinute & "分"
		End If
	ElseIf xHour = 0 Then
		If xMinute >= 30 Then
			afFormatRemainingTime = xMinute & "分"
		Else
			afFormatRemainingTime = "<span class='red'>" & xMinute & "分</span>"
		End If
	End If
End Function


Sub asCreateHtml_HacchuKakutei_NoData()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakutei_NoData()
'*  機能概要    : データ無しエラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<div style="width:900px; margin-top:50px; margin-bottom:50px;">
	<div class="forMessage" style="text-align:center;"><%= MSG_INF007 %></div>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="<% = apintResultCode %>" />
<input type="hidden" id="hidCurrentTime"		value="<% = cfFormatDateTime(Now) %>" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = 0 %>" />
<input type="hidden" id="hidKigyo"				value="<% = aplngKigyo %>" />
<input type="hidden" id="hidTenpo"				value="<% = apintTenpo %>" />
<input type="hidden" id="intCurrentPage"		value="<% = 0 %>" />
<input type="hidden" id="intMeisaiDisplayCount"	value="<% = 0 %>" />
<input type="hidden" id="strChokkinHacchuShimeTime"			value="<% = apstrChokkinHacchuShimeTime %>" />
<input type="hidden" id="strChokkinHacchuShimeDate"			value="<% = apstrChokkinHacchuShimeDate %>" />
<input type="hidden" id="strChokkinHacchuShimeWeek"			value="<% = apstrChokkinHacchuShimeWeek %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub

Sub asCreateHtml_HacchuKakutei_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HacchuKakutei_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult"	value="<% = apintResultCode %>" />
<%	
End Sub
%>
