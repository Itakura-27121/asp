<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf220/const.asp"-->
<!--#INCLUDE FILE="../thf220/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	'■変数宣言
'	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apintDefault_ErrCd			'エラーコード
	Dim xRequestDataMap             'POST値格納用

	Dim aplngRecordNumber			'検索開始レコード位置

    Dim apReloadFlag                'リロードフラグ
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	Call csCollectOperationLog("検索実行")
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set xRequestDataMap = New RequestDataMap
	apstrLogName				= xRequestDataMap.GetStr("strLogName")
	apdateTaishoKikanFrom		= xRequestDataMap.GetStr("dateTaishoKikanFrom")                         '対象期間From
	apdateTaishoKikanTo			= xRequestDataMap.GetStr("dateTaishoKikanTo")                           '対象期間To
	apintDisplayCount			= xRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)    '表示件数
'	apstrWorkCreateDate			= xRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= xRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= xRequestDataMap.GetStr("strSourceId")
	
	apintSort                   = xRequestDataMap.GetInt("nameSort", 1)
    aplngRecordNumber           = xRequestDataMap.GetLng("lngRecordNumber", 1)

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
	Response.Clear()
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_MeisaiSearch()
	Else
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
	
	'--------------------------------------------------------
	' 処理ステータスが処理中のまま時間が経過しているものを異常終了とする
	'--------------------------------------------------------
	If Not afUpdateUploadLog() Then
		Exit Sub
	End If

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetUploadLogDataList() Then
		Exit Sub
	End If
	
End Sub

'************************************************************************
'*  関数名      : afUpdateUploadLog
'*  機能概要    : アップロードログを更新
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 処理ステータスが処理中のまま時間が経過(2時間)しているものを異常終了とする
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afUpdateUploadLog()
    Dim xSql
    Dim xTempCnt
    Dim xResultCode

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注  "
    xSql = xSql & "SET "
    xSql = xSql & "    L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注.処理ｽﾃｰﾀｽ = 999  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注.企業CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    If CStr(Session("Wk_ComType")) = CON_TENPO Then
        xSql = xSql & "    AND L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注.店舗CD = ? "
	    Call xParameterList.AddNumeric(Session("WK_BrcCD"), 4, 0)	'店舗CD
    End If
    xSql = xSql & "    AND L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注.処理ｽﾃｰﾀｽ IN (0,1,2,3,4) "
    xSql = xSql & "    AND L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注.実行日時 < DATEADD(HOUR, - 2, GETDATE()) "

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateUploadLog(meisai_ajax_search.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    afUpdateUploadLog = True

End Function

Function afGetUploadLogDataList()
'************************************************************************
'*  関数名      : Function afGetUploadLogDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode

    Dim xPageHoukou         '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
	
    xPageHoukou   = cfRequestToCInt("intMeisai_PageHoukou",0)
	
    afGetUploadLogDataList = False
	
	Set xParameterList = New ParameterList
	
	'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      [処理対象ﾌｧｲﾙ名] "  '0
    xSql = xSql & "    , [実行日時] "        '1
    xSql = xSql & "    , [実行ﾕｰｻﾞID] "      '2
    xSql = xSql & "    , [処理ｽﾃｰﾀｽ] "       '3
    xSql = xSql & "    , [対象件数] "        '4
    xSql = xSql & "    , [追加件数] "        '5
    xSql = xSql & "    , [更新件数] "        '6
    xSql = xSql & "    , [ｴﾗｰ件数] "         '7
    xSql = xSql & "    , [更新結果ﾌｧｲﾙ名] "  '8
    xSql = xSql & "    , [処理ID] "          '9
    xSql = xSql & "FROM "
    xSql = xSql & "    [dbo].[L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注]  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [企業CD] = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    If CStr(Session("Wk_ComType")) = CON_TENPO Then
        xSql = xSql & "    AND [店舗CD] = ? "
	    Call xParameterList.AddNumeric(Session("WK_BrcCD"), 4, 0)	'店舗CD
    End If
    xSql = xSql & "    AND [実行日時] BETWEEN ? AND ? "
	Call xParameterList.AddVarchar(apdateTaishoKikanFrom & " 00:00:00", 19)  '実行日時From
	Call xParameterList.AddVarchar(apdateTaishoKikanTo & " 99:99:99", 19)	 '実行日時To
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [実行日時] "
    If apintSort = P_CON_SORT_DESC Then
        '実行日時降順の場合
        xSql = xSql & "    DESC "
    End If
	
    xResultCode = cfSelectPageData_CPT(xSql, xParameterList, xPageHoukou, apintDisplayCount, aplngRecordNumber, aplngRecordCnt, aparrRecordTbl, "afGetUploadLogDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
		Erase aparrRecordTbl
		apintDefault_ErrCd = P_CON_MEISAI_NONE
    Case SQL_DATA_DEL
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetUploadLogDataList = True
	
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx

	' 現在ページ
	apintCurrentPage = Int(aplngRecordNumber/apintDisplayCount) + 1
	
	' 総ページ数
	xMaxPage = (aplngRecordCnt + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divAttentionMessage" class="forMessage nodisp" align="center">サーバーの混雑状況、アップしたデータ量により更新に10分以上かかる場合がございます</div>
<div id="divPageButtons">
	<table>
	<tr>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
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
			（<% = aplngRecordCnt %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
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
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
    apReloadFlag = False
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To UBound(aparrRecordTbl, 2)
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	    value="0" />
<input type="hidden" id="hidMeisai_CurrentPage"     value="<%=apintCurrentPage%>" />
<input type="hidden" id="hidMeisai_RecordNumber"    value="<%=aplngRecordNumber%>" />
<input type="hidden" id="hidMeisai_DisplayCount"    value="<%=apintDisplayCount%>" />
<input type="hidden" id="hidMaxPage"                value="<%=xMaxPage%>" />

<%'ファイルダウンロード用フォーム%>
<form name="frmUploadHistoryLayer_FileDownload" action="uploadhistory_fileDL.asp" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName" 		id="hidUploadHistoryLayer_FileDownloadLogName"   value="<%=apstrLogName%>">
	<input type="hidden" name="hidShoriID" 		id="idUploadHistoryLayer_FileDownload_ShoriID" 	 value>
	<input type="hidden" name="hidFileKubun" 	id="idUploadHistoryLayer_FileDownload_FileKubun" value>
</form>

<%'リロードフラグ%>
<input type="hidden" id="hidReloadFlag"             value="<%=apReloadFlag%>" />

<script type="text/javascript">
<!--
        $(function () {
            asReload()
        })
// -->
</script>


<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
<colgroup>
	<col width="150px">
	<col width="120px">
	<col width="80px">
	<col width="90px">
	<col width="70px">
	<col width="70px">
	<col width="70px">
	<col width="120px">
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap>アップロードファイル</td>
	<td class="cell_header cell_center" nowrap>実行日時</td>
	<td class="cell_header cell_center" nowrap>実行ユーザID</td>
	<td class="cell_header cell_center" nowrap>処理ステータス</td>
	<td class="cell_header cell_center" nowrap>対象件数</td>
	<td class="cell_header cell_center" nowrap>追加件数</td>
	<td class="cell_header cell_center" nowrap>更新件数</td>
	<td class="cell_header cell_center" nowrap>エラー件数</td>
	<td class="cell_header cell_center" nowrap>更新結果</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
    Dim xStatus             '処理ステータス
    Dim xStatusColor        '処理ステータス文字色
    Dim xStatusString       '処理ステータス文字列
    Dim xErrorCount         'エラー件数
    Dim xErrorCountColor    'エラー件数文字色
    Dim xUpdateResult       '更新結果
    Dim xUserId             '実行ユーザID
    
    '【実行ユーザID】編集
    xUserId = aparrRecordTbl(2, vIdx)

    '【処理ステータス】編集
    xStatus = Cint(aparrRecordTbl(3, vIdx))
    Select Case xStatus
    Case 0,1,2,3,4
        xStatusColor = "Blue"
        xStatusString = "処理中(" & xStatus & "/5)"

        '自ユーザ分が処理中の場合のみリロード
        If Session("LogonID") = xUserId Then
            apReloadFlag = True 'リロードフラグON
        End If
    Case 100
        xStatusColor = "Black"
        xStatusString = "正常終了"
    Case Else
        xStatusColor = "Red"
        Select Case xStatus
        Case 101
            xStatusString = "ｴﾗｰﾃﾞｰﾀ有り"
        Case 102
            xStatusString = "ﾌｫｰﾏｯﾄｴﾗｰ"
        Case Else
            xStatusString = "異常終了"
        End Select
    End Select

    '【エラー件数】編集
    xErrorCount = Cint(aparrRecordTbl(7, vIdx))
    If xErrorCount > 0 Then
        xErrorCountColor = "Red"
    Else
        xErrorCountColor = "Black"
    End If

    '【更新結果】編集
    xUpdateResult = aparrRecordTbl(8, vIdx)
%>
<tr>
    <!--アップロードファイル-->
	<td class="cell_field cell_left" nowrap>
        <span class='fileLink' onclick="asUploadHistoryLayer_DownloadFile(<%=Trim(CStr(aparrRecordTbl(9,vIdx)))%>, 1)">
            <img src='<%=G_CON_IMG_BTN_FILE%>' alt='アップロードファイル' title='アップロードファイル'/>
            <%=aparrRecordTbl(0, vIdx)%>
        </span>
    </td>
    <!--実行日時-->
	<td class="cell_field cell_center" nowrap>
        <%=aparrRecordTbl(1, vIdx)%>
	</td>
    <!--実行ユーザID-->
	<td class="cell_field cell_center" nowrap>
        <%=xUserId%>
	</td>
    <!--処理ステータス-->
	<td class="cell_field cell_center" nowrap style='color:<%=xStatusColor%>'>
        <%=xStatusString%>
	</td>
    <!--対象件数-->
	<td class="cell_field cell_right" nowrap>
        <%=aparrRecordTbl(4, vIdx)%>
	</td>
    <!--追加件数-->
	<td class="cell_field cell_right" nowrap>
        <%=aparrRecordTbl(5, vIdx)%>
	</td>
    <!--更新件数-->
	<td class="cell_field cell_right" nowrap>
        <%=aparrRecordTbl(6, vIdx)%>
	</td>
    <!--エラー件数-->
	<td class="cell_field cell_right" nowrap style='color:<%=xErrorCountColor%>'>
        <%=xErrorCount%>
	</td>
    <!--更新結果-->
    <td class="cell_field cell_center" nowrap>
        <%If Len(xUpdateResult) Then%>
            <span class='fileLink'>
                <img src='<%=G_CON_IMG_BTN_FILE%>' alt='更新結果' title='更新結果'/ onclick="asUploadHistoryLayer_DownloadFile(<%=Trim(CStr(aparrRecordTbl(9,vIdx)))%>, 2)">
            </span>
        <%End If%>
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintDefault_ErrCd %>" />
<%	
End Sub
%>
