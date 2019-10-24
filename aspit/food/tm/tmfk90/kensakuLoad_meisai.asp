<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", 0)
    apstrSelTenpoIndex          = apRequestDataMap.GetStr("lngTenpo")
    apstrBiko                   = apRequestDataMap.GetStr("strBiko")
    aplngSetteiUmu              = apRequestDataMap.GetLng("lngSetteiUmu", P_CON_SETTEI_ZUMI)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apintPageHoukou             = apRequestDataMap.GetLng("intPageHoukou", 0)
    aplngRcdNumber              = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetMeisaiDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And apMeisaiDBResult.RecordCnt = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afGetMeisaiDataList()
'************************************************************************
'*  関数名      : Function afGetMeisaiDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTenpoArray
    Dim xIdx
    
    afGetMeisaiDataList = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [TMP_店舗].[店舗CD]"         '0
    xSql = xSql & ",[TMP_店舗].[店舗名称]"       '1
    xSql = xSql & ",[M_備考].[備考]"             '2
    xSql = xSql & ",[M_備考].[表示順]"           '3    
    xSql = xSql & " FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
	xSql = xSql & ") TMP_店舗  "
    xSql = xSql & " INNER JOIN [M_備考] WITH(NOLOCK)"
    xSql = xSql & "  ON  [TMP_店舗].[企業CD] = [M_備考].[企業CD]"
    xSql = xSql & "  AND [TMP_店舗].[店舗CD] = [M_備考].[店舗CD]"
	xSql = xSql & " WHERE [TMP_店舗].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
	If Left(apstrSelTenpoIndex, 1) <> "0" Then
        xSql = xSql &   " AND [TMP_店舗].[表示順] IN (  "
        xTenpoArray = Split(apstrSelTenpoIndex,",")
        For xIdx = 0 To Ubound(xTenpoArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	     '店舗CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " ) "
    End If
    If apstrBiko <> "" Then
        xSql = xSql &   " AND [M_備考].[備考] LIKE ?  "
        Call xParameterList.AddVarchar("%" & apstrBiko & "%", 52)        '備考, varchar(50)
    End If
    SELECT CASE aplngSetteiUmu
    Case P_CON_SETTEI_ZUMI
        xSql = xSql & "  AND [M_備考].[企業CD] IS NOT NULL"
    Case P_CON_SETTEI_MISETTEI
        xSql = xSql & "  AND [M_備考].[企業CD] IS NULL"
    End Select

    '店舗見出し行用SELECT↓
    xSql = xSql & " UNION ALL "
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & " [TMP_店舗].[店舗CD]"         '0
    xSql = xSql & ",[TMP_店舗].[店舗名称]"       '1
    xSql = xSql & ",'' AS 備考 "                 '2
    xSql = xSql & ",-1 AS 表示順"                '3    
    xSql = xSql & " FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
	xSql = xSql & ") TMP_店舗  "
    xSql = xSql & " LEFT JOIN [M_備考] WITH(NOLOCK)"
    xSql = xSql & "  ON  [TMP_店舗].[企業CD] = [M_備考].[企業CD]"
    xSql = xSql & "  AND [TMP_店舗].[店舗CD] = [M_備考].[店舗CD]"
	xSql = xSql & " WHERE [TMP_店舗].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
	If Left(apstrSelTenpoIndex, 1) <> "0" Then
        xSql = xSql &   " AND [TMP_店舗].[表示順] IN (  "
        xTenpoArray = Split(apstrSelTenpoIndex,",")
        For xIdx = 0 To Ubound(xTenpoArray)
            If xIdx <> 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xTenpoArray(xIdx), 4, 0)	     '店舗CD:Numeric(4, 0)
        Next 
	    xSql = xSql & " ) "
    End If
    If apstrBiko <> "" Then
        xSql = xSql &   " AND [M_備考].[備考] LIKE ?  "
        Call xParameterList.AddVarchar("%" & apstrBiko & "%", 52)        '備考, varchar(50)
    End If
    SELECT CASE aplngSetteiUmu
    Case P_CON_SETTEI_ZUMI
        xSql = xSql & "  AND [M_備考].[企業CD] IS NOT NULL"
    Case P_CON_SETTEI_MISETTEI
        xSql = xSql & "  AND [M_備考].[企業CD] IS NULL"
    End Select
    xSql = xSql & " ORDER BY [TMP_店舗].[店舗CD],[表示順]"

    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetMeisaiDataList(kensakuLoad_meisai.asp)", apintPageHoukou, aplngDisplayCount, aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetMeisaiDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">

<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (apMeisaiDBResult.RecordCnt + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons">
<tr valign="top">
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(apMeisaiDBResult.RecordCnt) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL)%>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="intMeisaiDisplayCount" value="<% cwStr(aplngDisplayCount) %>" />
<input type="hidden" id="lngRcdNumber"          value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="intPageHoukou"         value="<% cwStr(apintPageHoukou) %>" />
<input type="hidden" id="lngTenpo"              value="<% cwStr(apstrSelTenpoIndex) %>" />
<input type="hidden" id="strBiko"               value="<% cwStr(apstrBiko) %>" />
<input type="hidden" id="lngSetteiUmu"          value="<% cwStr(aplngSetteiUmu) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="450px" nowrap>備考</td>
    <td class="cell_header cell_center" width="100px" nowrap>表示順</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************

    Const IDX_TENPO_CODE                = 0
    Const IDX_TENPO_NAME                = 1
    Const IDX_BIKO                      = 2
    Const IDX_HYOJIJYUN                 = 3

    '店舗行
    If apMeisaiDBResult.RecordTbl(IDX_BIKO, vIdx) = "" Then
%>
<tr>

    <td class="cell_header3 sub_cell_header3 cell_left cell_left" nowrap colspan ="2">
        <span class="forLinkText" onclick="asOpenRegistLayer(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>
                                                           ,'<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx)) %>',0)">
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>: <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx)) %>
        </span>
    </td>
</tr>
<%
    Else
    '備考行
%>
<tr>

    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_BIKO, vIdx)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HYOJIJYUN, vIdx)) %>
    </td>
</tr>
<%
    End If
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20 新規作成 by酒匂
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
