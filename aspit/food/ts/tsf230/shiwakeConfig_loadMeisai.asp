<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadMeisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadMeisai.asp
'*  機能概要    : 売上・小口現金仕訳設定画面の店舗検索明細画面
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim apintDisplayCount   '表示件数
Dim apstrTenpoList      '店舗
Dim apintExistsFilter   '設定
Dim apstrKitenDay       '閉店起点日
Dim aplngPageHoukou     '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
Dim aplngRcdNumber      '検索開始レコード位置
Dim apRequestDataMap
Dim apMeisaiDBResult
Dim aplngResultCode
    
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
    apintDisplayCount   = apRequestDataMap.GetInt("intDisplayCount", 0)
    apstrTenpoList      = apRequestDataMap.GetStr("arrTenpoList")
    apintExistsFilter   = apRequestDataMap.GetInt("intExistsFilter", P_CON_FILTER_ALL)
    apstrKitenDay       = apRequestDataMap.GetStr("strKitenDay")
    aplngPageHoukou     = apRequestDataMap.GetInt("lngPageHoukou", 0)
    aplngRcdNumber      = apRequestDataMap.GetLng("lngRcdNumber", 0)
    agstrLogName        = SESSION("PROCID")
    'agblnDebugMode      = True
    aplngResultCode     = G_CON_RESULT_CODE_SUCCESSFUL
    If agblnDebugMode Then
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadMeisai.asp):apintDisplayCount=" & apintDisplayCount, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadMeisai.asp):apstrTenpoList=" & apstrTenpoList, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadMeisai.asp):apintExistsFilter=" & apintExistsFilter, "Debug", agstrLogName)
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '明細データ取得
        Call asLoadMeisai()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    
    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml()
    Set apRequestDataMap = Nothing

Sub asLoadMeisai()
'************************************************************************
'*  関数名      : Function asLoadMeisai()
'*  機能概要    : 明細データ取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xArray
    Dim xIdx
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP.店舗CD"
    xSql = xSql & ",TMP.店舗名称"
    Select Case apintExistsFilter
    Case P_CON_FILTER_EXISTS
        xSql = xSql & ",1 AS 設定有無"
    Case P_CON_FILTER_NOT_EXISTS
        xSql = xSql & ",0 AS 設定有無"
    Case P_CON_FILTER_ALL
        xSql = xSql & ",CASE WHEN EXISTS "
        xSql = xSql & "(SELECT * FROM [M_会計連携売上小口現金仕訳設定] AS 仕訳設定 WITH(NOLOCK)"
        xSql = xSql & " WHERE 仕訳設定.[企業CD] = TMP.企業CD"
        xSql = xSql & " AND 仕訳設定.[店舗CD] = TMP.店舗CD"
        xSql = xSql & ") THEN 1 ELSE 0 END AS 設定有無"
    End Select
    xSql = xSql & " FROM ("
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS 企業CD"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)
    xSql = xSql & ",0 AS 店舗CD"
    xSql = xSql & ",'企業基本設定' AS 店舗名称"
    xSql = xSql & " "
    xSql = xSql & "UNION ALL"
    xSql = xSql & " "
    xSql = xSql & "SELECT"
    xSql = xSql & " TMP_店舗.企業CD"
    xSql = xSql & ",TMP_店舗.店舗CD"
    xSql = xSql & ",TMP_店舗.店舗名称"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, Session("wk_ComCd"), Session("LogonId"), G_CON_TENPO_KBN_TENPO_HAISOU, apstrKitenDay, "0", apstrTenpoList, xParameterList)
    xSql = xSql & ") AS TMP_店舗"
    xSql = xSql & ") AS TMP"
    If apintExistsFilter <> P_CON_FILTER_ALL Then
        Select Case apintExistsFilter
        Case P_CON_FILTER_EXISTS
            xSql = xSql & " WHERE EXISTS "
        Case P_CON_FILTER_NOT_EXISTS
            xSql = xSql & " WHERE NOT EXISTS "
        End Select
        xSql = xSql & "(SELECT * FROM [M_会計連携売上小口現金仕訳設定] AS 仕訳設定 WITH(NOLOCK)"
        xSql = xSql & " WHERE 仕訳設定.[企業CD] = TMP.企業CD"
        xSql = xSql & " AND 仕訳設定.[店舗CD] = TMP.店舗CD"
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY TMP.店舗CD"

    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "asLoadMeisai(shiwakeConfig_loadMeisai.asp)", aplngPageHoukou, apintDisplayCount, aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xCurrentPage        '現在ページ
Dim xMaxPage            '総ページ数
Dim xVisibleBtnPrev     '前ページボタン表示スタイル
Dim xVisibleBtnNext     '次ページボタン表示スタイル
Dim xIdx

    '現在ページ
    xCurrentPage = apMeisaiDBResult.RecordNumber/apintDisplayCount + 1
    '総ページ数
    xMaxPage = (apMeisaiDBResult.RecordCnt + apintDisplayCount - 1) \ apintDisplayCount
    'ボタン表示制御
    If apMeisaiDBResult.DetailCode = BUTTON_BACK Or apMeisaiDBResult.DetailCode = BUTTON_BOTH Then
        xVisibleBtnPrev = "visible"
    Else
        xVisibleBtnPrev = "hidden"
    End If
    If apMeisaiDBResult.DetailCode = BUTTON_NEXT Or apMeisaiDBResult.DetailCode = BUTTON_BOTH Then
        xVisibleBtnNext = "visible"
    Else
        xVisibleBtnNext = "hidden"
    End If

    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
%>
<div style="padding: 5px;">
    <%'ページ制御ボタン群'%>
    <table style="margin: 5px 0px;">
    <tr>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgShiwakeConfig_MeisaiPagePrev2" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgShiwakeConfig_MeisaiPagePrev" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td width="140px" class="cell_right">
            <select id="selShiwakeConfig_MeisaiCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
            <% If apMeisaiDBResult.RecordCnt > 0 Then %>
            <%  For xIdx = 1 To xMaxPage %>
                <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, xCurrentPage)) %>><% cwStr(xIdx) %></option>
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
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgShiwakeConfig_MeisaiPageNext" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgShiwakeConfig_MeisaiPageNext2" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
        <td width="140px" class="cell_right" style="padding-right: 10px">
            表示件数
            <select id="selShiwakeConfig_MeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    </table>
</div>


<table id="tblShiwakeConfig_TenpoList" class="tbl_shadow tbl_border">
<thead>
    <tr>
        <td style="width:60px" class="cell_header cell_center">設定</td>
        <td style="width:60px" class="cell_header cell_center">店舗CD</td>
        <td style="width:300px" class="cell_header cell_center">店舗名</td>
    </tr>
</thead>
<%
Const X_IDX_TENPO_CODE = 0  '店舗CD
Const X_IDX_TENPO_NAME = 1  '店舗名称
Const X_IDX_EXISTS     = 2  '設定有無
%>
<tbody>
    <% For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2) %>
    <tr>
        <% If CInt(apMeisaiDBResult.RecordTbl(X_IDX_TENPO_CODE, xIdx)) = 0 Then %>
        <td class="cell_header cell_center">
            <% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(X_IDX_EXISTS, xIdx) = 1, "有", "")) %>
        </td>
        <td class="cell_header cell_left" colspan="2">
            <span class="forLinkText" style="color: white;" onclick="asLoadLayerList(0)">企業基本設定</span>
        </td>
        <% Else %>
        <td class="cell_field cell_center">
            <% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(X_IDX_EXISTS, xIdx) = 1, "有", "")) %>
        </td>
        <td class="cell_field cell_right">
            <% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TENPO_CODE, xIdx)) %>
        </td>
        <td class="cell_field cell_left">
            <span class="forLinkText" onclick="asLoadLayerList(<%= apMeisaiDBResult.RecordTbl(X_IDX_TENPO_CODE, xIdx) %>)"><% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TENPO_NAME, xIdx)) %></span>
        </td>
        <% End If %>
    </tr>
    <% Next %>
</tbody>
</table>
<input type="hidden" id="hidShiwakeConfig_TenpoList"        value="<% cwStr(apstrTenpoList) %>" />
<input type="hidden" id="hidShiwakeConfig_ExistsFilter"     value="<% cwStr(apintExistsFilter) %>" />
<input type="hidden" id="hidShiwakeConfig_MeisaiRcdNumber"  value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="hidShiwakeConfig_MeisaiMaxPage"    value="<% cwStr(xMaxPage) %>" />
<%
    End If
%>
<input type="hidden" id="hidShiwakeConfig_ResultCode" value="<% cwStr(aplngResultCode) %>" />
<%
End Sub
%>
