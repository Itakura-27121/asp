<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : Shiiresaki_kensakuLoad_meisai.asp
'*  機能概要    : 仕入先検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    Dim apstrShiiresakiCodeFrom_Insert
    Dim apstrShiiresakiCodeTo_Insert
    Dim apstrShiiresakiName_Insert
    Dim aplngDisplayTarget_Insert
    Dim apMaxPage
    Dim apAllCode
    Dim apSelectCode
    Dim apMode
    Dim apGroupCode
    Dim apTenpoCode
    Dim apSelectTenpoCode
    Dim aplngSelectTenpoCode

    '登録/更新処理確認用
    Const P_CON_KENSAKU_MODE_INSERT = 1 '登録
    Const P_CON_KENSAKU_MODE_UPDATE = 2 '更新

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
    apstrShiiresakiCodeFrom_Insert          = apRequestDataMap.GetStr("idShiiresakiCodeFrom_Insert")                    '検索仕入先コードFrom
    apstrShiiresakiCodeTo_Insert            = apRequestDataMap.GetStr("idShiiresakiCodeTo_Insert")                      '検索仕入先コードTo
    apstrShiiresakiName_Insert              = apRequestDataMap.GetStr("strShiiresakiName_Insert")                       '検索仕入先名
    aplngDisplayTarget_Insert               = apRequestDataMap.GetLng("lngDisplayTarget", P_CON_DISPLAY_TARGET_SELECT)  '検索対象
    aplngDisplayCount                       = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)       '表示件数
    aplngCurrentPage                        = apRequestDataMap.GetLng("lngCurrentPage", 1)                              '現在ページ
    apstrSourceId                           = apRequestDataMap.GetStr("strSourceId")                                    '処理原因
    apstrKitenDay                           = apRequestDataMap.GetStr("idInsert_KitenDay")                              '基点日
    apMode                                  = apRequestDataMap.GetLng("hidMode", 1)                                     'モード 1:新規登録時 2:仕入先ｸﾞﾙｰﾌﾟ選択時
    apSelectCode                            = apRequestDataMap.GetStr("hidSelectShiiresaki")                            '選択仕入先コード
    apGroupCode                             = apRequestDataMap.GetLng("hidGroupCode", 0)                                '選択仕入先ｸﾞﾙｰﾌﾟコード
    apTenpoCode                             = apRequestDataMap.GetLng("hideSelectTenpoCode_Insert", 0)                  '選択店舗コード
    apSelectTenpoCode                       = apRequestDataMap.GetLng("lngTenpo_Insert", 0)                             '選択店舗コード(セレクトボックス)
    apblnIsError                            = apRequestDataMap.GetBool("blnIsError")                                    
    agstrLogName                            = apRequestDataMap.GetStr("strLogName")                       
    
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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or aplngResultCode = P_CON_RESULT_CODE_DELETE Then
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If apblnIsTenpo Then
        aplngSelectTenpoCode = aplngLogonTenpoCd
    Else
        aplngSelectTenpoCode = afGetTenpoCd(aplngLogonKigyoCd, apSelectTenpoCode)
    End If    

    '更新時かつ検索時
    If apMode = P_CON_KENSAKU_MODE_UPDATE And apstrSourceId = "" Then    
        If Not afGetShiiresakiDataList() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------

    If Not afGetShiiresakiGroupMasterDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afGetShiiresakiDataList()
'************************************************************************
'*  関数名      : Function afGetShiiresakiDataList
'*  機能概要    : 選択仕入先データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xShiiresakiCD

    Set xParameterList = New ParameterList

    afGetShiiresakiDataList = False

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   仕入先CD "
    xSql = xSql & "   , 仕入先区分 "
    xSql = xSql & " FROM M_発注用仕入先ｸﾞﾙｰﾌﾟ "    
    xSql = xSql & " WHERE M_発注用仕入先ｸﾞﾙｰﾌﾟ.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)               '企業CD, numeric(8, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.店舗CD = ?"    
    Call xParameterList.AddNumeric(apTenpoCode, 4, 0)                     '店舗CD, numeric(4, 0)
    If apGroupCode <> 0 Then
        xSql = xSql & " AND 仕入先ｸﾞﾙｰﾌﾟCD = ? "
        Call xParameterList.AddNumeric(apGroupCode, 4, 0)                     '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetShiiresakiDataList(Shiiresaki_kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        For xIdx = 0 To Ubound(xDBResult.RecordTbl, 2)
            If CLng(xDBResult.RecordTbl(1, xIdx)) = 1 Then
                xShiiresakiCD = CLng(xDBResult.RecordTbl(0, xIdx)) + 100000000
            Else
                xShiiresakiCD = CLng(xDBResult.RecordTbl(0, xIdx)) + 200000000
            End If
            apSelectCode = apSelectCode &  "|" & CStr(xShiiresakiCD)
        Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShiiresakiDataList = True
    
End Function

Function afGetShiiresakiGroupMasterDataList()
'************************************************************************
'*  関数名      : Function afGetShiiresakiGroupMasterDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始

    afGetShiiresakiGroupMasterDataList = False
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM ( "
    Call afCreateSqlShiiresaki(xSql _
                                    ,xParameterList _
                                    ,aplngSelectTenpoCode _
                                    ,apstrKitenDay _
                                    , True)   
    
    xSql = xSql & "   ) AS 仕入先_TMP "
    xSql = xSql & "   LEFT JOIN M_発注用仕入先ｸﾞﾙｰﾌﾟ "
    xSql = xSql & "     ON M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD = 仕入先_TMP.表示用仕入先CD "
    xSql = xSql & "         AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.企業CD = ? "
    xSql = xSql & "         AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.店舗CD = ? "
    xSql = xSql & "         AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)               '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apTenpoCode, 4, 0)                     '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(apGroupCode, 4, 0)                     '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)


        xSql = xSql & " WHERE 1 = 1 "
    If apstrShiiresakiCodeFrom_Insert <> "" Then  '仕入先コードTo検索
        xSql = xSql & "   AND 仕入先_TMP.表示用仕入先CD >= ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCodeFrom_Insert, 8, 0)      '仕入先CD, numeric(8, 0)
    End If
    If apstrShiiresakiCodeTo_Insert <> "" Then  '仕入先コードFrom検索
        xSql = xSql & "   AND 仕入先_TMP.表示用仕入先CD <= ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCodeTo_Insert, 8, 0)        '仕入先CD, numeric(8, 0)
    End If
    If apstrShiiresakiName_Insert <> "" Then '仕入先略称検索
        xSql = xSql & "   AND 仕入先_TMP.仕入先略称 LIKE ? "
        Call xParameterList.AddVarchar("%" & apstrShiiresakiName_Insert & "%", 50)      '仕入先略称, numeric(8, 0)
    End If    
    
    Select Case aplngDisplayTarget_Insert
        Case P_CON_DISPLAY_TARGET_SELECT
            xSql = xSql & "   AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD IS NOT NULL "
        Case P_CON_DISPLAY_TARGET_NOT_SELECT
            xSql = xSql & "   AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD IS NULL "
        Case Else
    End Select

    xSql = xSql & " GROUP BY 仕入先_TMP.仕入先CD "
    xSql = xSql & "   , 仕入先_TMP.仕入先略称 "
    xSql = xSql & "   , 仕入先_TMP.表示用仕入先CD "
    xSql = xSql & "   , 仕入先_TMP.仕入先区分 "
    xSql = xSql & "   , 仕入先_TMP.優先順位 "
    xSql = xSql & "   , 仕入先_TMP.表示順 "
    xSql = xSql & "   , M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD "
    xSql = xSql & " ) 表示用_仕入先 "
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(Shiiresaki_kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()



    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT 表示用_仕入先.仕入先CD "
    xSql = xSql & "   , 表示用_仕入先.仕入先略称 "
    xSql = xSql & "   , 表示用_仕入先.表示用仕入先CD "
    xSql = xSql & "   , 表示用_仕入先.仕入先区分 "
    xSql = xSql & "   , 表示用_仕入先.優先順位 "
    xSql = xSql & "   , 表示用_仕入先.表示順 "
    xSql = xSql & "   , 表示用_仕入先.仕入先ｸﾞﾙｰﾌﾟ用仕入先CD "
    xSql = xSql & " FROM ( "

    Call afCreateSqlShiiresaki(xSql _
                                    ,xParameterList _
                                    ,aplngSelectTenpoCode _
                                    ,apstrKitenDay _    
                                    , True)    
    
    xSql = xSql & "   ) AS 仕入先_TMP "
    xSql = xSql & "   LEFT JOIN M_発注用仕入先ｸﾞﾙｰﾌﾟ "
    xSql = xSql & "     ON M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD = 仕入先_TMP.表示用仕入先CD "
    xSql = xSql & "         AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.企業CD = ? "
    xSql = xSql & "         AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.店舗CD = ? "
    xSql = xSql & "         AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)               '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apTenpoCode, 4, 0)                     '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(apGroupCode, 4, 0)                     '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)

    xSql = xSql & " WHERE 1 = 1 "
    If apstrShiiresakiCodeFrom_Insert <> "" Then  '仕入先コードTo検索
        xSql = xSql & "   AND 仕入先_TMP.表示用仕入先CD >= ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCodeFrom_Insert, 8, 0)      '仕入先CD, numeric(8, 0)
    End If
    If apstrShiiresakiCodeTo_Insert <> "" Then  '仕入先コードFrom検索
        xSql = xSql & "   AND 仕入先_TMP.表示用仕入先CD <= ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCodeTo_Insert, 8, 0)        '仕入先CD, numeric(8, 0)
    End If
    If apstrShiiresakiName_Insert <> "" Then '仕入先略称検索
        xSql = xSql & "   AND 仕入先_TMP.仕入先略称 LIKE ? "
        Call xParameterList.AddVarchar("%" & apstrShiiresakiName_Insert & "%", 50)      '仕入先略称, numeric(8, 0)
    End If    
    
    Select Case aplngDisplayTarget_Insert
        Case P_CON_DISPLAY_TARGET_SELECT
            xSql = xSql & "   AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD IS NOT NULL "
        Case P_CON_DISPLAY_TARGET_NOT_SELECT
            xSql = xSql & "   AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD IS NULL "
        Case Else
    End Select

    xSql = xSql & " GROUP BY 仕入先_TMP.仕入先CD "
    xSql = xSql & "   , 仕入先_TMP.仕入先略称 "
    xSql = xSql & "   , 仕入先_TMP.表示用仕入先CD "
    xSql = xSql & "   , 仕入先_TMP.仕入先区分 "
    xSql = xSql & "   , 仕入先_TMP.優先順位 "
    xSql = xSql & "   , 仕入先_TMP.表示順 "
    xSql = xSql & "   , M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD "
    xSql = xSql & " ) 表示用_仕入先 "

    xSql = xSql & " WHERE 表示用_仕入先.行番号 BETWEEN ? AND ?"
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)     '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)       '行番号, numeric(4, 0)



    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetShiiresakiGroupMasterDataList(Shiiresaki_kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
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
    
    afGetShiiresakiGroupMasterDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
Dim xVisibleBtnPrev     '前ページボタン表示スタイル
Dim xVisibleBtnNext     '次ページボタン表示スタイル
Dim xIdx
        
    ' 総ページ数
    apMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < apMaxPage Then
        xVisibleBtnNext = "visible"
    End If

    Call asCreateHtml_MeisaiSearch_TableHeader_BuckButton
%>

<table id="tblPageButtons">
<tr>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
         onclick="asAllCehckStatus();" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
         onclick="asAllNotCehckStatus();" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_Shiiresaki_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_Shiiresaki_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_Shiiresaki_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To apMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(apMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_Shiiresaki_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_Shiiresaki_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_Shiiresaki_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xIdx

%>
<br />
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
    
</table>

    <% If apMode = P_CON_KENSAKU_MODE_INSERT Then %>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_INSERT) %>" id="imgInsert_ShiiresakiGroup" name="imgInsert_ShiiresakiGroup" class="img_button right" style="margin: 10px 10px 0px 0px;"
                alt="登録" title="登録" />
        </div>
    <% Else %>
        <div style="width: 100%">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" id="imgUpdate_ShiiresakiGroup" name="imgUpdate_ShiiresakiGroup" class="img_button right" style="margin: 10px 10px 0px 0px;"
                alt="更新" title="更新" />
        </div>
    <% End If %>

<input type="hidden" id="hidShiiresakiMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="lngRecordCnt"            value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"          value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"              value="<% cwStr(apMaxPage) %>" />
<input type="hidden" id="hidInsert_KitenDay"      value="<% cwStr(apstrKitenDay) %>" />
<input type="hidden" id="hidSelectShiiresaki"     value="<% cwStr(apSelectCode) %>"/>
<input type="hidden" id="hidAllCode"              value="<% cwStr(apAllCode) %>" />
<input type="hidden" id="strSourceId" />

<% '検索条件 %>
<input type="hidden" id="hidShiiresakiCodeFrom_Insert"  value="<% cwStr(apstrShiiresakiCodeFrom_Insert) %>" />
<input type="hidden" id="hidShiiresakiCodeTo_Insert"    value="<% cwStr(apstrShiiresakiCodeTo_Insert) %>" />
<input type="hidden" id="hidShiiresakiName_Insert"      value="<% cwStr(apstrShiiresakiName_Insert) %>" />
<input type="hidden" id="hidDisplayTarget"              value="<% cwStr(aplngDisplayTarget_Insert) %>" />
<input type="hidden" id="hideSelectTenpoCode_Insert"    value="<% cwStr(apTenpoCode) %>" />

<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_BuckButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>

    <table id="tblInsert_Kensaku_Header" style="width:700px;">
        <tr> 
		    <td class="cell_header cell_center">
                <div class="cell_left" style="float:left;margin-top:5px;"><span style="margin-top:12px;">仕入先検索</span></div>
                <div class="cell_right"style="float:right;"><img src="<%cwStr(G_CON_IMG_BTN_BACK_TO_SEARCHCRITERIA)%>" alt="検索条件に戻る" class="img_button right" onclick="asInsertReset(2);"/></div>                
		    </td>
	    </tr>
    </table>


    <%'レイヤ用メッセージ領域'%>
    <div id="idMessageBlock_Insert" class="nodisp messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
        <div id="spanMessage_Insert" class="forMessage" style="text-align:center;"></div>
    </div>

<%
End Sub  

Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="120px" nowrap>コード</td>
    <td class="cell_header cell_center" width="507px" nowrap>名称</td>
    <td class="cell_header cell_center" width="40px" nowrap>選択</td>
</tr>
<%
End Sub    

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Const IDX_GROUP_CODE = 0
    Const IDX_GROUP_NAME = 1
    Const IDX_GROUP_SHIIRESAKI_CODE = 2
    Dim xCheck
    apAllCode = apAllCode & "|" & apMeisaiDBResult.RecordTbl(IDX_GROUP_CODE, vIdx)
    If InStr(apSelectCode,  "|" & apMeisaiDBResult.RecordTbl(IDX_GROUP_CODE, vIdx)) <> 0 Then
        xCheck = 0
    Else
        xCheck = 1
    End If
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_SHIIRESAKI_CODE, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <label for="blnShiiresakiSelect">
            <input type="checkbox" id="blnShiiresakiSelect_<% cwStr(vIdx) %>" value="1"  class="blnShiiresakiSelect" onclick="asCehckStatusSave('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_CODE, vIdx)) %>', this.checked);" 
                <% cwStr(cfCompareToChecked(CLng(xCheck), 0)) %>/>
        </label>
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Call asCreateHtml_MeisaiSearch_TableHeader_BuckButton

%>

<input type="hidden" id="hidShiiresakiMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
