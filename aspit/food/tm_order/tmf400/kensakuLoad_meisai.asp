<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf400/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    Call csCollectOperationLog("検索実行")

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                       = apRequestDataMap.GetStr("strLogName")
    apintDisplayCount                  = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrSourceId                      = apRequestDataMap.GetStr("strSourceId")
    apstrWorkCreateDate                = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintCurrentPage                   = apRequestDataMap.GetInt("intCurrentPage", 1)
    apblnCenterFeeKigyo                = apRequestDataMap.GetBool("hidblnCenterFeeKigyo")
    If apstrSourceId = "" Then
        apstrShiiresakiCodeFrom            = apRequestDataMap.GetStr("strShiiresakiCodeFrom")
        apstrShiiresakiCodeTo              = apRequestDataMap.GetStr("strShiiresakiCodeTo")
        apintShiiresakiCodeMethod          = apRequestDataMap.GetInt("intShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apstrJishaShiiresakiCodeFrom       = apRequestDataMap.GetStr("strJishaShiiresakiCodeFrom")
        apstrJishaShiiresakiCodeTo         = apRequestDataMap.GetStr("strJishaShiiresakiCodeTo")
        apintJishaShiiresakiCodeMethod     = apRequestDataMap.GetInt("intJishaShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apstrShiiresakiName                = apRequestDataMap.GetStr("strShiiresakiName")
        apintShiiresakiNameMethod          = apRequestDataMap.GetInt("intShiiresakiNameShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
        apintSettingMethod                 = apRequestDataMap.GetInt("intSettingShiteiMethod", P_CON_SETTING_ALLSETTING)
        apintHyojijunMethod                = apRequestDataMap.GetInt("intHyojijunShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apblnPrecedence                    = apRequestDataMap.GetBool("blnPrecedence")
    Else
        apstrShiiresakiCodeFrom            = apRequestDataMap.GetStr("hidShiiresakiCodeFrom")
        apstrShiiresakiCodeTo              = apRequestDataMap.GetStr("hidShiiresakiCodeTo")
        apintShiiresakiCodeMethod          = apRequestDataMap.GetInt("hidShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apstrJishaShiiresakiCodeFrom       = apRequestDataMap.GetStr("hidJishaShiiresakiCodeFrom")
        apstrJishaShiiresakiCodeTo         = apRequestDataMap.GetStr("hidJishaShiiresakiCodeTo")
        apintJishaShiiresakiCodeMethod     = apRequestDataMap.GetInt("hidJishaShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apstrShiiresakiName                = apRequestDataMap.GetStr("hidShiiresakiName")
        apintShiiresakiNameMethod          = apRequestDataMap.GetInt("hidShiiresakiNameShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
        apintSettingMethod                 = apRequestDataMap.GetInt("hidSettingShiteiMethod", P_CON_SETTING_ALLSETTING)
        apintHyojijunMethod                = apRequestDataMap.GetInt("hidHyojijunShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
        apblnPrecedence                    = apRequestDataMap.GetBool("hidblnPrecedence")
    End If
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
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
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'************************************************************************

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    Dim xResultCode
    
    afGetWorkDataList = False
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業選択] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_仕入先].[仕入先CD] = [M_企業選択].[仕入先CD] "
    xSql = xSql & " LEFT JOIN [M_企業仕入先] "
    xSql = xSql & "   ON [M_企業選択].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "  AND [M_企業選択].[企業CD]   = [M_企業仕入先].[企業CD] "
    If apblnCenterFeeKigyo Then
        'ｾﾝﾀｰﾌｨｰであれば、テーブルチェックのためにM_ｾﾝﾀｰﾌｨｰをJOINする
        xSql = xSql & " LEFT JOIN [M_ｾﾝﾀｰﾌｨｰ] "
        xSql = xSql & "   ON [M_企業選択].[仕入先CD] = [M_ｾﾝﾀｰﾌｨｰ].[仕入先CD] "
        xSql = xSql & "  AND [M_企業選択].[企業CD]   = [M_ｾﾝﾀｰﾌｨｰ].[企業CD] "
    End If
    xSql = xSql & " WHERE [M_企業選択].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD, numeric(8,0)
    '----- 仕入先コード(検索条件) -----
    xSql = xSql & afGetSqlWhereShiiresakiCodeShiteiMethod(xParameterList)
    '----- 自社仕入先コード(検索条件) -----
    xSql = xSql & afGetSqlWhereJishaShiiresakiCodeShiteiMethod(xParameterList)
    '----- 仕入先名称(検索条件) -----
    xSql = xSql & afGetSqlWhereShiiresakiNameShiteiMethod(xParameterList)
    '----- 設定有無(検索条件) -----
    xSql = xSql & afGetSqlWhereSettingMethod()
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   [仕入先CD]"                '0
    xSql = xSql & " , [仕入先名称]"              '1
    xSql = xSql & " , [仕入先略称]"              '2
    xSql = xSql & " , [自社仕入先CD]"            '3
    xSql = xSql & " , [企業仕入先設定ﾌﾗｸﾞ] "     '4
    xSql = xSql & " , [行番号] "
    xSql = xSql & " FROM ( "
    xSql = xSql & " SELECT"
    xSql = xSql & " [M_仕入先].[仕入先CD]"
    xSql = xSql & ",[M_仕入先].[仕入先名称]"
    xSql = xSql & ",ISNULL([M_企業仕入先].[仕入先略称],[M_仕入先].[仕入先略称]) AS [仕入先略称] "
    xSql = xSql & ",ISNULL([M_企業仕入先].[自社仕入先CD],'') AS [自社仕入先CD] "
    xSql = xSql & ",( CASE WHEN [M_企業仕入先].企業CD IS NOT NULL "
    xSql = xSql & "        THEN 1"
    xSql = xSql & "        ELSE 0 END ) AS 企業仕入先設定ﾌﾗｸﾞ"
    xSql = xSql & ",ROW_NUMBER() OVER ( ORDER BY "
    If apblnPrecedence Then
        xSql = xSql & " ( CASE WHEN [M_企業仕入先].企業CD IS NOT NULL "
        xSql = xSql & "        THEN 1"
        xSql = xSql & "        ELSE 0 END ) DESC "
        xSql = xSql & ","
    End If
    Select Case apintHyojijunMethod
    Case P_CON_HYOJIJUN_SHIIRESAKI
        xSql = xSql & "  [M_仕入先].[仕入先CD] "
        xSql = xSql & " ,[M_企業仕入先].[自社仕入先CD] "
    Case P_CON_HYOJIJUN_JISHA_SHIIRESAKI
        xSql = xSql & "  [M_企業仕入先].[自社仕入先CD] "
        xSql = xSql & " ,[M_仕入先].[仕入先CD] "
    End Select
    xSql = xSql & " ) AS 行番号 "
    xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業選択] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_仕入先].[仕入先CD] = [M_企業選択].[仕入先CD] "

    xSql = xSql & " LEFT JOIN [M_企業仕入先] "
    xSql = xSql & "   ON [M_企業選択].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "  AND [M_企業選択].[企業CD]   = [M_企業仕入先].[企業CD] "
    xSql = xSql & " WHERE [M_企業選択].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD, numeric(8, 0)
    '----- 仕入先コード(検索条件) -----
    xSql = xSql & afGetSqlWhereShiiresakiCodeShiteiMethod(xParameterList)
    '----- 自社仕入先コード(検索条件) -----
    xSql = xSql & afGetSqlWhereJishaShiiresakiCodeShiteiMethod(xParameterList)
    '----- 仕入先名称(検索条件) -----
    xSql = xSql & afGetSqlWhereShiiresakiNameShiteiMethod(xParameterList)
    '----- 設定有無(検索条件) -----
    xSql = xSql & afGetSqlWhereSettingMethod()

    xSql = xSql & " ) AS WK_仕入先一覧 "

    xSql = xSql & " WHERE [行番号] BETWEEN ? AND ?"
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)     '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)       '行番号, numeric(4, 0)

    xSql = xSql & " ORDER BY 行番号 "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Function afGetSqlWhereShiiresakiCodeShiteiMethod(ByRef vParameterList)
'************************************************************************
'*  関数名      : Sub afGetSqlWhereShiiresakiCodeShiteiMethod()
'*  機能概要    : SQL抽出条件(仕入先コードの検索条件絞り込み部分)のWHERE句を返す
'*  引数        : 無し
'*  戻り値      : SQL文
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
    Dim xSql
    xSql = ""
    '----- 仕入先コード(検索条件) -----
    Select Case apintShiiresakiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrShiiresakiCodeFrom <> "" Then
            xSql = xSql & " AND [M_仕入先].[仕入先CD] = ?"
            Call vParameterList.AddNumeric(apstrShiiresakiCodeFrom, 8, 0)    '仕入先CD, numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrShiiresakiCodeFrom <> "" Then
            xSql = xSql & " AND [M_仕入先].[仕入先CD] >= ?"
            Call vParameterList.AddNumeric(apstrShiiresakiCodeFrom, 8, 0)    '仕入先CD, numeric(8, 0)
        End If
        If apstrShiiresakiCodeTo <> "" Then
            xSql = xSql & " AND [M_仕入先].[仕入先CD] <= ?"
            Call vParameterList.AddNumeric(apstrShiiresakiCodeTo, 8, 0)      '仕入先CD, numeric(8, 0)
        End If
    End Select

    afGetSqlWhereShiiresakiCodeShiteiMethod = xSql
End Function


Function afGetSqlWhereJishaShiiresakiCodeShiteiMethod(ByRef vParameterList)
'************************************************************************
'*  関数名      : Sub afGetSqlWhereJishaShiiresakiCodeShiteiMethod()
'*  機能概要    : SQL抽出条件(自社仕入先コードの検索条件絞り込み部分)のWHERE句を返す
'*  引数        : 無し
'*  戻り値      : SQL文
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
    Dim xSql
    xSql = ""
    '----- 仕入先コード(検索条件) -----
    Select Case apintJishaShiiresakiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrJishaShiiresakiCodeFrom <> "" Then
            xSql = xSql & " AND ISNULL([M_企業仕入先].[自社仕入先CD],'') = ?"
            Call vParameterList.AddVarchar(apstrJishaShiiresakiCodeFrom, 8)    '自社仕入先CD, varchar(8)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrJishaShiiresakiCodeFrom <> "" Then
            xSql = xSql & " AND ISNULL([M_企業仕入先].[自社仕入先CD],'') >= ?"
            Call vParameterList.AddVarchar(apstrJishaShiiresakiCodeFrom, 8)    '自社仕入先CD, varchar(8)
        End If
        If apstrJishaShiiresakiCodeTo <> "" Then
            xSql = xSql & " AND ISNULL([M_企業仕入先].[自社仕入先CD],'') <= ?"
            Call vParameterList.AddVarchar(apstrJishaShiiresakiCodeTo, 8)      '自社仕入先CD, varchar(8)
        End If
    End Select

    afGetSqlWhereJishaShiiresakiCodeShiteiMethod = xSql
End Function



Function afGetSqlWhereShiiresakiNameShiteiMethod(ByRef vParameterList)
'************************************************************************
'*  関数名      : Sub afGetSqlWhereShiiresakiNameShiteiMethod()
'*  機能概要    : SQL抽出条件(仕入先名称の検索条件絞り込み部分)のWHERE句を返す
'*  引数        : 無し
'*  戻り値      : SQL文
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
    Dim xSql
    xSql = ""
    '----- 仕入先名称(検索条件) -----
    Select Case apintShiiresakiNameMethod
    Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
        If apstrShiiresakiName <> "" Then
            xSql = xSql & " AND ( [M_仕入先].[仕入先名称] LIKE ? OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? OR [M_仕入先].[仕入先略称] LIKE ? ) "
            Call vParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)      '仕入先名称, varchar(50)
            Call vParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)      
            Call vParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)      
        End If
    Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
        If apstrShiiresakiName <> "" Then
            xSql = xSql & " AND ( [M_仕入先].[仕入先名称] = ? OR [M_仕入先].[仕入先ｶﾅ名称] = ? OR [M_仕入先].[仕入先略称] = ? ) "
            Call vParameterList.AddVarchar(apstrShiiresakiName, 50)                  '仕入先名称, varchar(50)
            Call vParameterList.AddVarchar(apstrShiiresakiName, 50)                  
            Call vParameterList.AddVarchar(apstrShiiresakiName, 50)                  
        End If
    Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
        If apstrShiiresakiName <> "" Then
            xSql = xSql & " AND ( [M_仕入先].[仕入先名称] LIKE ? OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? OR [M_仕入先].[仕入先略称] LIKE ? ) "
            Call vParameterList.AddVarchar(apstrShiiresakiName & "%", 51)            '仕入先名称, varchar(50)
            Call vParameterList.AddVarchar(apstrShiiresakiName & "%", 51)
            Call vParameterList.AddVarchar(apstrShiiresakiName & "%", 51)
        End If
    Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
        If apstrShiiresakiName <> "" Then
            xSql = xSql & " AND ( [M_仕入先].[仕入先名称] LIKE ? OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? OR [M_仕入先].[仕入先略称] LIKE ? ) "
            Call vParameterList.AddVarchar("%" & apstrShiiresakiName, 51)            '仕入先名称, varchar(50)
            Call vParameterList.AddVarchar("%" & apstrShiiresakiName, 51)
            Call vParameterList.AddVarchar("%" & apstrShiiresakiName, 51)
        End If
    End Select

    afGetSqlWhereShiiresakiNameShiteiMethod = xSql
End Function


Function afGetSqlWhereSettingMethod()
'************************************************************************
'*  関数名      : Sub afGetSqlWhereSettingMethod()
'*  機能概要    : SQL抽出条件(設定有無の検索条件絞り込み部分)のWHERE句を返す
'*  引数        : 無し
'*  戻り値      : SQL文
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
    Dim xSql
    xSql = ""
    '----- 設定有無(検索条件) -----
    Select Case apintSettingMethod
    Case P_CON_SETTING_EXISTS
        xSql = xSql & " AND [M_企業仕入先].[企業CD] IS NOT NULL "
    Case P_CON_SETTING_NONE
        xSql = xSql & " AND [M_企業仕入先].[企業CD] IS NULL "
    End Select

    afGetSqlWhereSettingMethod = xSql
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div id="divResult_MeisaiSearch" style="margin-top:10px;">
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
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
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
%>
<table id="tblPageButtons">
<tr>
    <td width="180px">

    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="intCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If aplngRecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, apintCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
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
        <select id="intMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<div class="divMeisaiMain">
    <table class="tbl_radius tbl_shadow tbl_border">
    <%
    Call asCreateHtml_MeisaiSearch_TableHeader()
    If aplngRecordCnt > 0 Then
        For xIdx = 0 To aplngRecordCnt - 1
            Call asCreateHtml_MeisaiSearch_TableField(xIdx)
        Next
    End If
    %>
    </table>
</div>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />

<% '検索条件を保存(ワークテーブルを使わないため)' %>
<input type="hidden" id="hidDisplayCount"                    value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="hidShiiresakiCodeFrom"              value="<% cwStr(apstrShiiresakiCodeFrom) %>" />
<input type="hidden" id="hidShiiresakiCodeTo"                value="<% cwStr(apstrShiiresakiCodeTo) %>" />
<input type="hidden" id="hidShiiresakiCodeShiteiMethod"      value="<% cwStr(apintShiiresakiCodeMethod) %>" />
<input type="hidden" id="hidJishaShiiresakiCodeFrom"         value="<% cwStr(apstrJishaShiiresakiCodeFrom) %>" />
<input type="hidden" id="hidJishaShiiresakiCodeTo"           value="<% cwStr(apstrJishaShiiresakiCodeTo) %>" />
<input type="hidden" id="hidJishaShiiresakiCodeShiteiMethod" value="<% cwStr(apintJishaShiiresakiCodeMethod) %>" />
<input type="hidden" id="hidShiiresakiName"                  value="<% cwStr(apstrShiiresakiName) %>" />
<input type="hidden" id="hidShiiresakiNameShiteiMethod"      value="<% cwStr(apintShiiresakiNameMethod) %>" />
<input type="hidden" id="hidSettingShiteiMethod"             value="<% cwStr(apintSettingMethod) %>" />
<input type="hidden" id="hidHyojijunShiteiMethod"            value="<% cwStr(apintHyojijunMethod) %>" />
<input type="hidden" id="hidblnPrecedence"                   value="<% cwStr(cfIIf(apblnPrecedence,1,0)) %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="100px" nowrap>仕入先コード</td>
    <td class="cell_header cell_center" width="220px" nowrap>仕入先名称(正式名称)</td>
    <td class="cell_header cell_center" width="220px" nowrap>仕入先略称</td>
    <td class="cell_header cell_center" width="120px" nowrap>自社仕入先コード</td>
    <td class="cell_header cell_center" width="40px" nowrap>設定</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'************************************************************************
    Const IDX_SHIIRESAKI_CODE             = 0
    Const IDX_SHIIRESAKI_NAME             = 1
    Const IDX_SHIIRESAKI_RYAKU_NAME       = 2
    Const IDX_JISHA_SHIIRESAKI_CODE       = 3
    Const IDX_KIGYO_SHIIRESAKI_SETTEI_FLG = 4
    Dim xstrSettei
    Dim xintSetteiFlg
    If CDbl(aparrRecordTbl(IDX_KIGYO_SHIIRESAKI_SETTEI_FLG, vIdx)) = 1 Then
        xstrSettei = "済"
        xintSetteiFlg = 1
    Else
        xstrSettei = ""
        xintSetteiFlg = 0
    End If
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <a href="javascript:asOpenPopupSettingLayer('<% cwStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx)) %>','<% cwStr(xintSetteiFlg) %>');"><% cwStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx)) %></a>
        <input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(aparrRecordTbl(IDX_SHIIRESAKI_RYAKU_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(aparrRecordTbl(IDX_JISHA_SHIIRESAKI_CODE, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(xstrSettei) %>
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
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
