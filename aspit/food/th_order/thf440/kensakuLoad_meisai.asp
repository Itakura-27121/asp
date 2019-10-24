<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf440/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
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
    aplngFcMode                 = apRequestDataMap.GetStr("idSelect_Common_Mode")
    aplngTenpoKbn               = apRequestDataMap.GetStr("idSelect_Common_TenpoKubun")
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngHyojijun               = apRequestDataMap.GetLng("lngHyojijun", P_CON_HYOJIJUN_TORIKOMI_DATE_DESC)
    aplngHacchuDateShiteiMethod = apRequestDataMap.GetLng("lngHacchuDateShiteiMethod", P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI)
    apdateHacchuDateFrom        = apRequestDataMap.GetStr("dateHacchuDateFrom")
    apstrHacchuDateWeekNameFrom = apRequestDataMap.GetStr("strWeekName_HacchuDateFrom")
    apdateHacchuDateTo          = apRequestDataMap.GetStr("dateHacchuDateTo")
    apstrHacchuDateWeekNameTo   = apRequestDataMap.GetStr("strWeekName_HacchuDateTo")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrServerName             = cfGetServerName()
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrTenpoCdCsv             = apRequestDataMap.GetStr("strTenpoCdCsv")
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
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 明細上部に表示する店舗名称リストを取得
        '--------------------------------------------------------
        If Not afGetTenpoNameList() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    ElseIf aplngDataCount > P_CON_MAX_RESULT_KENSU Then
        aplngResultCode = P_CON_RESULT_CODE_OVER_KENSU
    End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注ﾃﾞｰﾀ連携結果] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT "
    xSql = xSql & " INTO [WH_発注ﾃﾞｰﾀ連携結果] ( "
    xSql = xSql & "   SESSIONID "
    xSql = xSql & "   , [作成日時] "
    xSql = xSql & "   , [サーバー名] "
    xSql = xSql & "   , [処理ID] "
    xSql = xSql & "   , [企業CD] "
    xSql = xSql & "   , [店舗CD] "
    xSql = xSql & "   , [店舗名称] "
    xSql = xSql & "   , [発注日] "
    xSql = xSql & "   , [ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名] "
    xSql = xSql & "   , [処理終了日時] "
    xSql = xSql & "   , [処理ｽﾃｰﾀｽ] "
    xSql = xSql & "   , [ｴﾗｰﾌｧｲﾙ名] "
    xSql = xSql & "   , [対象件数] "
    xSql = xSql & "   , [行番号] "
    xSql = xSql & " ) "
    xSql = xSql & "   SELECT"
    xSql = xSql & "    ? AS [SESSIONID]"
    xSql = xSql & "   ,? AS [作成日時]"
    xSql = xSql & "   ,? AS [ｻｰﾊﾞｰ名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[処理ID] "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[企業CD] "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[店舗CD] "
    xSql = xSql & "   , ISNULL([M_店舗].[店舗名称],'') AS 店舗名称 "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[発注日] "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名] "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[処理終了日時] "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[処理ｽﾃｰﾀｽ] "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[ｴﾗｰﾌｧｲﾙ名] "
    xSql = xSql & "   , [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[対象件数] "
    xSql = xSql & "   , ROW_NUMBER() OVER ( ORDER BY [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[企業CD]"
    If aplngHyojijun = P_CON_HYOJIJUN_TORIKOMI_DATE_DESC Then
        xSql = xSql & "                             ,[L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[処理終了日時] DESC"
    Else
        xSql = xSql & "                             ,[L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[処理終了日時] ASC"
    End If
    xSql = xSql & "                                 ,[L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[店舗CD] ) AS 行番号 "
    xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & "   ON [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "  AND [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[店舗CD] = [M_店舗].[店舗CD] "

    If Not apblnIsTenpo And Left(apstrTenpoCdCsv,1) <> "0" Then
        xSql = xSql & " INNER JOIN ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrTenpoCdCsv, xParameterList)
        xSql = xSql & " ) AS WK_店舗"
        xSql = xSql & "   ON [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[企業CD] = WK_店舗.[企業CD] "
        xSql = xSql & "  AND [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[店舗CD] = WK_店舗.[店舗CD] "
    End If

    xSql = xSql & " WHERE [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)          'ログオン企業CD, numeric(8, 0)

    If apblnIsTenpo Then
        xSql = xSql & " AND [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          'ログオン店舗CD, numeric(8, 0)
    End If

    Select Case aplngHacchuDateShiteiMethod
    Case P_CON_HACCHU_DATE_SHITEI_METHOD_TANJITSU
        xSql = xSql & " AND [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[発注日] = ?"
        Call xParameterList.AddVarchar(apdateHacchuDateFrom, 10)          '発注日, varchar(10)
    Case P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI
        xSql = xSql & " AND [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[発注日] >= ?"
        Call xParameterList.AddVarchar(apdateHacchuDateFrom, 10)          '発注日, varchar(10)
        xSql = xSql & " AND [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_発注_ｿﾌﾒﾘ].[発注日] <= ?"
        Call xParameterList.AddVarchar(apdateHacchuDateTo, 10)            '発注日, varchar(10)
    End Select
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetTenpoNameList()
'************************************************************************
'*  関数名      : Function afGetTenpoNameList
'*  機能概要    : 明細上部に表示する店舗名称リストを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetTenpoNameList = False

    '選択無しが選択されていた場合は「選択無し」と表示するので店舗リストは取得せずに終了
    If Left(apstrTenpoCdCsv,1) = "0" Then
        apstrTenpoName = "選択無し"
        afGetTenpoNameList = True
        Exit Function
    End If
    
    Set xParameterList = New ParameterList    
    'SQL文(店舗名称リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "      [店舗名称] "        '3
    If Not apblnIsTenpo Then
        xSql = xSql & " FROM  ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrTenpoCdCsv, xParameterList)
        xSql = xSql & " ) AS WK_店舗"
    Else
        xSql = xSql & " FROM  M_店舗 "
        xSql = xSql & " WHERE 店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          'ログオン店舗CD, numeric(8, 0)
    End If
    xSql = xSql & " ORDER BY 店舗CD "
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTenpoNameList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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

    '店舗リスト表示文字列 生成
    apstrTenpoName = ""
    If xDBResult.RecordCnt > 0 Then
        For xIdx = 0 To xDBResult.RecordCnt - 1
            If xIdx > 4 Then
                apstrTenpoName = apstrTenpoName & "、他" & (xDBResult.RecordCnt-5) & "件"
                Exit For
            ElseIf xIdx > 0 Then
                apstrTenpoName = apstrTenpoName & "、"
            End If
            apstrTenpoName = apstrTenpoName & xDBResult.RecordTbl(0, xIdx)
        Next
    End If

    Set xParameterList = Nothing
    
    afGetTenpoNameList = True
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WH_発注ﾃﾞｰﾀ連携結果] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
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

    xSql = xSql & " SELECT "
    xSql = xSql & "     [処理ID] "          '0
    xSql = xSql & "   , [企業CD] "          '1
    xSql = xSql & "   , [店舗CD] "          '2
    xSql = xSql & "   , [店舗名称] "        '3
    xSql = xSql & "   , [発注日] "          '4
    xSql = xSql & "   , [ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名] "  '5
    xSql = xSql & "   , [処理終了日時] "    '6
    xSql = xSql & "   , [処理ｽﾃｰﾀｽ] "       '7
    xSql = xSql & "   , [ｴﾗｰﾌｧｲﾙ名] "       '8
    xSql = xSql & "   , [対象件数] "        '9
    xSql = xSql & " FROM [WH_発注ﾃﾞｰﾀ連携結果] WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SESSIONID]  = ?"
    xSql = xSql & "   AND [作成日時]   = ?"
    xSql = xSql & "   AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "   AND [行番号] BETWEEN ? AND ?"
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    xSql = xSql & " ORDER BY [行番号] "
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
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
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divKensakuFrame left" style="margin-bottom : 5px; width : 700px;">
        <table>
        <tr>
            <td width="50px">
                発注日
            </td>
            <td>：</td>
            <td width="690px">
                <%
                Select Case aplngHacchuDateShiteiMethod
                Case P_CON_HACCHU_DATE_SHITEI_METHOD_TANJITSU
                    cwStr(Left(apdateHacchuDateFrom,4) & "年" & CLng(Mid(apdateHacchuDateFrom,6,2)) & "月" & CLng(Right(apdateHacchuDateFrom,2)) & "日" & apstrHacchuDateWeekNameFrom)
                Case P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI
                    cwStr(Left(apdateHacchuDateFrom,4) & "年" & CLng(Mid(apdateHacchuDateFrom,6,2)) & "月" & CLng(Right(apdateHacchuDateFrom,2)) & "日" &  apstrHacchuDateWeekNameFrom _
                     & " ～ " & Left(apdateHacchuDateTo,4) & "年" & CLng(Mid(apdateHacchuDateTo,6,2)) & "月" & CLng(Right(apdateHacchuDateTo,2)) & "日" &  apstrHacchuDateWeekNameTo )
                End Select
                %>
            </td>
        </tr>
        <% If Not apblnIsTenpo Then %>
        <tr>
            <td>
                店舗名
            </td>
            <td>：</td>
            <td>
                <% cwStr(apstrTenpoName) %>
            </td>
        </tr>
        <% End If %>
        </table>
    </div>
</div>
<div id="idFileCheckMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanFileCheckMessage" style="width:900px; text-align:center;"></div>
</div>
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
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons" style="margin-top:10px; margin-bottom:3px;">
<tr>
    <td width="100px">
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
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="240px" nowrap>店舗名</td>
    <td class="cell_header cell_center" width="240px" nowrap>連携ファイル</td>
    <td class="cell_header cell_center" width="70px" nowrap>取込完了日時</td>
    <td class="cell_header cell_center" width="70px" nowrap>処理結果</td>
    <td class="cell_header cell_center" width="70px" nowrap>受信件数</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    Const IDX_SHORI_ID              = 0
    Const IDX_TENPO_NAME            = 3
    Const IDX_RENKEI_FILE           = 5
    Const IDX_TORIKOMI_KANRYO_DATE  = 6
    Const IDX_SHORI_RESULT          = 7
    Const IDX_RECEIVE_KENSU         = 9

    Const X_CON_SHORI_RESULT_SHORI_START = 0
    Const X_CON_SHORI_RESULT_SHORICHU    = 1
    Const X_CON_SHORI_RESULT_SUCCESS     = 100
    Const X_CON_SHORI_RESULT_ERR_DATA    = 101
    Const X_CON_SHORI_RESULT_ERR_FORMAT  = 102
    Const X_CON_SHORI_RESULT_ERR_SHIME   = 103
    Const X_CON_SHORI_RESULT_FAILURE     = 999
%>
<tr>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="fileLink" onclick="asDownloadFile(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHORI_ID, vIdx)) %>,<% cwStr(P_CON_FILE_KUBUN_BKUP) %>)"><% cwStr(apMeisaiDBResult.RecordTbl(IDX_RENKEI_FILE, vIdx)) %></span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_KANRYO_DATE, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% Select Case CLng(apMeisaiDBResult.RecordTbl(IDX_SHORI_RESULT, vIdx)) %>
        <% Case X_CON_SHORI_RESULT_SHORI_START %>
            処理開始
        <% Case X_CON_SHORI_RESULT_SHORICHU %>
            処理中
        <% Case X_CON_SHORI_RESULT_SUCCESS %>
            正常終了
        <% Case X_CON_SHORI_RESULT_ERR_DATA %>
            <span class="ErrfileLink" onclick="asDownloadFile(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHORI_ID, vIdx))%>,<% cwStr(P_CON_FILE_KUBUN_ERR) %>)">マスタ不備</span>
        <% Case X_CON_SHORI_RESULT_ERR_FORMAT %>
            <span class="ErrfileLink" onclick="asDownloadFile(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHORI_ID, vIdx))%>,<% cwStr(P_CON_FILE_KUBUN_ERR) %>)">ﾌｫｰﾏｯﾄｴﾗｰ</span>
        <% Case X_CON_SHORI_RESULT_ERR_SHIME %>
            <span class="ErrfileLink" onclick="asDownloadFile(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHORI_ID, vIdx))%>,<% cwStr(P_CON_FILE_KUBUN_ERR) %>)">締時間に間に合わなかった</span>
        <% Case X_CON_SHORI_RESULT_FAILURE %>
            <span class="ErrfileLink" onclick="asDownloadFile(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SHORI_ID, vIdx)) %>,<% cwStr(P_CON_FILE_KUBUN_ERR) %>)">異常終了</span>
        <% End Select %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_RECEIVE_KENSU, vIdx)) %>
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
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
