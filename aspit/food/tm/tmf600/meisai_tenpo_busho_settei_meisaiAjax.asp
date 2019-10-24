<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisai_tenpo_busho_settei_meisaiAjax.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*              : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    '検索条件　設定状況
    Const P_CON_SETTEI_JOKYO_ALL        = 1     '全て
    Const P_CON_SETTEI_JOKYO_ZUMI       = 2     '設定済み
    Const P_CON_SETTEI_JOKYO_MISETTEI   = 3     '未設定
    '検索条件　表示順
    Const P_CON_HYOJIJUN_BUSHO_CODE        = 1     '部署コード順
    Const P_CON_HYOJIJUN_SETTEI_HYOJI      = 2     '設定表示順

    Dim apRequestDataMap
    Dim apstrLogName
    Dim aplngTenpoIndex                 '店舗ｲﾝﾃﾞｯｸｽ
    Dim apstrTenpoName                  '店舗名称(明細上部ラベル表示で使用)
    Dim aplngTenpoCode                  '店舗CD
    '-------検索条件用---------
    Dim apstrBushoCode                  '部署CD(カンマ区切り)
    Dim apstrBushoCodeFrom              '部署CD(FROM)
    Dim apstrBushoCodeTo                '部署CD(TO)
    Dim apintBushoCodeMethod            '部署CD検索指定
    Dim apstrBushoName                  '部署名
    Dim aplngSetteiJokyo                '設定状況
    Dim aplngHyojijun                   '表示順
    Dim apintDisplayCount               '表示件数

    Dim apstrWorkCreateDate             '作成日時
    Dim apintCurrentPage                '現在ページ
    Dim apstrSourceId

    Dim aplngDataCount                  'ﾃﾞｰﾀ件数
    Dim aplngRecordCnt                  '表示データ件数
    Dim aparrRecordTbl()                '表示データ配列

    Dim apstrServerName         'ｻｰﾊﾞｰ名
    Dim aplngLogonKigyoCd       'ﾛｸﾞｵﾝ企業CD
    Dim apintLogonTenpoCd       'ﾛｸﾞｵﾝ店舗CD
    Dim apstrLogonUserId        'ﾛｸﾞｵﾝﾕｰｻﾞID
    apstrServerName     = cfGetServerName()
    aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    apintLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)
    apstrLogonUserId    = Trim(Session("LogonId"))

    '【表示件数リスト】
    Dim aparrMaxCount(4)
    aparrMaxCount(0) = 5
    aparrMaxCount(1) = 10
    aparrMaxCount(2) = 15
    aparrMaxCount(3) = 20
    aparrMaxCount(4) = 25

    Dim apintResultCode
    Dim apblnConst_DebugMode
    apblnConst_DebugMode = False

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
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngTenpoIndex             = apRequestDataMap.GetLng("lngTenpoCode",0)
    aplngTenpoCode              = apRequestDataMap.GetLng("lngTenpoCode",0)
    apstrTenpoName              = apRequestDataMap.GetStr("strTenpoName")
    apstrBushoCode              = apRequestDataMap.GetStr("strBushoCode")
    apstrBushoCodeFrom          = apRequestDataMap.GetStr("strBushoCodeFrom")
    apstrBushoCodeTo            = apRequestDataMap.GetStr("strBushoCodeTo")
    apintBushoCodeMethod        = apRequestDataMap.GetInt("intBushoCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrBushoName              = apRequestDataMap.GetStr("strBushoName")
    aplngSetteiJokyo            = apRequestDataMap.GetLng("rdoSetteiJokyo", P_CON_SETTEI_JOKYO_ALL)
    aplngHyojijun               = apRequestDataMap.GetLng("rdoHyojijun", P_CON_HYOJIJUN_BUSHO_CODE)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", 15)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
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
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************

    '店舗インデックスより、店舗コードを取得する
    aplngTenpoCode = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, "", aplngLogonKigyoCd, aplngTenpoIndex, apblnConst_DebugMode)
    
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
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 画面指定に応じてワークテーブルの行番号を更新
    '--------------------------------------------------------
    Select Case apstrSourceId
    Case "","imgSelectPart_MeisaiSearch","imgSelectPartFalse_MeisaiSearch","imgSelectPartAll_MeisaiSearch"
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If
    End Select
    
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


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_店舗部署設定] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時 , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名  , varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_店舗部署設定] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[部署名称]"
    xSql = xSql & ",[選択]"
    xSql = xSql & ",[部署表示順]"
    xSql = xSql & ",[従業員マスタ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [ｻｰﾊﾞｰ名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時 , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名  , varchar(20)
    xSql = xSql & ",[M_部署].[企業CD]"
    xSql = xSql & ", ? AS [店舗CD]"
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)     '店舗CD, numeric(4, 0)
    xSql = xSql & ",[M_部署].[部署CD]"
    xSql = xSql & ",[M_部署].[部署名称]"
    xSql = xSql & ",(CASE WHEN 店舗部署設定集約.部署CD IS NULL AND 従業員部署.部署CD IS NULL THEN 0 ELSE 1 END) AS [選択]"
    xSql = xSql & ",ISNULL(店舗部署設定集約.部署表示順, 9999) AS 部署表示順 "
    xSql = xSql & ",(CASE WHEN 従業員部署.部署CD IS NULL THEN '' ELSE '有' END) AS [従業員マスタ]"
    xSql = xSql & " FROM [M_部署] WITH(NOLOCK)"
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_店舗部署設定.企業CD "
    xSql = xSql & "     ,M_店舗部署設定.部署CD "
    xSql = xSql & "     ,MIN(M_店舗部署設定.部署表示順) AS 部署表示順 "
    xSql = xSql & "    FROM M_店舗部署設定 "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗部署設定.企業CD = ? "
    xSql = xSql & "      AND M_店舗部署設定.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "      M_店舗部署設定.企業CD "
    xSql = xSql & "     ,M_店舗部署設定.部署CD "
    xSql = xSql & "  ) AS 店舗部署設定集約 "
    xSql = xSql & "    ON M_部署.企業CD = 店舗部署設定集約.企業CD "
    xSql = xSql & "   AND M_部署.部署CD = 店舗部署設定集約.部署CD "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,部署CD "
    xSql = xSql & "    FROM ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          M_社員.企業CD "
    xSql = xSql & "         ,M_社員.部署CD AS 部署CD "
    xSql = xSql & "        FROM M_社員 "
    xSql = xSql & "        WHERE "
    xSql = xSql & "             M_社員.企業CD = ? "
    xSql = xSql & "         AND M_社員.店舗CD = ? "
    xSql = xSql & "         AND M_社員.退社年月日 >= ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate,10), 10)   '作成日時 , varchar(10)
    xSql = xSql & "        UNION "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          M_社員.企業CD "
    xSql = xSql & "          , M_社員.新部署CD AS 部署CD "
    xSql = xSql & "        FROM M_社員 "
    xSql = xSql & "        WHERE "
    xSql = xSql & "             M_社員.企業CD = ? "
    xSql = xSql & "         AND M_社員.新店舗CD = ? "
    xSql = xSql & "         AND M_社員.退社年月日 >= ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(Left(apstrWorkCreateDate,10), 10)   '作成日時 , varchar(10)
    xSql = xSql & "      ) AS WK_新旧店舗部署 "
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,部署CD "
    xSql = xSql & "  ) 従業員部署 "
    xSql = xSql & "    ON M_部署.企業CD = 従業員部署.企業CD "
    xSql = xSql & "   AND M_部署.部署CD = 従業員部署.部署CD "

    xSql = xSql & " WHERE [M_部署].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8, 0)

    '----------検索条件　部署CD----------
    Select Case apintBushoCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrBushoCodeFrom <> "" Then
            xSql = xSql & " AND [M_部署].[部署CD] = ?"
            Call xParameterList.AddNumeric(apstrBushoCodeFrom, 8, 0)    '部署CD, numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrBushoCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, [M_部署].[部署CD]) LIKE ?"
            Call xParameterList.AddVarchar(apstrBushoCodeFrom & "%", 9) '部署CD, numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrBushoCodeFrom <> "" Then
            xSql = xSql & " AND [M_部署].[部署CD] >= ?"
            Call xParameterList.AddNumeric(apstrBushoCodeFrom, 8, 0)    '部署CD, numeric(8, 0)
        End If
        If apstrBushoCodeTo <> "" Then
            xSql = xSql & " AND [M_部署].[部署CD] <= ?"
            Call xParameterList.AddNumeric(apstrBushoCodeTo, 8, 0)      '部署CD, numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrBushoCode <> "" Then
            xArray = Split(apstrBushoCode, vbLf)
            xSql = xSql & " AND [M_部署].[部署CD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)        '部署CD, numeric(8, 0)
            Next
            xSql = xSql & ")"
        End If
    End Select
    
    '----------検索条件　部署名称----------
    If apstrBushoName <> "" Then
        xSql = xSql & " AND [M_部署].[部署名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrBushoName & "%", 32)  '部署名称, varchar(30)
    End If

    '----------検索条件　設定状況----------
    Select Case aplngSetteiJokyo
    Case P_CON_SETTEI_JOKYO_ZUMI
        xSql = xSql & " AND 店舗部署設定集約.部署CD IS NOT NULL "
    Case P_CON_SETTEI_JOKYO_MISETTEI
        xSql = xSql & " AND 店舗部署設定集約.部署CD IS NULL "
    Case P_CON_SETTEI_JOKYO_ALL
    End Select
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
       apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(meisai_tenpo_busho_settei_meisaiAjax.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************

    Dim xlngBushoHyojijun
    Dim xintSentakuFlg
    Dim xlngBushoCode
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateWork_Input_Sub = False
    
    xintSentakuFlg          = apRequestDataMap.GetInt("blnSentakuFlg_" & vIdx, 0)
    xlngBushoHyojijun       = apRequestDataMap.GetLng("strBushoHyojijun_" & vIdx, 9999)
    xlngBushoCode           = apRequestDataMap.GetLng("lngBushoCode_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_店舗部署設定] SET"
    xSql = xSql & " [選択] = ? "
    Call xParameterList.AddNumeric(xintSentakuFlg, 1, 0)        '選択      , numeric(1, 0)
    xSql = xSql & ",[部署表示順] = ? "
    Call xParameterList.AddNumeric(xlngBushoHyojijun, 4, 0)     '部署表示順, numeric(4, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & " AND [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND [店舗CD] = ? " 
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)        '店舗CD, numeric(4, 0)
    xSql = xSql & " AND [部署CD] = ? " 
    Call xParameterList.AddNumeric(xlngBushoCode, 4, 0)         '部署CD, numeric(4, 0)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afUpdateWork_Input_Sub = True
    
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_店舗部署設定] SET"
    xSql = xSql & " [行番号] = 0"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    xParameterList.Clear()
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_店舗部署設定] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WM_店舗部署設定].[SESSIONID]"
    xSql = xSql & ",[WM_店舗部署設定].[作成日時]"
    xSql = xSql & ",[WM_店舗部署設定].[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[WM_店舗部署設定].[企業CD]"
    xSql = xSql & ",[WM_店舗部署設定].[店舗CD]"
    xSql = xSql & ",[WM_店舗部署設定].[部署CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " [WM_店舗部署設定].[企業CD]"
    xSql = xSql & ",[WM_店舗部署設定].[店舗CD]"
    '----------検索条件　表示順----------
    Select Case aplngHyojijun
    Case P_CON_HYOJIJUN_SETTEI_HYOJI
        xSql = xSql & ",[WM_店舗部署設定].[部署表示順]"
    End Select 
    xSql = xSql & ",[WM_店舗部署設定].[部署CD]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WM_店舗部署設定]"
    xSql = xSql & " WHERE [WM_店舗部署設定].[SESSIONID] = ? "
    xSql = xSql & " AND [WM_店舗部署設定].[作成日時] = ? "
    xSql = xSql & " AND [WM_店舗部署設定].[ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    Select Case apstrSourceId
    Case "imgSelectPart_MeisaiSearch"
        xSql = xSql & " AND [WM_店舗部署設定].[選択] = 1 "
    Case "imgSelectPartFalse_MeisaiSearch"
        xSql = xSql & " AND [WM_店舗部署設定].[選択] = 0 "
    End Select
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_店舗部署設定].[SESSIONID] "
    xSql = xSql & "   AND TMP.[作成日時]  = [WM_店舗部署設定].[作成日時] " 
    xSql = xSql & "   AND TMP.[ｻｰﾊﾞｰ名]   = [WM_店舗部署設定].[ｻｰﾊﾞｰ名] "
    xSql = xSql & "   AND TMP.[企業CD]    = [WM_店舗部署設定].[企業CD] "
    xSql = xSql & "   AND TMP.[店舗CD]    = [WM_店舗部署設定].[店舗CD] " 
    xSql = xSql & "   AND TMP.[部署CD]    = [WM_店舗部署設定].[部署CD] "

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afUpdateWork_RowNumber = True
    
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGetWorkDataList = False
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WM_店舗部署設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ? "
    xSql = xSql & "   AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[部署名称]"
    xSql = xSql & ",[選択]"
    xSql = xSql & ",[部署表示順]"
    xSql = xSql & ",[従業員マスタ]"
    xSql = xSql & " FROM [WM_店舗部署設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ? "
    xSql = xSql & "   AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_SUCCESS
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
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix" style="margin : 10px,0px,10px,0px;">
    <div class="divKensakuJyoken left" >
        <table>
        <tr>
            <td width="80px">
                店舗名
            </td>
            <td>：</td>
            <td width="280px">
                <% cwStr(apstrTenpoName) %>
            </td>
            <td width="80px">
                設定状況
            </td>
            <td>：</td>
            <td width="150px">
                <%
                    Select Case aplngSetteiJokyo
                    Case P_CON_SETTEI_JOKYO_ZUMI
                        cwStr("設定済み")
                    Case P_CON_SETTEI_JOKYO_MISETTEI
                        cwStr("未設定")
                    Case P_CON_SETTEI_JOKYO_ALL
                        cwStr("全て")
                    End Select
                %>
            </td>
        </tr>
        </table>
    </div>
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
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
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
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
         onclick="asAllCheckedControl(true);" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
         onclick="asAllCheckedControl(false);" />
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
    <%' 選択分ボタン押下時、または検索で設定済みの検索であった場合は初期表示で「未選択ボタン」を表示、それ以外は「選択ボタン」を表示 '%>
    <% If apstrSourceId = "imgSelectPart_MeisaiSearch" OR ( apstrSourceId = "" AND aplngSetteiJokyo = P_CON_SETTEI_JOKYO_ZUMI ) Then %>
        <td width="80px">
            <img src="<% cwStr(G_CON_IMG_BTN_SELECTPART_FALSE) %>" id="imgSelectPartFalse_MeisaiSearch" class="img_button" alt="未選択分" title="未選択分"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
    <% Else %>
        <td width="80px">
            <img src="<% cwStr(G_CON_IMG_BTN_SELECTPART) %>" id="imgSelectPart_MeisaiSearch" class="img_button" alt="選択分" title="選択分"
             onclick="asReDisplay_MeisaiSearch(this);" />
        </td>
    <% End If %>
    <td width="80px">
        <img src="<% cwStr(G_CON_IMG_BTN_SELECTPART_ALL) %>" id="imgSelectPartAll_MeisaiSearch" class="img_button" alt="全件" title="全件"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
</table>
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
<table style="margin-top:5px;">
    <tr>
        <td>
            <span style="color:red; line-height:16px;">
                ※「従業員マスタ：有」 の部署は、従業員に紐づいているためチェックを外すことはできません。　（退職者除く）<br />
                <span style="margin-left:14px;"></span>チェックを外したい場合、従業員マスタ画面にて該当従業員の部署を変更してください。<br />
                ※使用済みの部署チェックを外すと、その店舗‐部署に応援入力した勤怠締め前のデータがエラー扱いとなってしまいますのでご注意ください。　<br />
                <span style="margin-left:14px;"></span>勤怠締めの運用をされている場合、チェックを外す前に勤怠締め済みか否かご確認ください。<br />
            </span>
        </td>
    </tr>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="lngTenpoCode"          value="<% cwStr(aplngTenpoCode) %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="70px" nowrap>部署コード</td>
    <td class="cell_header cell_center" width="220px" nowrap>部署名</td>
    <td class="cell_header cell_center" width="40px" nowrap>選択</td>
    <td class="cell_header cell_center" width="50px" nowrap>表示順</td>
    <td class="cell_header cell_center" width="90px" nowrap>従業員マスタ</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Const IDX_TENPO_CODE                = 1
    Const IDX_BUSHO_CODE                = 2
    Const IDX_BUSHO_NAME                = 3
    Const IDX_SENTAKU_FLG               = 4
    Const IDX_BUSHO_HYOJIJUN            = 5
    Const IDX_JUGYOIN_MASTER            = 6
    Dim xHyojijun               '表示順のテキストボックスの値
    Dim xDisabledSentakuFlg     '選択フラグの活性・非活性

    '表示順が9999の場合はデフォルト値なので、空白表示として置き換える
    xHyojijun = ""
    If CDbl(aparrRecordTbl(IDX_BUSHO_HYOJIJUN, vIdx)) <> 9999 Then
        xHyojijun = aparrRecordTbl(IDX_BUSHO_HYOJIJUN, vIdx)
    End If

    '従業員マスタが有る場合は、選択フラグを非活性にする
    xDisabledSentakuFlg = ""
    If CStr(aparrRecordTbl(IDX_JUGYOIN_MASTER, vIdx)) <> "" Then
        xDisabledSentakuFlg = " disabled "
    End If
        
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(aparrRecordTbl(IDX_BUSHO_CODE, vIdx)) %>
        <input type="hidden" id="lngBushoCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_BUSHO_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(aparrRecordTbl(IDX_BUSHO_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnSentakuFlg_<% cwStr(vIdx) %>" value="1" class="blnSentakuFlg"
         <% cwStr(cfCompareToChecked(CLng(aparrRecordTbl(IDX_SENTAKU_FLG, vIdx)), "1")) %> <% cwStr(xDisabledSentakuFlg) %>/>
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="text" id="strBushoHyojijun_<% cwStr(vIdx) %>" style="width: 40px;" maxlength="4" class="txtNum4" name="strBushoHyojijun"
         value="<% cwStr(xHyojijun) %>" />
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(aparrRecordTbl(IDX_JUGYOIN_MASTER, vIdx)) %>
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
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
