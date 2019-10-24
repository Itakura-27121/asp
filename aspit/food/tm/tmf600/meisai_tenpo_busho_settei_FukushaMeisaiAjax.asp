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
'*  ファイル名  : meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp
'*  機能概要    : 複写登録レイヤの検索処理時のajax処理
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
    Dim aplngTenpoIdx_FukushaMoto       '複写元店舗ｲﾝﾃﾞｯｸｽ
    Dim aplngTenpoCode_FukushaMoto      '複写元店舗CD
    Dim aplngTenpoName_FukushaMoto      '複写元店舗名
    Dim aplngSetteiKensu_FukushaMoto    '複写元店舗のM_店舗部署設定の設定件数
    Dim apstrTenpoIdx_FukushaSaki       '複写先店舗ｲﾝﾃﾞｯｸｽ(カンマ区切りのString)
    Dim aplngSetteiJokyo                '設定状況
    Dim apFukushaMeisaiCheckedFlg       '複写明細で1件でもチェックがあれば1になるﾌﾗｸﾞ(入力チェックで使用)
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
    aplngTenpoIdx_FukushaMoto   = apRequestDataMap.GetLng("lngTenpoCode_FukushaMoto", 0)
    aplngTenpoName_FukushaMoto  = apRequestDataMap.GetStr("strTenpoName_FukushaMoto")
    apstrTenpoIdx_FukushaSaki   = apRequestDataMap.GetStr("lngTenpoCode_FukushaSaki")
    aplngSetteiJokyo            = apRequestDataMap.GetLng("rdoSetteiJokyo_Fukusha", P_CON_SETTEI_JOKYO_ALL)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate_Fukusha", cfSetDatetime())
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage_Fukusha", 1)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount_Fukusha", 15)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId_Fukusha")
    apFukushaMeisaiCheckedFlg   = apRequestDataMap.GetInt("intFukushaMeisaiCheckedFlg", 0)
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
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 複写元店舗CDのインデックスより、複写元店舗の設定件数を取得
        '--------------------------------------------------------
        If Not afGetFukushaMotoTenpoInfo() Then
            Exit Sub
        End If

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
    If apstrSourceId = "" Then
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
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afGetFukushaMotoTenpoInfo()
'************************************************************************
'*  関数名      : Function afGetFukushaMotoTenpoInfo
'*  機能概要    : 複写先店舗の情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGetFukushaMotoTenpoInfo = False
    
    Set xParameterList = New ParameterList    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [MT_店舗選択表示].[表示店舗CD]"
    xSql = xSql & ",COUNT([M_店舗部署設定].[部署CD]) AS 設定件数 "
    xSql = xSql & " FROM [MT_店舗選択表示] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗部署設定] "
    xSql = xSql & "   ON [M_店舗部署設定].[企業CD] = [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] "
    xSql = xSql & "  AND [M_店舗部署設定].[店舗CD] = [MT_店舗選択表示].[表示店舗CD] "

    xSql = xSql & " WHERE [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] = ?"
    xSql = xSql & "   AND [MT_店舗選択表示].[表示順] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoIdx_FukushaMoto, 4, 0)     '複写元店舗CD(ｲﾝﾃﾞｯｸｽ), numeric(4, 0)
    
    xSql = xSql & " GROUP BY "
    xSql = xSql & " [MT_店舗選択表示].[表示店舗CD]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFukushaMotoTenpoInfo(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xTempTbl
        aplngTenpoCode_FukushaMoto = 0
        aplngSetteiKensu_FukushaMoto = 0
    Case Else
        'SQL_SUCCESS
        aplngTenpoCode_FukushaMoto = CDbl(xTempTbl(0,0))
        aplngSetteiKensu_FukushaMoto = CDbl(xTempTbl(1,0))
    End Select
    Set xParameterList = Nothing
    
    afGetFukushaMotoTenpoInfo = True
    
End Function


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
    xSql = xSql & "DELETE FROM [WM_店舗部署設定複写] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時 , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名  , varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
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
    xSql = xSql & "INSERT INTO [WM_店舗部署設定複写] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[設定件数]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [ｻｰﾊﾞｰ名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時 , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名  , varchar(20)
    xSql = xSql & ",[M_店舗].[企業CD]"
    xSql = xSql & ",[M_店舗].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",ISNULL([店舗部署設定].[設定件数], 0)"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"    
    xSql = xSql & "  LEFT JOIN [M_店舗詳細] "
    xSql = xSql & "     ON [M_店舗].[企業CD] = [M_店舗詳細].[企業CD] "
    xSql = xSql & "    AND [M_店舗].[店舗CD] = [M_店舗詳細].[店舗CD] "
    xSql = xSql & "  LEFT JOIN [M_企業修正] "
    xSql = xSql & "     ON [M_店舗].[企業CD] = [M_企業修正].[企業CD] "
    xSql = xSql & "  LEFT JOIN [MT_店舗選択表示] "
    xSql = xSql & "     ON [M_店舗].[企業CD] = [MT_店舗選択表示].[表示企業CD] "
    xSql = xSql & "    AND [M_店舗].[店舗CD] = [MT_店舗選択表示].[表示店舗CD] "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "        [M_店舗部署設定].[企業CD] "
    xSql = xSql & "      , [M_店舗部署設定].[店舗CD] "
    xSql = xSql & "      , COUNT([M_店舗部署設定].[部署CD]) AS 設定件数 "
    xSql = xSql & "    FROM [M_店舗部署設定] "
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "      [M_店舗部署設定].[企業CD] "
    xSql = xSql & "      , [M_店舗部署設定].[店舗CD] "
    xSql = xSql & "  ) 店舗部署設定 "
    xSql = xSql & "     ON [M_店舗].[企業CD] = [店舗部署設定].[企業CD] "
    xSql = xSql & "    AND [M_店舗].[店舗CD] = [店舗部署設定].[店舗CD] "

    xSql = xSql & " WHERE [M_店舗].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8, 0)

    xSql = xSql & "   AND CASE "
    xSql = xSql & "       WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
    xSql = xSql & "       THEN CONVERT(VARCHAR,DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付),111) "
    xSql = xSql & "       ELSE '9999/99/99' "
    xSql = xSql & "       END > ? "
    Call xParameterList.AddVarchar(LEFT(cfSetDatetime(),10), 10) 'システム日付, varchar(10)

    If apstrTenpoIdx_FukushaSaki <> "0" Then
        xArray = Split(apstrTenpoIdx_FukushaSaki, ",")
        xSql = xSql & " AND [MT_店舗選択表示].[表示順] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)        '複写先店舗CD, numeric(4, 0)
        Next
        xSql = xSql & ")"
    End If
    
    '複写元店舗は、複写先明細には表示しない
    xSql = xSql & " AND [MT_店舗選択表示].[表示順] <> ?"
    Call xParameterList.AddNumeric(aplngTenpoIdx_FukushaMoto, 4, 0)     '複写元店舗CD(ｲﾝﾃﾞｯｸｽ), numeric(4, 0)
    
    '----------検索条件　設定状況----------
    Select Case aplngSetteiJokyo
    Case P_CON_SETTEI_JOKYO_ZUMI
        xSql = xSql & " AND 店舗部署設定.店舗CD IS NOT NULL "
    Case P_CON_SETTEI_JOKYO_MISETTEI
        xSql = xSql & " AND 店舗部署設定.店舗CD IS NULL "
    Case P_CON_SETTEI_JOKYO_ALL
    End Select
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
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
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt_Fukusha", 0)
    Call csOutputLogDebug("afUpdateWork_Input(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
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
    Dim xlngTenpoCode
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateWork_Input_Sub = False
    
    xintSentakuFlg          = apRequestDataMap.GetInt("blnFukushaSentakuFlg_" & vIdx, 0)
    xlngTenpoCode           = apRequestDataMap.GetLng("lngFukushaSakiTenpoCode_" & vIdx, 0)

    'チェックが選択されていたら、入力チェック用のhidden値へのﾌﾗｸﾞを更新する
    If xIntSentakuFlg = 1 Then
        apFukushaMeisaiCheckedFlg = 1
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_店舗部署設定複写] SET"
    xSql = xSql & " [複写] = ? "
    Call xParameterList.AddNumeric(xintSentakuFlg, 1, 0)        '複写      , numeric(1, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & " AND [企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND [店舗CD] = ? " 
    Call xParameterList.AddNumeric(xlngTenpoCode, 4, 0)        '店舗CD, numeric(4, 0)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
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
    xSql = xSql & "UPDATE [WM_店舗部署設定複写] SET"
    xSql = xSql & " [行番号] = 0"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    xParameterList.Clear()
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_店舗部署設定複写] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WM_店舗部署設定複写].[SESSIONID]"
    xSql = xSql & ",[WM_店舗部署設定複写].[作成日時]"
    xSql = xSql & ",[WM_店舗部署設定複写].[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[WM_店舗部署設定複写].[企業CD]"
    xSql = xSql & ",[WM_店舗部署設定複写].[店舗CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " [WM_店舗部署設定複写].[企業CD]"
    xSql = xSql & ",[WM_店舗部署設定複写].[店舗CD]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WM_店舗部署設定複写]"
    xSql = xSql & " WHERE [WM_店舗部署設定複写].[SESSIONID] = ? "
    xSql = xSql & " AND [WM_店舗部署設定複写].[作成日時] = ? "
    xSql = xSql & " AND [WM_店舗部署設定複写].[ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_店舗部署設定複写].[SESSIONID] "
    xSql = xSql & "   AND TMP.[作成日時]  = [WM_店舗部署設定複写].[作成日時] " 
    xSql = xSql & "   AND TMP.[ｻｰﾊﾞｰ名]   = [WM_店舗部署設定複写].[ｻｰﾊﾞｰ名] "
    xSql = xSql & "   AND TMP.[企業CD]    = [WM_店舗部署設定複写].[企業CD] "
    xSql = xSql & "   AND TMP.[店舗CD]    = [WM_店舗部署設定複写].[店舗CD] " 
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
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
    xSql = xSql & " FROM [WM_店舗部署設定複写] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時]  = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名]   = ? "
    xSql = xSql & "   AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode)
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
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[設定件数]"
    xSql = xSql & ",[複写]"
    xSql = xSql & " FROM [WM_店舗部署設定複写] WITH(NOLOCK)"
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
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp)", apstrLogName, apblnConst_DebugMode)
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
<div>
	<table style="width:500px;">
	<tr>
		<td colspan="2" class="common_search_cell_header cell_center">■複写元</td>
	</tr>
	<tr>
        <td class="cell_header" width="120px">
            店舗名
        </td>
        <td class="cell_field" style="padding: 3px; width:380px;" >
            <% cwStr(aplngTenpoName_FukushaMoto) %>
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            設定件数
        </td>
        <td class="cell_field" style="padding: 3px;" >
            <% cwStr(aplngSetteiKensu_FukushaMoto & "件") %>
        </td>
        <input type="hidden" id="lngFukushaMotoSetteiKensu" value="<% cwStr(aplngSetteiKensu_FukushaMoto) %>" />
	</tr>
    <tr style="height:35px;">
        <td colspan="2">
			<img src="<% = G_CON_IMG_BTN_SUB_SEARCH_AGAIN %>" id="imgSearchAgain_Copy" alt="再検索" class="img_right img_button" 
             onclick="$('#idFukushaKensaku').show();$('#idFukushaArea_MeisaiWrapper').hide();$('#imgFukushaUpdate').hide();"/>
        </td>
    </tr>
    <tr style="height:35px;">
        <td colspan="2" style="color:red; line-height:16px;">
			複写登録は、現在の部署設定データを全て削除し、複写元の部署設定データで上書きされます。現在の部署設定データを保持したい場合、個別に設定を行ってください。
        </td>
    </tr>
	</table>
</div>
<div id="divResult_FukushaSearch">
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
    Dim xIdx
%>
<table class="tbl_radius tbl_shadow tbl_border" width="500px">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If aplngRecordCnt > 0 Then
    For xIdx = 0 To aplngRecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<table width="500px">
    <tr style="height:35px;">
        <td style="text-align:right;">
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
             onclick="$('#divResult_FukushaSearch input.blnFukushaSentakuFlg').prop('checked', false);" />
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
             onclick="$('#divResult_FukushaSearch input.blnFukushaSentakuFlg').prop('checked', true);" />
        </td>
    </tr>
</table>
<input type="hidden" id="hidMeisaiSearchResult_Fukusha" value="0" />
<input type="hidden" id="strWorkCreateDate_Fukusha"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt_Fukusha"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage_Fukusha"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="intMeisaiDisplayCount_Fukusha" value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="lngTenpoCode_FukushaMoto"      value="<% cwStr(aplngTenpoCode_FukushaMoto) %>" />
<input type="hidden" id="intFukushaMeisaiCheckedFlg"      value="<% cwStr(apFukushaMeisaiCheckedFlg) %>" />
<input type="hidden" id="strSourceId_Fukusha" />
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
<tr>
    <td class="cell_header cell_center" colspan="4" nowrap>
        <table>
            <tr>
                <td width="100px" style="text-align:left;">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgPagePrev_MeisaiSearch" class="img_button left" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前のデータ" title="前のデータ"
                     onclick="asReDisplay_FukushaSearch(this);" />
                </td>
                <td width="300px" class="cell_center">
                    <select id="intCurrentPage_Fukusha" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_FukushaSearch(this);">
                    <% If aplngRecordCnt > 0 Then %>
                    <%  For xIdx = 1 To xMaxPage %>
                        <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, apintCurrentPage)) %>><% cwStr(xIdx) %></option>
                    <%  Next %>
                    <% Else %>
                        <option value="0" selected>0</option>
                    <% End If %>
                    </select>
                    <span style="color:white;">/<% cwStr(xMaxPage) %>ページ</span>
                </td>
                <td width="100px" style="text-align:right;">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次のデータ" title="次のデータ"
                     onclick="asReDisplay_FukushaSearch(this);" />  
                </td>
            </tr>
        </table>
        <input type="hidden" id="hidMaxPage_Fukusha"            value="<% cwStr(xMaxPage) %>" />
    </td>
</tr>
<tr>
    <td class="cell_header cell_center" colspan="4" nowrap>■複写先</td>
</tr>
<tr>
    <td class="cell_header cell_center" colspan="2" width="290px" nowrap>店舗</td>
    <td class="cell_header cell_center" width="80px" nowrap>設定件数</td>
    <td class="cell_header cell_center" width="50px" nowrap>複写</td>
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
    Const IDX_TENPO_NAME                = 2
    Const IDX_SETTEI_KENSU              = 3
    Const IDX_FUKUSHA_FLG               = 4        
%>
<tr>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(aparrRecordTbl(IDX_TENPO_CODE, vIdx)) %>
        <input type="hidden" id="lngFukushaSakiTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(aparrRecordTbl(IDX_TENPO_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(aparrRecordTbl(IDX_SETTEI_KENSU, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnFukushaSentakuFlg_<% cwStr(vIdx) %>" value="1" class="blnFukushaSentakuFlg"
         <% cwStr(cfCompareToChecked(CLng(aparrRecordTbl(IDX_FUKUSHA_FLG, vIdx)), "1")) %> />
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
<input type="hidden" id="hidMeisaiSearchResult_Fukusha" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
