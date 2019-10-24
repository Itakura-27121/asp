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
'*  ファイル名  : meisai_tenpo_busho_settei_FukushaUpdateAjax.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************

    '複写不可ﾌﾗｸﾞｵﾝﾃﾞｰﾀ カラム
    Const P_CON_COL_TENPO_CODE        = 0     '店舗CD
    Const P_CON_COL_TENPO_NAME        = 1     '店舗名称

    Dim apstrLogName
    Dim apstrWorkCreateDate                   'ワーク作成日時
    Dim apintResultCode                       '処理結果

    Dim aparrSuccessFukushaSakiTenpoTbl()            '複写成功の複写先店舗テーブル
    Dim aplngSuccessFukushaSakiTenpoCnt              '複写成功の複写先店舗件数

    Dim aparrErrorFukushaSakiTenpoTbl()              '複写失敗の複写先店舗テーブル
    Dim aplngErrorFukushaSakiTenpoCnt                '複写失敗の複写先店舗件数

    Dim aplngFukushaMotoTenpoCode             '複写元店舗CD
    Dim aplngFukushaSakiTenpoCode             '複写先店舗CD
    Dim aplngFukushaSakiTenpoName             '複写先店舗名称

    Dim apRequestDataMap
    Dim apblnConst_DebugMode
    apblnConst_DebugMode = False

    Dim apstrServerName         'ｻｰﾊﾞｰ名
    Dim aplngLogonKigyoCd       'ﾛｸﾞｵﾝ企業CD
    Dim apintLogonTenpoCd       'ﾛｸﾞｵﾝ店舗CD
    Dim apstrLogonUserId        'ﾛｸﾞｵﾝﾕｰｻﾞID
    apstrServerName     = cfGetServerName()
    aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    apintLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)
    apstrLogonUserId    = Trim(Session("LogonId"))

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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate_Fukusha")
    aplngFukushaMotoTenpoCode   = apRequestDataMap.GetLng("lngTenpoCode_FukushaMoto",0)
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
    objConn.BeginTrans
    If afMain_Update() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
    End If
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Function afMain_Update()
'************************************************************************
'*  関数名      : Function afMain_Update()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xIdx

    afMain_Update = False
    
    '店舗インデックスより、店舗コードを取得する
    aplngFukushaMotoTenpoCode = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, "", aplngLogonKigyoCd, aplngFukushaMotoTenpoCode, apblnConst_DebugMode)
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 複写不可ﾌﾗｸﾞを更新する
    '--------------------------------------------------------
    If Not afUpdateFukushaFukaFlg() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateTable() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' ワークの複写不可ﾌﾗｸﾞが１のﾃﾞｰﾀを取得
    '--------------------------------------------------------
    If Not afGetFukushaFukaData() Then
        Exit Function
    End If
    
    afMain_Update = True
    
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
    Call csOutputLogDebug("afUpdateWork_Input(meisai_tenpo_busho_settei_FukushaUpdateAjax.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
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


Function afUpdateFukushaFukaFlg()
'************************************************************************
'*  関数名      : Function afUpdateFukushaFukaFlg
'*  機能概要    : 複写不可ﾌﾗｸﾞを更新する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount

    afUpdateFukushaFukaFlg = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE WM_店舗部署設定複写 SET WM_店舗部署設定複写.複写不可フラグ = 1 "
    xSql = xSql & " FROM WM_店舗部署設定複写 "
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      複写対象_従業員存在.企業CD "
    xSql = xSql & "      , 複写対象_従業員存在.複写先店舗CD "
    xSql = xSql & "    FROM ( "
    xSql = xSql & "        SELECT DISTINCT "
    xSql = xSql & "          M_社員.企業CD "
    xSql = xSql & "          , ? AS 複写元店舗CD "
    Call xParameterList.AddNumeric(aplngFukushaMotoTenpoCode, 4, 0)      '複写元店舗CD, numeric(4, 0)
    xSql = xSql & "          , M_社員.店舗CD AS 複写先店舗CD "
    xSql = xSql & "          , M_社員.部署CD "
    xSql = xSql & "        FROM M_社員 "
    xSql = xSql & "          INNER JOIN WM_店舗部署設定複写 "
    xSql = xSql & "            ON M_社員.企業CD = WM_店舗部署設定複写.企業CD "
    xSql = xSql & "            AND M_社員.店舗CD = WM_店舗部署設定複写.店舗CD "
    xSql = xSql & "        WHERE [WM_店舗部署設定複写].[SESSIONID] = ?"
    xSql = xSql & "          AND [WM_店舗部署設定複写].[作成日時] = ?"
    xSql = xSql & "          AND [WM_店舗部署設定複写].[ｻｰﾊﾞｰ名]  = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "          AND WM_店舗部署設定複写.複写 = 1 "
    xSql = xSql & "          AND M_社員.退社年月日 >= ? "
    Call xParameterList.AddVarchar(LEFT(cfSetDatetime(),10), 10)     'システム日付  , varchar(10)
    xSql = xSql & "        UNION "
    xSql = xSql & "        SELECT DISTINCT "
    xSql = xSql & "          M_社員.企業CD "
    xSql = xSql & "          , ? AS 複写元店舗CD "
    Call xParameterList.AddNumeric(aplngFukushaMotoTenpoCode, 4, 0)      '複写元店舗CD, numeric(4, 0)
    xSql = xSql & "          , M_社員.新店舗CD AS 複写先店舗CD "
    xSql = xSql & "          , M_社員.新部署CD "
    xSql = xSql & "        FROM M_社員 "
    xSql = xSql & "          INNER JOIN WM_店舗部署設定複写 "
    xSql = xSql & "            ON M_社員.企業CD = WM_店舗部署設定複写.企業CD "
    xSql = xSql & "            AND M_社員.新店舗CD = WM_店舗部署設定複写.店舗CD "
    xSql = xSql & "        WHERE [WM_店舗部署設定複写].[SESSIONID] = ?"
    xSql = xSql & "          AND [WM_店舗部署設定複写].[作成日時] = ?"
    xSql = xSql & "          AND [WM_店舗部署設定複写].[ｻｰﾊﾞｰ名]  = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "          AND WM_店舗部署設定複写.複写 = 1 "
    xSql = xSql & "          AND M_社員.退社年月日 >= ? "
    Call xParameterList.AddVarchar(LEFT(cfSetDatetime(),10), 10)     'システム日付  , varchar(10)
    xSql = xSql & "      ) 複写対象_従業員存在 "
    xSql = xSql & "      LEFT JOIN M_店舗部署設定 AS 複写元店舗部署 "
    xSql = xSql & "         ON 複写対象_従業員存在.企業CD       = 複写元店舗部署.企業CD "
    xSql = xSql & "        AND 複写対象_従業員存在.複写元店舗CD = 複写元店舗部署.店舗CD "
    xSql = xSql & "        AND 複写対象_従業員存在.部署CD       = 複写元店舗部署.部署CD "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      複写元店舗部署.部署CD IS NULL "
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "        複写対象_従業員存在.企業CD "
    xSql = xSql & "      , 複写対象_従業員存在.複写先店舗CD "
    xSql = xSql & "  ) 複写不可店舗 "
    xSql = xSql & "     ON WM_店舗部署設定複写.企業CD = 複写不可店舗.企業CD "
    xSql = xSql & "    AND WM_店舗部署設定複写.店舗CD = 複写不可店舗.複写先店舗CD "
    xSql = xSql & "  WHERE [WM_店舗部署設定複写].[SESSIONID] = ?"
    xSql = xSql & "    AND [WM_店舗部署設定複写].[作成日時] = ?"
    xSql = xSql & "    AND [WM_店舗部署設定複写].[ｻｰﾊﾞｰ名]  = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "  AND WM_店舗部署設定複写.複写 = 1 "
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateFukushaFukaFlg = True
End Function


Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateTable = False
    
    Set xParameterList = New ParameterList
    'SQL文
    'M_店舗部署設定から複写先情報（複写不可を除く）を削除
    xSql = ""
    xSql = xSql & " DELETE [M_店舗部署設定] "
    xSql = xSql & "   FROM [M_店舗部署設定] "
    xSql = xSql & " INNER JOIN WM_店舗部署設定複写 "
    xSql = xSql & "    ON M_店舗部署設定.企業CD = WM_店舗部署設定複写.企業CD "
    xSql = xSql & "   AND M_店舗部署設定.店舗CD = WM_店舗部署設定複写.店舗CD "
    xSql = xSql & " WHERE WM_店舗部署設定複写.SESSIONID  = ? "
    xSql = xSql & "   AND WM_店舗部署設定複写.作成日時   = ? "
    xSql = xSql & "   AND WM_店舗部署設定複写.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "   AND WM_店舗部署設定複写.複写不可フラグ = 0 "
    xSql = xSql & "   AND WM_店舗部署設定複写.複写 = 1 "
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable:Delete(meisai_tenpo_busho_settei_FukushaUpdateAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)

    xParameterList.Clear()
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO [M_店舗部署設定] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[部署表示順]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [WM_店舗部署設定複写].[企業CD]"
    xSql = xSql & ",[WM_店舗部署設定複写].[店舗CD] "
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[部署表示順]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)      'ﾕｰｻﾞID    , varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 20)      '更新日付  , varchar(19)
    xSql = xSql & " FROM [WM_店舗部署設定複写] "
    xSql = xSql & " INNER JOIN [M_店舗部署設定] "
    xSql = xSql & "    ON [M_店舗部署設定].[企業CD] = [WM_店舗部署設定複写].[企業CD] "
    xSql = xSql & "   AND [M_店舗部署設定].[店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngFukushaMotoTenpoCode, 4, 0)      '複写元店舗CD, numeric(4, 0)
    xSql = xSql & " WHERE [WM_店舗部署設定複写].[SESSIONID]  = ? "
    xSql = xSql & "   AND [WM_店舗部署設定複写].[作成日時]   = ? "
    xSql = xSql & "   AND [WM_店舗部署設定複写].[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "  AND WM_店舗部署設定複写.複写不可フラグ = 0 "
    xSql = xSql & "  AND WM_店舗部署設定複写.複写 = 1 "
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable:Insert(meisai_tenpo_busho_settei_FukushaUpdateAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)

    Set xParameterList = Nothing
    
    afUpdateTable = True
    
End Function


Function afGetFukushaFukaData()
'************************************************************************
'*  関数名      : Function afGetFukushaFukaData
'*  機能概要    : 複写不可ﾌﾗｸﾞが１の店舗を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetFukushaFukaData = False
    
    Set xParameterList = New ParameterList

    'SQL文(複写不可ﾌﾗｸﾞが１のﾃﾞｰﾀ)
    xSql = ""
    xSql = xSql & "SELECT [WM_店舗部署設定複写].[店舗CD] "
    xSql = xSql & "      ,[M_店舗].[店舗名称] "
    xSql = xSql & "  FROM [WM_店舗部署設定複写] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_店舗] "
    xSql = xSql & "    ON [M_店舗].[企業CD] = [WM_店舗部署設定複写].[企業CD] "
    xSql = xSql & "   AND [M_店舗].[店舗CD] = [WM_店舗部署設定複写].[店舗CD] "
    xSql = xSql & " WHERE [WM_店舗部署設定複写].[SESSIONID]  = ? "
    xSql = xSql & "   AND [WM_店舗部署設定複写].[作成日時]   = ? "
    xSql = xSql & "   AND [WM_店舗部署設定複写].[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "   AND [WM_店舗部署設定複写].[複写不可ﾌﾗｸﾞ] = 1 "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngErrorFukushaSakiTenpoCnt, aparrErrorFukushaSakiTenpoTbl, "afGetFukushaFukaData(meisai_tenpo_busho_settei_FukushaUpdateAjax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrErrorFukushaSakiTenpoTbl
    Case Else
        'SQL_SUCCESS
    End Select

    'もし複写不可データが1件でもあれば、結果表示の際に成功店舗も表示させるので、そのデータを取得する
    If aplngErrorFukushaSakiTenpoCnt > 0 Then
        xParameterList.Clear()
        'SQL文(複写不可ﾌﾗｸﾞが0のﾃﾞｰﾀ)
        xSql = ""
        xSql = xSql & "SELECT [WM_店舗部署設定複写].[店舗CD] "
        xSql = xSql & "      ,[M_店舗].[店舗名称] "
        xSql = xSql & "  FROM [WM_店舗部署設定複写] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_店舗] "
        xSql = xSql & "    ON [M_店舗].[企業CD] = [WM_店舗部署設定複写].[企業CD] "
        xSql = xSql & "   AND [M_店舗].[店舗CD] = [WM_店舗部署設定複写].[店舗CD] "
        xSql = xSql & " WHERE [WM_店舗部署設定複写].[SESSIONID]  = ? "
        xSql = xSql & "   AND [WM_店舗部署設定複写].[作成日時]   = ? "
        xSql = xSql & "   AND [WM_店舗部署設定複写].[サーバー名] = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
        xSql = xSql & "   AND [WM_店舗部署設定複写].[複写不可ﾌﾗｸﾞ] = 0 "
        xSql = xSql & "   AND WM_店舗部署設定複写.複写 = 1 "

        Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngSuccessFukushaSakiTenpoCnt, aparrSuccessFukushaSakiTenpoTbl, "afGetFukushaFukaData(meisai_tenpo_busho_settei_FukushaUpdateAjax.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            Erase aparrSuccessFukushaSakiTenpoTbl
        Case Else
            'SQL_SUCCESS
        End Select
    End If

    Set xParameterList = Nothing

    afGetFukushaFukaData = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xMessage
    Dim xIdx
    xMessage = ""
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
         If aplngErrorFukushaSakiTenpoCnt = 0 Then
            '"複写登録が完了しました。"
            xMessage = "複写登録が完了しました。"
        Else
            xMessage = xMessage & " <table class='forMessage'>"
            If aplngSuccessFukushaSakiTenpoCnt > 0 Then
                xMessage = xMessage & " <tr><td colspan='2'>"
                xMessage = xMessage & "以下の店舗は、複写登録が完了しました。"
                xMessage = xMessage & " </td></tr>"
                For xIdx = 0 to aplngSuccessFukushaSakiTenpoCnt - 1
                    xMessage = xMessage & " <tr><td style='text-align:right; width:20%;'>"
                    xMessage = xMessage & aparrSuccessFukushaSakiTenpoTbl(P_CON_COL_TENPO_CODE,xIdx) 
                    xMessage = xMessage & " </td>"         
                    xMessage = xMessage & " <td width='*'>"
                    xMessage = xMessage & "：" & aparrSuccessFukushaSakiTenpoTbl(P_CON_COL_TENPO_NAME,xIdx)
                    xMessage = xMessage & " </td></tr>"
                Next
            End If
            xMessage = xMessage & " <tr><td colspan='2'>"
            xMessage = xMessage & "<br/>以下の店舗は、複写対象部署以外の部署が従業員に紐づいているため、複写できませんでした。個別に設定を行ってください。"
            xMessage = xMessage & " </td></tr>"
            For xIdx = 0 to aplngErrorFukushaSakiTenpoCnt - 1
                xMessage = xMessage & " <tr><td style='text-align:right; width:20%;'>"
                xMessage = xMessage & aparrErrorFukushaSakiTenpoTbl(P_CON_COL_TENPO_CODE,xIdx) 
                xMessage = xMessage & " </td>"         
                xMessage = xMessage & " <td width='*'>"
                xMessage = xMessage & "：" & aparrErrorFukushaSakiTenpoTbl(P_CON_COL_TENPO_NAME,xIdx)
                xMessage = xMessage & " </td></tr>"
            Next
        End If
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
