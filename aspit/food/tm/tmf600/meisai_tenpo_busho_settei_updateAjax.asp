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
'*  ファイル名  : meisai_tenpo_busho_settei_updateAjax.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'*              : Rev 19.5.29  新規作成 by 力久
'************************************************************************
    '部署管理単位 (M_勤怠基本)
    Const P_CON_BUSHOKANRI_KIGYO      = 0     '企業単位
    Const P_CON_BUSHOKANRI_TENPO      = 1     '店舗単位

    '勤怠使用区分 (M_勤怠基本)
    Const P_CON_KINTAI_USE_KUBUN_BEFORE_2018      = 1     '勤怠2018以前
    Const P_CON_KINTAI_USE_KUBUN_AFTER_2018       = 2     '勤怠2018以降

    '部署削除不可 表示データ配列　カラム
    Const P_CON_COL_NOT_DELETE_TENPO_CODE      = 0     '店舗CD
    Const P_CON_COL_NOT_DELETE_TENPO_NAME      = 1     '店舗名称
    Const P_CON_COL_NOT_DELETE_BUSHO_CODE      = 2     '部署CD
    Const P_CON_COL_NOT_DELETE_BUSHO_NAME      = 3     '部署名称
    Const P_CON_COL_NOT_DELETE_SHAIN_CODE      = 4     '社員CD
    Const P_CON_COL_NOT_DELETE_SHAIN_NAME      = 5     '氏名

    Dim apstrLogName
    Dim apstrWorkCreateDate             '作成日時
    Dim apintResultCode                 '結果コード
    Dim aplngTenpoCode                  '店舗コード(一意)
    Dim aplngBushoKanriTanni            'ﾛｸﾞｵﾝ企業CDの部署管理単位 保存用変数
    Dim aplngKintaiUseKubun             'ﾛｸﾞｵﾝ企業CDの勤怠使用区分 保存用変数
    
    Dim aplngNotDeleteDataCnt           '部署削除不可 表示データ件数
    Dim aparrNotDeleteDataTbl()         '部署削除不可 表示データ配列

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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngTenpoCode              = apRequestDataMap.GetLng("lngTenpoCode",0)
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
    
    afMain_Update = False

    '--------------------------------------------------------
    ' 店舗ｲﾝﾃﾞｯｸｽ→店舗CDへの変換
    '--------------------------------------------------------
    aplngTenpoCode = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, "", aplngLogonKigyoCd, aplngTenpoCode, apblnConst_DebugMode)
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 他ユーザにより更新が行われていないかをチェック
    '--------------------------------------------------------
    Select Case afValidate_Exist_UpdateOtherUser()
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        'OK
    Case Else
        '他ユーザによる更新あり
        apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Exit Function
    End Select

    '--------------------------------------------------------
    ' 部署削除不可ﾌﾗｸﾞを更新する
    '--------------------------------------------------------
    If Not afUpdateBushoDeleteFukaFlg() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 実テーブルの更新・削除
    '--------------------------------------------------------
    If Not afUpdateTable() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 部署管理単位のチェック
    '--------------------------------------------------------
    If Not afGetBushoKanriTanni() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 勤怠基本のチェック
    '--------------------------------------------------------
    If Not afGetKintaiKihonOwnKigyoSetting() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' ワークへ削除不可ﾃﾞｰﾀの取得
    '--------------------------------------------------------
    If Not afGetNotDeleteData() Then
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
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_update.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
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


Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_店舗部署設定]"
    xSql = xSql & " WHERE [更新日付] > ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '更新日付, varchar(19)
    
    afValidate_Exist_UpdateOtherUser = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    
End Function



Function afUpdateBushoDeleteFukaFlg()
'************************************************************************
'*  関数名      : Function afUpdateBushoDeleteFukaFlg
'*  機能概要    : 従業員が既に紐付いてる店舗部署が削除になっていないかのチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount

    afUpdateBushoDeleteFukaFlg = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE WM_店舗部署設定 SET WM_店舗部署設定.部署削除不可フラグ = 1 "
    xSql = xSql & " FROM WM_店舗部署設定 "
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,店舗CD "
    xSql = xSql & "     ,部署CD "
    xSql = xSql & "    FROM ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          M_社員.企業CD "
    xSql = xSql & "         ,M_社員.店舗CD AS 店舗CD "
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
    xSql = xSql & "         ,M_社員.新店舗CD AS 店舗CD "
    xSql = xSql & "         ,M_社員.新部署CD AS 部署CD "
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
    xSql = xSql & "     ,店舗CD "
    xSql = xSql & "     ,部署CD "
    xSql = xSql & "  ) 従業員部署 "
    xSql = xSql & "    ON WM_店舗部署設定.企業CD = 従業員部署.企業CD "
    xSql = xSql & "   AND WM_店舗部署設定.店舗CD = 従業員部署.店舗CD "
    xSql = xSql & "   AND WM_店舗部署設定.部署CD = 従業員部署.部署CD "
    xSql = xSql & " WHERE [WM_店舗部署設定].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    xSql = xSql & "   AND [WM_店舗部署設定].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    xSql = xSql & "   AND [WM_店舗部署設定].[ｻｰﾊﾞｰ名]  = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateBushoDeleteFukaFlg = True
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
    xSql = ""
    xSql = xSql & " DELETE [M_店舗部署設定] "
    xSql = xSql & "   FROM [M_店舗部署設定] "
    xSql = xSql & " INNER JOIN WM_店舗部署設定 "
    xSql = xSql & "    ON M_店舗部署設定.企業CD = WM_店舗部署設定.企業CD "
    xSql = xSql & "   AND M_店舗部署設定.店舗CD = WM_店舗部署設定.店舗CD "
    xSql = xSql & "   AND M_店舗部署設定.部署CD = WM_店舗部署設定.部署CD "
    xSql = xSql & " WHERE WM_店舗部署設定.SESSIONID  = ? "
    xSql = xSql & "   AND WM_店舗部署設定.作成日時   = ? "
    xSql = xSql & "   AND WM_店舗部署設定.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable:Delete(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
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
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[部署表示順]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)      'ﾕｰｻﾞID    , varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 20)      '更新日付  , varchar(19)
    xSql = xSql & " FROM WM_店舗部署設定 "
    xSql = xSql & " WHERE WM_店舗部署設定.SESSIONID  = ? "
    xSql = xSql & "   AND WM_店舗部署設定.作成日時   = ? "
    xSql = xSql & "   AND WM_店舗部署設定.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)
    xSql = xSql & "   AND ( WM_店舗部署設定.選択 = 1 OR WM_店舗部署設定.部署削除不可フラグ = 1 ) "
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable:Insert(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode) Then
        Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Call csInsLog_Param(1, xSql, xParameterList, xRcdCount)

    Set xParameterList = Nothing
    
    afUpdateTable = True
    
End Function


Function afGetBushoKanriTanni()
'************************************************************************
'*  関数名      : Function afGetBushoKanriTanni
'*  機能概要    : 部署管理単位をM_勤怠基本より取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetBushoKanriTanni = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT 部署管理単位 "
    xSql = xSql & " FROM [VM_店舗別勤怠設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
    xSql = xSql & "   AND 店舗CD = ? "
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)
   
    Select Case cfGetSearchData_Param(xSql, xParameterList, aplngBushoKanriTanni, "afGetBushoKanriTanni(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        aplngBushoKanriTanni = P_CON_BUSHOKANRI_KIGYO
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGetBushoKanriTanni = True
    
End Function


Function afGetKintaiKihonOwnKigyoSetting()
'************************************************************************
'*  関数名      : Function afGetKintaiKihonOwnKigyoSetting
'*  機能概要    : [M_勤怠基本]取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.5.29  新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetKintaiKihonOwnKigyoSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT 勤怠使用区分 "
    xSql = xSql & " FROM [M_勤怠基本] WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
   
    Select Case cfGetSearchData_Param(xSql, xParameterList, aplngKintaiUseKubun, "afGetKintaiKihonOwnKigyoSetting(meisai_tenpo_busho_settei_meisaiAjax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '勤怠基本マスタがない場合、リンクを表示させないため、勤怠2018使用と同じ動きをする
        aplngKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_AFTER_2018
    Case Else
        'SQL_SUCCESS
        aplngKintaiUseKubun = CLng(aplngKintaiUseKubun)
    End Select
    Set xParameterList = Nothing

    afGetKintaiKihonOwnKigyoSetting = True
    
End Function



Function afGetNotDeleteData()
'************************************************************************
'*  関数名      : Function afGetNotDeleteData
'*  機能概要    : 部署削除ﾌﾗｸﾞが１で選択が0のデータを抽出する(結果表示で使用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.8.17 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetNotDeleteData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [WM_店舗部署設定].[店舗CD] "
    xSql = xSql & "      ,[M_店舗].[店舗名称] "
    xSql = xSql & "      ,[WM_店舗部署設定].[部署CD] "
    xSql = xSql & "      ,[WM_店舗部署設定].[部署名称] "
    xSql = xSql & "      ,対象従業員.[社員CD] "
    xSql = xSql & "      ,対象従業員.[氏名] "
    xSql = xSql & "  FROM [WM_店舗部署設定] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_店舗] "
    xSql = xSql & "    ON [M_店舗].[企業CD] = [WM_店舗部署設定].[企業CD] "
    xSql = xSql & "   AND [M_店舗].[店舗CD] = [WM_店舗部署設定].[店舗CD] "
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,店舗CD "
    xSql = xSql & "     ,部署CD "
    xSql = xSql & "     ,社員CD"
    xSql = xSql & "     ,氏名 "
    xSql = xSql & "    FROM ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          M_社員.企業CD "
    xSql = xSql & "         ,M_社員.店舗CD AS 店舗CD "
    xSql = xSql & "         ,M_社員.部署CD AS 部署CD "
    xSql = xSql & "         ,M_社員.社員CD AS 社員CD "
    xSql = xSql & "         ,M_社員.氏名 AS 氏名 "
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
    xSql = xSql & "         ,M_社員.新店舗CD AS 店舗CD "
    xSql = xSql & "         ,M_社員.新部署CD AS 部署CD "
    xSql = xSql & "         ,M_社員.社員CD AS 社員CD "
    xSql = xSql & "         ,M_社員.氏名 AS 氏名 "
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
    xSql = xSql & "     ,店舗CD "
    xSql = xSql & "     ,部署CD "
    xSql = xSql & "     ,社員CD "
    xSql = xSql & "     ,氏名 "
    xSql = xSql & "  ) 対象従業員 "
    xSql = xSql & "    ON [WM_店舗部署設定].[企業CD] = 対象従業員.企業CD "
    xSql = xSql & "   AND [WM_店舗部署設定].[店舗CD] = 対象従業員.店舗CD "
    xSql = xSql & "   AND [WM_店舗部署設定].[部署CD] = 対象従業員.部署CD "
    xSql = xSql & " WHERE [WM_店舗部署設定].[SESSIONID]  = ? "
    xSql = xSql & "   AND [WM_店舗部署設定].[作成日時]   = ? "
    xSql = xSql & "   AND [WM_店舗部署設定].[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID , varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名   , varchar(20)

    xSql = xSql & "   AND 部署削除不可ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND 選択 = 0 "
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngNotDeleteDataCnt, aparrNotDeleteDataTbl, "afGetNotDeleteData(meisai_tenpo_busho_settei_updateAjax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrNotDeleteDataTbl
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGetNotDeleteData = True
    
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
    Dim xBushoCode
    Dim xIdx
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
        If CDbl(aplngBushoKanriTanni) = P_CON_BUSHOKANRI_KIGYO Then
            xMessage = xMessage & "<br/>※当設定を有効にするには、勤怠基本マスタ画面で「部署管理単位：店舗単位」に変更してください。<br/>"
            If aplngKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
                xMessage = xMessage & "<a href='../tmf590/default.asp'><img src='" & G_CON_IMG_BTN_FOR_KINTAI_KIHON_MASTER & "' id='imgJumpTMF590' class='img_button' alt='勤怠基本マスタ画面へ' title='勤怠基本マスタ画面へ'></a>"
            End If
        ElseIf aplngNotDeleteDataCnt > 0 Then
            '従業員マスタへ
            xMessage = xMessage & "<br/>"
            xMessage = xMessage & " <table class='forMessage'>"
            xMessage = xMessage & " <tr><td colspan='2'>"
            xMessage = xMessage & "※以下の部署は、従業員に紐づいているため選択を外すことができませんでした。"
            xMessage = xMessage & " </td></tr>"
            xMessage = xMessage & " <tr><td colspan='2'>"
            xMessage = xMessage & "<span style='padding-left:14px;'></span>" & aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_TENPO_CODE,0) & "：" & aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_TENPO_NAME,0)
            xMessage = xMessage & " </td></tr>"
            'ループで従業員を出していく
            xBushoCode = 0
            For xIdx = 0 to aplngNotDeleteDataCnt - 1
                If xBushoCode <> CDbl(aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_BUSHO_CODE,xIdx)) Then
                    xMessage = xMessage & " <tr><td colspan='2'>"
                    xMessage = xMessage & "<span style='padding-left:14px;'></span>" & aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_BUSHO_CODE,xIdx) & "：" & aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_BUSHO_NAME,xIdx)
                    xMessage = xMessage & " </td></tr>"
                End If
                xBushoCode = CDbl(aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_BUSHO_CODE,0))
                xMessage = xMessage & " <tr><td style='text-align:right; width:20%;'>"
                xMessage = xMessage & aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_SHAIN_CODE,xIdx) 
                xMessage = xMessage & " </td>"         
                xMessage = xMessage & " <td width='*'>"
                xMessage = xMessage & "：" & aparrNotDeleteDataTbl(P_CON_COL_NOT_DELETE_SHAIN_NAME,xIdx)
                xMessage = xMessage & " </td></tr>"
            Next
            xMessage = xMessage & "</table>"
    
            If aplngKintaiUseKubun = P_CON_KINTAI_USE_KUBUN_BEFORE_2018 Then
                xMessage = xMessage & "<a href='../tmf610/default.asp'><img src='" & G_CON_IMG_BTN_FOR_JUGYOIN_MASTER & "' id='imgJumpTMF610' class='img_button' alt='従業員マスタ画面へ' title='従業員マスタ画面へ'></a>"
            End If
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
