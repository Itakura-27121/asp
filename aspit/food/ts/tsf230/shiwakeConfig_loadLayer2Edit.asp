<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadLayer2Edit.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : shiwakeConfig_loadLayer2Edit.asp
'*  機能概要    : 売上・小口現金仕訳設定 設定編集レイヤ
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Const P_CON_METHOD_CREATE = 0
Const P_CON_METHOD_SHOW   = 1
Const P_CON_METHOD_INSERT = 2
Const P_CON_METHOD_UPDATE = 3
Const P_CON_METHOD_ERROR  = 99
Dim apintMethod
Dim aplngKigyoCode      '企業CD
Dim aplngTenpoCode      '店舗CD
Dim apstrTenpoName
Dim apintMeisaiKubun    '明細区分
Dim apstrMeisaiKubunName
Dim apintDataSource     '金券、クーポン釣有無の取得先
Dim apstrDataSourceName
Dim aplngSettingItem    '設定項目
Dim apstrSettingItemName
Dim apintOutputType
Dim aplngShokuchiCode
Dim apRequestDataMap
Dim aplngResultCode
Dim apstrResultMessage
Dim apTaxRateStandard   '標準税率
Dim apTaxRateReduced    '軽減税率
'借方項目
Dim aplngDebitKamokuCode    '科目CD
Dim apintDebitSubKamoku     '補助科目
Dim apstrDebitSubKamokuText '補助科目自由入力
Dim apintDebitBumon         '部門
Dim aplngDebitKaku          '課区
Dim apintDebitTaxKubun      '税区分
Dim apstrDebitTaxKubunName  '税区分名称
'貸方項目
Dim aplngCreditKamokuCode    '科目CD
Dim apintCreditSubKamoku     '補助科目
Dim apstrCreditSubKamokuText '補助科目自由入力
Dim apintCreditBumon         '部門
Dim aplngCreditKaku          '課区
Dim apintCreditTaxKubun      '税区分
Dim apstrCreditTaxKubunName  '税区分名称
'リスト
Dim apMeisaiKubunDBResult   '明細区分
Dim apUriageKubun1DBResult  '売上区分(現金)
Dim apUriageKubun2DBResult  '売上区分(クレジット)
Dim apUriageKubun3DBResult  '売上区分(金券)
Dim apUriageKubun4DBResult  '売上区分(クーポン釣有)
Dim apUriageKubun5DBResult  '売上区分(クーポン釣無)
Dim apUriageKubun6DBResult  '売上区分(掛売)
Dim apUriageKubun7DBResult  '売上区分(その他支払種別)
Dim apUriageTicket3DBResult  '売上チケット(金券)
Dim apUriageTicket4DBResult  '売上チケット(クーポン釣有)
Dim apUriageTicket5DBResult  '売上チケット(クーポン釣無)
Dim apSettingItem8DBResult  '小口現金科目(設定項目用)
Dim apKoguchiGenkinDBResult '小口現金科目(科目や課区用)
    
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
    apintMethod      = apRequestDataMap.GetInt("intMethod", P_CON_METHOD_CREATE)
    aplngKigyoCode   = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    aplngTenpoCode   = apRequestDataMap.GetLng("lngTenpoCode", 0)
    apintMeisaiKubun = apRequestDataMap.GetInt("intMeisaiKubun", 0)
    apintDataSource  = apRequestDataMap.GetInt("intDataSource", 0)
    aplngSettingItem = apRequestDataMap.GetLng("lngSettingItem", 0)
    If apintMethod = P_CON_METHOD_INSERT Or apintMethod = P_CON_METHOD_UPDATE Then
        apintOutputType          = apRequestDataMap.GetInt("intOutputType", 0)
        aplngShokuchiCode        = apRequestDataMap.GetLng("lngShokuchiCode", 0)
        aplngDebitKamokuCode     = apRequestDataMap.GetLng("lngDebitKamokuCode", 0)
        apintDebitSubKamoku      = apRequestDataMap.GetInt("intDebitSubKamoku", 0)
        apstrDebitSubKamokuText  = apRequestDataMap.GetStr("strDebitSubKamokuText")
        apintDebitBumon          = apRequestDataMap.GetInt("intDebitBumon", 0)
        aplngDebitKaku           = apRequestDataMap.GetLng("lngDebitKaku", 0)
        apintDebitTaxKubun       = apRequestDataMap.GetInt("intDebitTaxKubun", 0)
        apstrDebitTaxKubunName   = apRequestDataMap.GetStr("strDebitTaxKubunName")
        aplngCreditKamokuCode    = apRequestDataMap.GetLng("lngCreditKamokuCode", 0)
        apintCreditSubKamoku     = apRequestDataMap.GetInt("intCreditSubKamoku", 0)
        apstrCreditSubKamokuText = apRequestDataMap.GetStr("strCreditSubKamokuText")
        apintCreditBumon         = apRequestDataMap.GetInt("intCreditBumon", 0)
        aplngCreditKaku          = apRequestDataMap.GetLng("lngCreditKaku", 0)
        apintCreditTaxKubun      = apRequestDataMap.GetInt("intCreditTaxKubun", 0)
        apstrCreditTaxKubunName  = apRequestDataMap.GetStr("strCreditTaxKubunName")
    End If
    agstrLogName    = SESSION("PROCID")
    'agblnDebugMode  = True
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apstrResultMessage = ""
    If agblnDebugMode Then
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):apintMethod=" & apintMethod, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):aplngKigyoCode=" & aplngKigyoCode, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):aplngTenpoCode=" & aplngTenpoCode, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):apintMeisaiKubun=" & apintMeisaiKubun, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):apintDataSource=" & apintDataSource, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer2Edit.asp):aplngSettingItem=" & aplngSettingItem, "Debug", agstrLogName)
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apintMethod = P_CON_METHOD_INSERT Then
            '登録処理
            objConn.BeginTrans
            If afInsert() Then
                objConn.CommitTrans
            Else
                objConn.RollbackTrans
            End If
        ElseIf apintMethod = P_CON_METHOD_UPDATE Then
            '更新処理
            objConn.BeginTrans
            If afUpdate() Then
                objConn.CommitTrans
            Else
                objConn.RollbackTrans
            End If
        End If
        
        If apintMethod = P_CON_METHOD_CREATE Or apintMethod = P_CON_METHOD_SHOW Then
            '設定編集データ取得
            Call asLoadEdit()
        End If
        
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

Function afInsert()
'************************************************************************
'*  関数名      : Function afInsert()
'*  機能概要    : 登録処理
'*  引数        : 無し
'*  戻り値      : 処理成否
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xUpdateDate
Dim xSql
Dim xParameterList
Dim xDBResult

    
    afInsert = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(明細レコード重複チェック)
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [明細区分] = ?"
    xSql = xSql & " AND [金券クーポン釣有無の取得先] = ?"
    xSql = xSql & " AND [設定項目CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    Call xParameterList.AddInteger(apintMeisaiKubun)
    Call xParameterList.AddInteger(apintDataSource)
    Call xParameterList.AddNumeric(aplngSettingItem, 4, 0)
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'データあり・重複エラー
        apstrResultMessage = "既に登録されている設定項目です。<br>明細区分・金券クーポン釣有無の取得先・設定項目の組み合わせを変更してください。"
        apintMethod = P_CON_METHOD_CREATE
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '成功（データ無し）
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(ヘッダレコード存在チェック)
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_会計連携売上小口現金仕訳設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
    Case SQL_DATA_NONE
        '成功（データ無し）
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    xUpdateDate = cfSetDateTime()
    
    If xDBResult.Code = SQL_DATA_NONE Then
        'SQL文(ヘッダレコード登録)
        xSql = ""
        xSql = xSql & "INSERT INTO [M_会計連携売上小口現金仕訳設定] ("
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[売上データ出力時仕訳区分]"
        xSql = xSql & ",[諸口CD]"
        xSql = xSql & ",[ユーザID]"
        xSql = xSql & ",[更新日付]"
        xSql = xSql & ") VALUES ("
        xSql = xSql & " ?"  '<企業CD, numeric(8,0),>
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        xSql = xSql & ",?"  '<店舗CD, numeric(4,0),>
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
        xSql = xSql & ",?"  '<売上データ出力時仕訳区分, int,>
        Call xParameterList.AddInteger(apintOutputType)
        xSql = xSql & ",?"  '<諸口CD, numeric(4,0),>
        Call xParameterList.AddNumeric(aplngShokuchiCode, 4, 0)
        xSql = xSql & ",?"  '<ユーザID, varchar(8),>
        Call xParameterList.AddVarchar(SESSION("LogonID"), 8)
        xSql = xSql & ",?"  '<更新日付, varchar(19),>
        Call xParameterList.AddVarchar(xUpdateDate, 19)
        xSql = xSql & ")"
        'SQL実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Edit.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '成功
        Case Else
            'DBエラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            apstrResultMessage = MSG_ERR001
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    End If
    
    'SQL文(明細レコード登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [M_会計連携売上小口現金仕訳設定明細] ("
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[明細区分]"
    xSql = xSql & ",[金券クーポン釣有無の取得先]"
    xSql = xSql & ",[設定項目CD]"
    xSql = xSql & ",[借方_科目CD]"
    xSql = xSql & ",[借方_補助科目]"
    xSql = xSql & ",[借方_補助科目自由入力]"
    xSql = xSql & ",[借方_部門]"
    xSql = xSql & ",[借方_課区]"
    xSql = xSql & ",[借方_税区分]"
    xSql = xSql & ",[借方_税区分名称]"
    xSql = xSql & ",[貸方_科目CD]"
    xSql = xSql & ",[貸方_補助科目]"
    xSql = xSql & ",[貸方_補助科目自由入力]"
    xSql = xSql & ",[貸方_部門]"
    xSql = xSql & ",[貸方_課区]"
    xSql = xSql & ",[貸方_税区分]"
    xSql = xSql & ",[貸方_税区分名称]"
    xSql = xSql & ",[ユーザID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") VALUES ("
    xSql = xSql & " ?"  '<企業CD, numeric(8,0),>
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    xSql = xSql & ",?"  '<店舗CD, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    xSql = xSql & ",?"  '<明細区分, int,>
    Call xParameterList.AddInteger(apintMeisaiKubun)
    xSql = xSql & ",?"  '<金券クーポン釣有無の取得先, int,>
    Call xParameterList.AddInteger(apintDataSource)
    xSql = xSql & ",?"  '<設定項目CD, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngSettingItem, 4, 0)
    xSql = xSql & ",?"  '<借方_科目CD, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngDebitKamokuCode, 4, 0)
    xSql = xSql & ",?"  '<借方_補助科目, int,>
    Call xParameterList.AddInteger(apintDebitSubKamoku)
    xSql = xSql & ",?"  '<借方_補助科目自由入力, nvarchar(40),>
    Call xParameterList.AddVarchar(apstrDebitSubKamokuText, 40)
    xSql = xSql & ",?"  '<借方_部門, int,>
    Call xParameterList.AddInteger(apintDebitBumon)
    xSql = xSql & ",?"  '<借方_課区, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngDebitKaku, 4, 0)
    xSql = xSql & ",?"  '<借方_税区分, int,>
    Call xParameterList.AddInteger(apintDebitTaxKubun)
    xSql = xSql & ",?"  '<借方_税区分名称, nvarchar(20),>
    Call xParameterList.AddVarchar(apstrDebitTaxKubunName, 20)
    xSql = xSql & ",?"  '<貸方_科目CD, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngCreditKamokuCode, 4, 0)
    xSql = xSql & ",?"  '<貸方_補助科目, int,>
    Call xParameterList.AddInteger(apintCreditSubKamoku)
    xSql = xSql & ",?"  '<貸方_補助科目自由入力, nvarchar(40),>
    Call xParameterList.AddVarchar(apstrCreditSubKamokuText, 40)
    xSql = xSql & ",?"  '<貸方_部門, int,>
    Call xParameterList.AddInteger(apintCreditBumon)
    xSql = xSql & ",?"  '<貸方_課区, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngCreditKaku, 4, 0)
    xSql = xSql & ",?"  '<貸方_税区分, int,>
    Call xParameterList.AddInteger(apintCreditTaxKubun)
    xSql = xSql & ",?"  '<貸方_税区分名称, nvarchar(20),>
    Call xParameterList.AddVarchar(apstrCreditTaxKubunName, 20)
    xSql = xSql & ",?"  '<ユーザID, varchar(8),>
    Call xParameterList.AddVarchar(SESSION("LogonID"), 8)
    xSql = xSql & ",?"  '<更新日付, varchar(19),>
    Call xParameterList.AddVarchar(xUpdateDate, 19)
    xSql = xSql & ")"
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsert = True
    apstrResultMessage = MSG_INF001
    
End Function

Function afUpdate()
'************************************************************************
'*  関数名      : Function afUpdate()
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  戻り値      : 処理成否
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
    
    afUpdate = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "UPDATE [M_会計連携売上小口現金仕訳設定明細] SET"
    xSql = xSql & " [借方_科目CD] = ?"           '<借方_科目CD, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngDebitKamokuCode, 4, 0)
    xSql = xSql & ",[借方_補助科目] = ?"         '<借方_補助科目, int,>
    Call xParameterList.AddInteger(apintDebitSubKamoku)
    xSql = xSql & ",[借方_補助科目自由入力] = ?" '<借方_補助科目自由入力, nvarchar(40),>
    Call xParameterList.AddVarchar(apstrDebitSubKamokuText, 40)
    xSql = xSql & ",[借方_部門] = ?"             '<借方_部門, int,>
    Call xParameterList.AddInteger(apintDebitBumon)
    xSql = xSql & ",[借方_課区] = ?"             '<借方_課区, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngDebitKaku, 4, 0)
    xSql = xSql & ",[借方_税区分] = ?"           '<借方_税区分, int,>
    Call xParameterList.AddInteger(apintDebitTaxKubun)
    xSql = xSql & ",[借方_税区分名称] = ?"       '<借方_税区分名称, nvarchar(20),>
    Call xParameterList.AddVarchar(apstrDebitTaxKubunName, 20)
    xSql = xSql & ",[貸方_科目CD] = ?"           '<貸方_科目CD, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngCreditKamokuCode, 4, 0)
    xSql = xSql & ",[貸方_補助科目] = ?"         '<貸方_補助科目, int,>
    Call xParameterList.AddInteger(apintCreditSubKamoku)
    xSql = xSql & ",[貸方_補助科目自由入力] = ?" '<貸方_補助科目自由入力, nvarchar(40),>
    Call xParameterList.AddVarchar(apstrCreditSubKamokuText, 40)
    xSql = xSql & ",[貸方_部門] = ?"             '<貸方_部門, int,>
    Call xParameterList.AddInteger(apintCreditBumon)
    xSql = xSql & ",[貸方_課区] = ?"             '<貸方_課区, numeric(4,0),>
    Call xParameterList.AddNumeric(aplngCreditKaku, 4, 0)
    xSql = xSql & ",[貸方_税区分] = ?"           '<貸方_税区分, int,>
    Call xParameterList.AddInteger(apintCreditTaxKubun)
    xSql = xSql & ",[貸方_税区分名称] = ?"       '<貸方_税区分名称, nvarchar(20),>
    Call xParameterList.AddVarchar(apstrCreditTaxKubunName, 20)
    xSql = xSql & ",[ユーザID] = ?"              '<ユーザID, varchar(8),>
    Call xParameterList.AddVarchar(SESSION("LogonID"), 8)
    xSql = xSql & ",[更新日付] = ?"              '<更新日付, varchar(19),>
    Call xParameterList.AddVarchar(cfSetDateTime(), 19)
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [明細区分] = ?"
    xSql = xSql & " AND [金券クーポン釣有無の取得先] = ?"
    xSql = xSql & " AND [設定項目CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    Call xParameterList.AddInteger(apintMeisaiKubun)
    Call xParameterList.AddInteger(apintDataSource)
    Call xParameterList.AddNumeric(aplngSettingItem, 4, 0)
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdate(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功
        If xDBResult.RecordCnt = 0 Then
            apstrResultMessage = MSG_INF023
            Set xParameterList = Nothing
            Exit Function
        End If
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdate = True
    apstrResultMessage = MSG_INF003
    
End Function

Sub asLoadEdit()
'************************************************************************
'*  関数名      : Sub asLoadEdit()
'*  機能概要    : 設定編集データ取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xIdx
    
    Set xParameterList = New ParameterList
    
    'SQL文(税率取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CONVERT(float, CASE WHEN [新消費税開始日] <= CONVERT(varchar, GETDATE(), 111) THEN [新消費税率] ELSE [旧消費税率] END) AS 標準税率"
    xSql = xSql & ",CONVERT(float, CASE WHEN [新消費税開始日] <= CONVERT(varchar, GETDATE(), 111) THEN [新軽減税率] ELSE [旧軽減税率] END) AS 軽減税率"
    xSql = xSql & " FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ID] = 1"
    
    'SQL実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
        apTaxRateStandard = CStr(xDBResult.RecordTbl(0, 0))
        apTaxRateReduced = CStr(xDBResult.RecordTbl(1, 0))
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Sub
    End Select
    xParameterList.Clear()
    
    If aplngTenpoCode = 0 Then
        apstrTenpoName = "企業基本設定"
    Else
        'SQL文(店舗名取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [店舗名称]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
        
        'SQL実行
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '成功（データあり）
            apstrTenpoName = CStr(xDBResult.FirstData)
        Case Else
            'DBエラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            apstrResultMessage = MSG_ERR001
            Set xParameterList = Nothing
            Exit Sub
        End Select
        xParameterList.Clear()
    End If
    
    If apintMethod = P_CON_METHOD_CREATE Then
        '暫定の初期化
        apintMeisaiKubun = 1
        apintDataSource  = 0
        aplngSettingItem = 0
        aplngDebitKamokuCode    = 0
        apintDebitSubKamoku     = 0
        apstrDebitSubKamokuText = ""
        apintDebitBumon         = 1
        aplngDebitKaku          = 0
        apintDebitTaxKubun      = 0
        apstrDebitTaxKubunName  = ""
        aplngCreditKamokuCode    = 0
        apintCreditSubKamoku     = 0
        apstrCreditSubKamokuText = ""
        apintCreditBumon         = 1
        aplngCreditKaku          = 0
        apintCreditTaxKubun      = 0
        apstrCreditTaxKubunName  = ""
    Else
        'SQL文(明細情報取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " CASE [明細区分]"
        xSql = xSql & " WHEN 1 THEN '現金'"
        xSql = xSql & " WHEN 2 THEN 'クレジット'"
        xSql = xSql & " WHEN 3 THEN '金券'"
        xSql = xSql & " WHEN 4 THEN 'クーポン釣有'"
        xSql = xSql & " WHEN 5 THEN 'クーポン釣無'"
        xSql = xSql & " WHEN 6 THEN '掛売'"
        xSql = xSql & " WHEN 7 THEN 'その他支払種別'"
        xSql = xSql & " WHEN 8 THEN '小口現金科目'"
        xSql = xSql & " WHEN 9 THEN '現金過不足'"
        xSql = xSql & " END AS 明細区分名"              '0
        xSql = xSql & ",CASE WHEN [明細区分] = 3 OR [明細区分] = 4 OR [明細区分] = 5"
        xSql = xSql & " THEN CASE [金券クーポン釣有無の取得先] WHEN 1 THEN 'チケット' ELSE '支払明細' END"
        xSql = xSql & " ELSE ''"
        xSql = xSql & " END AS 取得先名"                '1
        xSql = xSql & ",CASE WHEN [明細区分] = 9"
        xSql = xSql & " THEN '現金過不足'"
        xSql = xSql & " WHEN [明細区分] = 8"
        xSql = xSql & " THEN "
        xSql = xSql & "(SELECT [科目名称] FROM [M_小口現金科目] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_小口現金科目].[企業CD] = [M_会計連携売上小口現金仕訳設定明細].[企業CD]"
        xSql = xSql & " AND [M_小口現金科目].[科目CD] = [M_会計連携売上小口現金仕訳設定明細].[設定項目CD]"
        xSql = xSql & ")"
        xSql = xSql & " WHEN ([明細区分] = 3 OR [明細区分] = 4 OR [明細区分] = 5) AND [金券クーポン釣有無の取得先] = 1"
        xSql = xSql & " THEN "
        xSql = xSql & "(SELECT [名称] FROM [M_売上ﾁｹｯﾄ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_売上ﾁｹｯﾄ].[企業CD] = [M_会計連携売上小口現金仕訳設定明細].[企業CD]"
        xSql = xSql & " AND [M_売上ﾁｹｯﾄ].[ﾁｹｯﾄCD] = [M_会計連携売上小口現金仕訳設定明細].[設定項目CD]"
        xSql = xSql & ")"
        xSql = xSql & " ELSE ISNULL((SELECT [支払項目名] FROM [M_売上区分] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_売上区分].[企業CD] = [M_会計連携売上小口現金仕訳設定明細].[企業CD]"
        xSql = xSql & " AND [M_売上区分].[店舗CD] = [M_会計連携売上小口現金仕訳設定明細].[店舗CD]"
        xSql = xSql & " AND [M_売上区分].[売上区分CD] = [M_会計連携売上小口現金仕訳設定明細].[設定項目CD]"
        xSql = xSql & "), ISNULL((SELECT [支払項目名] FROM [M_売上区分2] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_売上区分2].[企業CD] = [M_会計連携売上小口現金仕訳設定明細].[企業CD]"
        xSql = xSql & " AND [M_売上区分2].[店舗CD] = [M_会計連携売上小口現金仕訳設定明細].[店舗CD]"
        xSql = xSql & " AND [M_売上区分2].[売上区分CD] = [M_会計連携売上小口現金仕訳設定明細].[設定項目CD]"
        xSql = xSql & "), ISNULL((SELECT [支払項目名] FROM [M_売上区分] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_売上区分].[企業CD] = [M_会計連携売上小口現金仕訳設定明細].[企業CD]"
        xSql = xSql & " AND [M_売上区分].[店舗CD] = 0"
        xSql = xSql & " AND [M_売上区分].[売上区分CD] = [M_会計連携売上小口現金仕訳設定明細].[設定項目CD]"
        xSql = xSql & "), ISNULL((SELECT [支払項目名] FROM [M_売上区分2] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_売上区分2].[企業CD] = [M_会計連携売上小口現金仕訳設定明細].[企業CD]"
        xSql = xSql & " AND [M_売上区分2].[店舗CD] = 0"
        xSql = xSql & " AND [M_売上区分2].[売上区分CD] = [M_会計連携売上小口現金仕訳設定明細].[設定項目CD]"
        xSql = xSql & "), ''))))"
        xSql = xSql & " END AS 設定項目名"              '2
        xSql = xSql & ",[借方_科目CD]"                  '3
        xSql = xSql & ",[借方_補助科目]"                '4
        xSql = xSql & ",[借方_補助科目自由入力]"        '5
        xSql = xSql & ",[借方_部門]"                    '6
        xSql = xSql & ",[借方_課区]"                    '7
        xSql = xSql & ",[借方_税区分]"                  '8
        xSql = xSql & ",[借方_税区分名称]"              '9
        xSql = xSql & ",[貸方_科目CD]"                  '10
        xSql = xSql & ",[貸方_補助科目]"                '11
        xSql = xSql & ",[貸方_補助科目自由入力]"        '12
        xSql = xSql & ",[貸方_部門]"                    '13
        xSql = xSql & ",[貸方_課区]"                    '14
        xSql = xSql & ",[貸方_税区分]"                  '15
        xSql = xSql & ",[貸方_税区分名称]"              '16
        xSql = xSql & " FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [明細区分] = ?"
        xSql = xSql & " AND [金券クーポン釣有無の取得先] = ?"
        xSql = xSql & " AND [設定項目CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
        Call xParameterList.AddInteger(apintMeisaiKubun)
        Call xParameterList.AddInteger(apintDataSource)
        Call xParameterList.AddNumeric(aplngSettingItem, 4, 0)
        
        'SQL実行
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '成功（データあり）
            apstrMeisaiKubunName = CStr(xDBResult.RecordTbl(0, 0))
            apstrDataSourceName  = CStr(xDBResult.RecordTbl(1, 0))
            apstrSettingItemName = CStr(xDBResult.RecordTbl(2, 0))
            aplngDebitKamokuCode    = CLng(xDBResult.RecordTbl(3, 0))
            apintDebitSubKamoku     = CInt(xDBResult.RecordTbl(4, 0))
            apstrDebitSubKamokuText = CStr(xDBResult.RecordTbl(5, 0))
            apintDebitBumon         = CInt(xDBResult.RecordTbl(6, 0))
            aplngDebitKaku          = CLng(xDBResult.RecordTbl(7, 0))
            apintDebitTaxKubun      = CInt(xDBResult.RecordTbl(8, 0))
            apstrDebitTaxKubunName  = CStr(xDBResult.RecordTbl(9, 0))
            aplngCreditKamokuCode    = CLng(xDBResult.RecordTbl(10, 0))
            apintCreditSubKamoku     = CInt(xDBResult.RecordTbl(11, 0))
            apstrCreditSubKamokuText = CStr(xDBResult.RecordTbl(12, 0))
            apintCreditBumon         = CInt(xDBResult.RecordTbl(13, 0))
            aplngCreditKaku          = CLng(xDBResult.RecordTbl(14, 0))
            apintCreditTaxKubun      = CInt(xDBResult.RecordTbl(15, 0))
            apstrCreditTaxKubunName  = CStr(xDBResult.RecordTbl(16, 0))
        Case SQL_DATA_NONE
            'データ無し
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
            apstrResultMessage = MSG_ERR002
            Set xParameterList = Nothing
            Exit Sub
        Case Else
            'DBエラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            apstrResultMessage = MSG_ERR001
            Set xParameterList = Nothing
            Exit Sub
        End Select
        xParameterList.Clear()
    End If
    
    If apintMethod = P_CON_METHOD_CREATE Then
        'SQL文(明細区分リスト取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " TMP.値"
        xSql = xSql & ",TMP.名称"
        xSql = xSql & " FROM (SELECT 1 AS 値, '現金' AS 名称"
        xSql = xSql & " UNION ALL SELECT 2 AS 値, 'クレジット' AS 名称"
        xSql = xSql & " UNION ALL SELECT 3 AS 値, '金券' AS 名称"
        xSql = xSql & " UNION ALL SELECT 4 AS 値, 'クーポン釣有' AS 名称"
        xSql = xSql & " UNION ALL SELECT 5 AS 値, 'クーポン釣無' AS 名称"
        xSql = xSql & " UNION ALL SELECT 6 AS 値, '掛売' AS 名称"
        xSql = xSql & " UNION ALL SELECT 7 AS 値, 'その他支払種別' AS 名称"
        xSql = xSql & " UNION ALL SELECT 8 AS 値, '小口現金科目' AS 名称"
        xSql = xSql & " UNION ALL SELECT 9 AS 値, '現金過不足' AS 名称"
        xSql = xSql & ") AS TMP"
        xSql = xSql & " WHERE NOT EXISTS ("
        xSql = xSql & "SELECT * FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [明細区分] IN (1, 9)"
        xSql = xSql & " AND [明細区分] = TMP.値"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
        
        'SQL実行
        Set apMeisaiKubunDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
        Select Case apMeisaiKubunDBResult.Code
        Case SQL_SUCCESS
            '成功（データあり）
        Case SQL_DATA_NONE
            'データ無し
        Case Else
            'DBエラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            apstrResultMessage = MSG_ERR001
            Set xParameterList = Nothing
            Exit Sub
        End Select
        xParameterList.Clear()
        
        'SQL文(売上区分リスト取得)
        For xIdx = 0 To 6
            xSql = ""
            xSql = xSql & "SELECT"
            xSql = xSql & " TMP.[売上区分CD]"
            xSql = xSql & ",ISNULL(売上区分1.[支払項目名], ISNULL(売上区分2.[支払項目名], ISNULL(売上区分3.[支払項目名], 売上区分4.[支払項目名]))) AS 名称"
            xSql = xSql & " FROM ("
            xSql = xSql & "SELECT"
            xSql = xSql & " [売上区分CD]"
            xSql = xSql & " FROM [M_売上区分] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [売上区分] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            xSql = xSql & " UNION"
            xSql = xSql & " SELECT"
            xSql = xSql & " [売上区分CD]"
            xSql = xSql & " FROM [M_売上区分2] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [売上区分] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            xSql = xSql & " UNION"
            xSql = xSql & " SELECT"
            xSql = xSql & " [売上区分CD]"
            xSql = xSql & " FROM [M_売上区分] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = 0"
            xSql = xSql & " AND [売上区分] = ?"
            xSql = xSql & " AND NOT EXISTS (SELECT * FROM [M_売上区分] AS TMP WHERE TMP.[企業CD] = [M_売上区分].[企業CD] AND TMP.[店舗CD] = ?)"
            xSql = xSql & " AND NOT EXISTS (SELECT * FROM [M_売上区分2] AS TMP WHERE TMP.[企業CD] = [M_売上区分].[企業CD] AND TMP.[店舗CD] = ?)"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            xSql = xSql & " UNION"
            xSql = xSql & " SELECT"
            xSql = xSql & " [売上区分CD]"
            xSql = xSql & " FROM [M_売上区分2] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = 0"
            xSql = xSql & " AND [売上区分] = ?"
            xSql = xSql & " AND NOT EXISTS (SELECT * FROM [M_売上区分] AS TMP WHERE TMP.[企業CD] = [M_売上区分2].[企業CD] AND TMP.[店舗CD] = ?)"
            xSql = xSql & " AND NOT EXISTS (SELECT * FROM [M_売上区分2] AS TMP WHERE TMP.[企業CD] = [M_売上区分2].[企業CD] AND TMP.[店舗CD] = ?)"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            xSql = xSql & ") AS TMP"
            xSql = xSql & " LEFT JOIN [M_売上区分] AS 売上区分1 WITH(NOLOCK)"
            xSql = xSql & " ON 売上区分1.[企業CD] = ?"
            xSql = xSql & " AND 売上区分1.[店舗CD] = ?"
            xSql = xSql & " AND 売上区分1.[売上区分CD] = TMP.[売上区分CD]"
            xSql = xSql & " AND 売上区分1.[売上区分] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            xSql = xSql & " LEFT JOIN [M_売上区分2] AS 売上区分2 WITH(NOLOCK)"
            xSql = xSql & " ON 売上区分2.[企業CD] = ?"
            xSql = xSql & " AND 売上区分2.[店舗CD] = ?"
            xSql = xSql & " AND 売上区分2.[売上区分CD] = TMP.[売上区分CD]"
            xSql = xSql & " AND 売上区分2.[売上区分] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            xSql = xSql & " LEFT JOIN [M_売上区分] AS 売上区分3 WITH(NOLOCK)"
            xSql = xSql & " ON 売上区分3.[企業CD] = ?"
            xSql = xSql & " AND 売上区分3.[店舗CD] = 0"
            xSql = xSql & " AND 売上区分3.[売上区分CD] = TMP.[売上区分CD]"
            xSql = xSql & " AND 売上区分3.[売上区分] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            xSql = xSql & " LEFT JOIN [M_売上区分2] AS 売上区分4 WITH(NOLOCK)"
            xSql = xSql & " ON 売上区分4.[企業CD] = ?"
            xSql = xSql & " AND 売上区分4.[店舗CD] = 0"
            xSql = xSql & " AND 売上区分4.[売上区分CD] = TMP.[売上区分CD]"
            xSql = xSql & " AND 売上区分4.[売上区分] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(xIdx, 1, 0)
            xSql = xSql & " WHERE NOT EXISTS ("
            xSql = xSql & "SELECT * FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [明細区分] = ?"
            xSql = xSql & " AND [金券クーポン釣有無の取得先] = 0"
            xSql = xSql & " AND [設定項目CD] = TMP.[売上区分CD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddInteger(xIdx + 1)
            
            'SQL実行
            Select Case xIdx
            Case 0  '0:現金
                Set apUriageKubun1DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageKubun1DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 1  '1:ｸﾚｼﾞｯﾄ
                Set apUriageKubun2DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageKubun2DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 2  '2:金券
                Set apUriageKubun3DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageKubun3DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 3  '3:ｸｰﾎﾟﾝ売上釣銭有
                Set apUriageKubun4DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageKubun4DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 4  '4:ｸｰﾎﾟﾝ売上釣銭無
                Set apUriageKubun5DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageKubun5DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 5  '5:掛売
                Set apUriageKubun6DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageKubun6DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 6  '6:その他
                Set apUriageKubun7DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageKubun7DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            End Select
            xParameterList.Clear()
        Next
        
        'SQL文(売上チケットリスト取得)
        For xIdx = 0 To 2
            xSql = ""
            xSql = xSql & "SELECT"
            xSql = xSql & " [ﾁｹｯﾄCD]"
            xSql = xSql & ",[名称]"
            xSql = xSql & " FROM [M_売上ﾁｹｯﾄ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Select Case xIdx
            Case 0  '金券
                xSql = xSql & " AND [ﾁｹｯﾄ区分] IN (0, 3)"
            Case 1  'クーポン釣有
                xSql = xSql & " AND [ﾁｹｯﾄ区分] = 2"
            Case 2  'クーポン釣無
                xSql = xSql & " AND [ﾁｹｯﾄ区分] = 1"
            End Select
            xSql = xSql & " AND NOT EXISTS ("
            xSql = xSql & "SELECT * FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [明細区分] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddInteger(xIdx + 3)
            xSql = xSql & " AND [金券クーポン釣有無の取得先] = 1"
            xSql = xSql & " AND [設定項目CD] = [M_売上ﾁｹｯﾄ].[ﾁｹｯﾄCD]"
            xSql = xSql & ")"
            xSql = xSql & " ORDER BY"
            xSql = xSql & " [ﾁｹｯﾄCD]"
            
            'SQL実行
            Select Case xIdx
            Case 0  '金券
                Set apUriageTicket3DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageTicket3DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 1  'クーポン釣有
                Set apUriageTicket4DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageTicket4DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            Case 2  'クーポン釣無
                Set apUriageTicket5DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
                Select Case apUriageTicket5DBResult.Code
                Case SQL_SUCCESS
                    '成功（データあり）
                Case SQL_DATA_NONE
                    'データ無し
                Case Else
                    'DBエラー
                    aplngResultCode = G_CON_RESULT_CODE_NG
                    apstrResultMessage = MSG_ERR001
                    Set xParameterList = Nothing
                    Exit Sub
                End Select
            End Select
            
            xParameterList.Clear()
        Next
        
        'SQL文(小口現金科目リスト取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [科目CD]"
        xSql = xSql & ",[科目名称]"
        xSql = xSql & " FROM [M_小口現金科目] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        xSql = xSql & " AND NOT EXISTS ("
        xSql = xSql & "SELECT * FROM [M_会計連携売上小口現金仕訳設定明細] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [明細区分] = 8"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
        xSql = xSql & " AND [設定項目CD] = [M_小口現金科目].[科目CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [科目CD]"
        
        'SQL実行
        Set apSettingItem8DBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
        Select Case apSettingItem8DBResult.Code
        Case SQL_SUCCESS
            '成功（データあり）
        Case SQL_DATA_NONE
            'データ無し
        Case Else
            'DBエラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            apstrResultMessage = MSG_ERR001
            Set xParameterList = Nothing
            Exit Sub
        End Select
        
        xParameterList.Clear()
    End If
    
    'SQL文(小口現金科目リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & " FROM [M_小口現金科目] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [科目CD]"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    
    'SQL実行
    Set apKoguchiGenkinDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer2Edit.asp)")
    Select Case apKoguchiGenkinDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
    Case SQL_DATA_NONE
        'データ無し
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Sub
    End Select
    Set xParameterList = Nothing

End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xDataSourceDisabled
Dim xSettingItemDisplay(12)
Dim xSettingItem2Display
Dim xSettingItem3Display
Dim xSettingItem4Display
Dim xSettingItem5Display
Dim xSubKamokuTbl(3)
Dim xBumonTbl(1)
Dim xTaxKubun(3)
Dim xTaxKubunName(3)
Dim xSelected
Dim xIdx
    '金券クーポン釣有無の取得先
    Select Case apintMeisaiKubun
    Case 3,4,5
        xDataSourceDisabled = ""
    Case Else
        xDataSourceDisabled = "disabled=""disabled"" "
    End Select
    '設定項目
    For xIdx = 0 To 12
        xSettingItemDisplay(xIdx) = "display:none"
    Next
    Select Case apintMeisaiKubun
    Case 3,4,5
        If apintDataSource = 1 Then
            xSettingItemDisplay(apintMeisaiKubun + 7) = "display:inline-block"
        Else
            xSettingItemDisplay(apintMeisaiKubun) = "display:inline-block"
        End If
    Case Else
        xSettingItemDisplay(apintMeisaiKubun) = "display:inline-block"
    End Select
    '補助科目：0:空、1:自由入力、2:店舗名称、3:店舗名称 + 自由入力
    xSubKamokuTbl(0) = "空"
    xSubKamokuTbl(1) = "自由入力"
    xSubKamokuTbl(2) = "店舗名称"
    xSubKamokuTbl(3) = "店舗名称 + 自由入力"
    '部門：0:空、1:店舗名称
    xBumonTbl(0) = "空"
    xBumonTbl(1) = "店舗名称"
    '税区分：0:空、1:対象外、2:標準税率、3:軽減税率
    xTaxKubun(0) = "空"
    xTaxKubun(1) = "対象外"
    xTaxKubun(2) = apTaxRateStandard & "%"
    xTaxKubun(3) = apTaxRateReduced & "%(軽)"
    xTaxKubunName(0) = ""
    xTaxKubunName(1) = "対象外"
    xTaxKubunName(2) = "課税" & apTaxRateStandard & "%"
    xTaxKubunName(3) = "課税" & apTaxRateReduced & "%"
    
    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="common_search_div_title">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    <div style="float: left;">売上・小口現金仕訳設定（明細）</div>
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopupAtLevel(2);" />
    <div style="clear:both;"></div>
</div>
<div id="divShiwakeConfigLayer2EditMessageBlock" style="margin-top:20px; margin-bottom:20px;<%= cfIIf(apstrResultMessage = "", "display:none;", "") %>">
    <div class="forMessage" id="divShiwakeConfigLayer2EditMessage"><%= apstrResultMessage %></div>
</div>
<input type="hidden" id="hidShiwakeConfigLayer2Edit_Method" value="<%= apintMethod %>">
<input type="hidden" id="hidShiwakeConfigLayer2Edit_ResultCode" value="<%= aplngResultCode %>">
<% If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL And (apintMethod = P_CON_METHOD_CREATE Or apintMethod = P_CON_METHOD_SHOW) Then %>
<div id="divShiwakeConfigLayer2EditGridContainer">
    <input type="hidden" id="hidShiwakeConfigLayer2Edit_TenpoCode" value="<%= aplngTenpoCode %>">
    <div id="divShiwakeConfigLayer2EditDescription">
        <div style="text-align: center">
            <input type="button" id="btnShiwakeConfigLayer2EditDescription" onclick="toggleDescription()" value="項目説明">
        </div>
        <div id="divShiwakeConfigLayer2EditDescriptionContent" style="display: none;">
            <% Call asCreateHtml_DescriptionContent() %>
        </div>
    </div>
    <div id="divShiwakeConfigLayer2EditBaseSetting">
        <table>
        <tr><td class="cell_header cell_left"><% cwStr(apstrTenpoName) %></td></tr>
        </table>
        <table class="tbl_shadow tbl_border">
        <tbody>
            <tr>
                <td class="cell_header cell_left">
                    明細区分
                </td>
                <td class="cell_field cell_left">
                <% If apintMethod = P_CON_METHOD_CREATE Then %>
                    <select id="selShiwakeConfigLayer2Edit_MeisaiKubun" class="sel_100per" onchange="asOnChangeMeisaiKubun()">
                    <% For xIdx = 0 To UBound(apMeisaiKubunDBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apMeisaiKubunDBResult.RecordTbl(0, xIdx)) %>" <% cwStr(cfCompareToSelected(apintMeisaiKubun, apMeisaiKubunDBResult.RecordTbl(0, xIdx))) %>>
                            <% cwStr(apMeisaiKubunDBResult.RecordTbl(1, xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                <% Else %>
                    <%= apstrMeisaiKubunName %>
                    <input type="hidden" id="hidShiwakeConfigLayer2Edit_MeisaiKubun" value="<%= apintMeisaiKubun %>" />
                <% End If %>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    金券、クーポン釣<br>有無の取得先
                </td>
                <td class="cell_field cell_left" id="tdShiwakeConfigLayer2Edit_DataSource">
                <% If apintMethod = P_CON_METHOD_CREATE Then %>
                    <label for="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>">
                        <input type="radio" name="rdoDataSource" id="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>"
                         value="<% cwStr(P_CON_DATA_SOURCE_MEISAI) %>" <%= xDataSourceDisabled %>
                         <%= cfCompareToChecked(apintDataSource, P_CON_DATA_SOURCE_MEISAI) %>
                         onchange="asOnChangeDataSource()" />支払明細
                    </label>
                    <label for="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_TICKET) %>">
                        <input type="radio" name="rdoDataSource" id="rdoDataSource_<% cwStr(P_CON_DATA_SOURCE_TICKET) %>"
                         value="<% cwStr(P_CON_DATA_SOURCE_TICKET) %>" <%= xDataSourceDisabled %>
                         <%= cfCompareToChecked(apintDataSource, P_CON_DATA_SOURCE_TICKET) %>
                         onchange="asOnChangeDataSource()" />チケット
                    </label>
                <% Else %>
                    <%= apstrDataSourceName %>
                    <input type="hidden" id="hidShiwakeConfigLayer2Edit_DataSource" value="<%= apintDataSource %>" />
                <% End If %>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    設定項目
                </td>
                <td class="cell_field cell_left" id="tdShiwakeConfigLayer2Edit_SettingItem">
                <% If apintMethod = P_CON_METHOD_CREATE Then %>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem1" class="sel_100per setting-item" style="<%= xSettingItemDisplay(1) %>">
                    <% If apUriageKubun1DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageKubun1DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageKubun1DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageKubun1DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem2" class="sel_100per setting-item" style="<%= xSettingItemDisplay(2) %>">
                    <% If apUriageKubun2DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageKubun2DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageKubun2DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageKubun2DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem3" class="sel_100per setting-item" style="<%= xSettingItemDisplay(3) %>">
                    <% If apUriageKubun3DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageKubun3DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageKubun3DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageKubun3DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem4" class="sel_100per setting-item" style="<%= xSettingItemDisplay(4) %>">
                    <% If apUriageKubun4DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageKubun4DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageKubun4DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageKubun4DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem5" class="sel_100per setting-item" style="<%= xSettingItemDisplay(5) %>">
                    <% If apUriageKubun5DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageKubun5DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageKubun5DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageKubun5DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem6" class="sel_100per setting-item" style="<%= xSettingItemDisplay(6) %>">
                    <% If apUriageKubun6DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageKubun6DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageKubun6DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageKubun6DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem7" class="sel_100per setting-item" style="<%= xSettingItemDisplay(7) %>">
                    <% If apUriageKubun7DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageKubun7DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageKubun7DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageKubun7DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem8" class="sel_100per setting-item" style="<%= xSettingItemDisplay(8) %>"
                     onchange="asOnChangeSettingItem8()">
                    <% If apSettingItem8DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apSettingItem8DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apSettingItem8DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apSettingItem8DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <span id="spanShiwakeConfigLayer2Edit_SettingItem9" class="setting-item" style="<%= xSettingItemDisplay(9) %>">現金過不足</span>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem10" class="sel_100per setting-item" style="<%= xSettingItemDisplay(10) %>">
                    <% If apUriageTicket3DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageTicket3DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageTicket3DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageTicket3DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem11" class="sel_100per setting-item" style="<%= xSettingItemDisplay(11) %>">
                    <% If apUriageTicket4DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageTicket4DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageTicket4DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageTicket4DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <select id="selShiwakeConfigLayer2Edit_SettingItem12" class="sel_100per setting-item" style="<%= xSettingItemDisplay(12) %>">
                    <% If apUriageTicket5DBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apUriageTicket5DBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apUriageTicket5DBResult.RecordTbl(0, xIdx)) %>"><% cwStr(apUriageTicket5DBResult.RecordTbl(1, xIdx)) %></option>
                    <%  Next %>
                    <% End If %>
                    </select>
                <% Else %>
                    <% cwStr(apstrSettingItemName) %>
                    <input type="hidden" id="hidShiwakeConfigLayer2Edit_SettingItem" value="<%= aplngSettingItem %>" />
                <% End If %>
                </td>
            </tr>
        </tbody>
        </table>
    </div>
    <div id="divShiwakeConfigLayer2EditDebitArea">
        <table>
        <tr><td class="cell_header cell_center">借方</td></tr>
        </table>
        <table class="tbl_shadow tbl_border">
        <tbody>
            <tr>
                <td class="cell_header cell_left">
                    科目
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_DebitKamoku" class="sel_100per" style="<%= cfIIf(apintMeisaiKubun = 8, "display:none", "") %>">
                    <% If apKoguchiGenkinDBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apKoguchiGenkinDBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apKoguchiGenkinDBResult.RecordTbl(0, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDebitKamokuCode, apKoguchiGenkinDBResult.RecordTbl(0, xIdx))) %>>
                            <% cwStr(apKoguchiGenkinDBResult.RecordTbl(1, xIdx)) %>
                        </option>
                    <%  Next %>
                    <% End If %>
                    </select>
                    <span id="spanShiwakeConfigLayer2Edit_DebitKamoku" style="<%= cfIIf(apintMeisaiKubun = 8, "", "display:none") %>"><% cwStr(cfIIf(apintMethod = P_CON_METHOD_SHOW And apintMeisaiKubun = 8, apstrSettingItemName, "")) %></span>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_DebitSubKamoku" class="sel_100per" onchange="asOnChangeDebitSubKamoku()">
                    <% For xIdx = 0 To UBound(xSubKamokuTbl) %>
                        <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(apintDebitSubKamoku, xIdx)) %>>
                            <% cwStr(xSubKamokuTbl(xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目<br>自由入力
                </td>
                <td class="cell_field cell_left">
                    <input type="text" id="txtShiwakeConfigLayer2Edit_DebitSubKamokuText" class="txt_100per" maxlength="40" value="<% cwStr(apstrDebitSubKamokuText) %>"
                     <%= cfIIf(apintDebitSubKamoku = 1 Or apintDebitSubKamoku = 3, "", "disabled=""disabled""") %> />
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    部門
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_DebitBumon" class="sel_100per">
                    <% For xIdx = 0 To UBound(xBumonTbl) %>
                        <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(apintDebitBumon, xIdx)) %>>
                            <% cwStr(xBumonTbl(xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    課区
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_DebitKaku" class="sel_100per" <%= cfIIf(apintMeisaiKubun = 8, "", "disabled=""disabled""") %>>
                        <option value="0" <% cwStr(cfCompareToSelected(aplngDebitKaku, 0)) %>>空</option>
                    <% If apKoguchiGenkinDBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apKoguchiGenkinDBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apKoguchiGenkinDBResult.RecordTbl(0, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDebitKaku, apKoguchiGenkinDBResult.RecordTbl(0, xIdx))) %>>
                            <% cwStr(apKoguchiGenkinDBResult.RecordTbl(1, xIdx)) %>
                        </option>
                    <%  Next %>
                    <% End If %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_DebitTaxKubun" class="sel_100per" onchange="asOnChangeDebitTaxKubun()" <%= cfIIf(apintMeisaiKubun = 8, "", "disabled=""disabled""") %>>
                    <% For xIdx = 0 To UBound(xTaxKubun) %>
                        <option value="<% cwStr(xIdx) %>" data-name="<% cwStr(xTaxKubunName(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDebitTaxKubun, xIdx)) %>>
                            <% cwStr(xTaxKubun(xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分名称
                </td>
                <td class="cell_field cell_left">
                    <input type="text" id="txtShiwakeConfigLayer2Edit_DebitTaxKubunName" class="txt_100per" maxlength="20" value="<% cwStr(apstrDebitTaxKubunName) %>"
                     <%= cfIIf(apintMeisaiKubun = 8, "", "disabled=""disabled""") %> />
                </td>
            </tr>
        </tbody>
        </table>
    </div>
    <div id="divShiwakeConfigLayer2EditCreditArea">
        <table>
        <tr><td class="cell_header cell_center">貸方</td></tr>
        </table>
        <table class="tbl_shadow tbl_border">
        <tbody>
            <tr>
                <td class="cell_header cell_left">
                    科目
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_CreditKamoku" class="sel_100per">
                        <option value="0" <% cwStr(cfCompareToSelected(aplngCreditKamokuCode, 0)) %>>空</option>
                    <% If apKoguchiGenkinDBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apKoguchiGenkinDBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apKoguchiGenkinDBResult.RecordTbl(0, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngCreditKamokuCode, apKoguchiGenkinDBResult.RecordTbl(0, xIdx))) %>>
                            <% cwStr(apKoguchiGenkinDBResult.RecordTbl(1, xIdx)) %>
                        </option>
                    <%  Next %>
                    <% End If %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_CreditSubKamoku" class="sel_100per" onchange="asOnChangeCreditSubKamoku()">
                    <% For xIdx = 0 To UBound(xSubKamokuTbl) %>
                        <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(apintCreditSubKamoku, xIdx)) %>>
                            <% cwStr(xSubKamokuTbl(xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    補助科目<br>自由入力
                </td>
                <td class="cell_field cell_left">
                    <input type="text" id="txtShiwakeConfigLayer2Edit_CreditSubKamokuText" class="txt_100per" maxlength="40" value="<% cwStr(apstrCreditSubKamokuText) %>"
                     <%= cfIIf(apintCreditSubKamoku = 1 Or apintCreditSubKamoku = 3, "", "disabled=""disabled""") %> />
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    部門
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_CreditBumon" class="sel_100per">
                    <% For xIdx = 0 To UBound(xBumonTbl) %>
                        <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(apintCreditBumon, xIdx)) %>>
                            <% cwStr(xBumonTbl(xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    課区
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_CreditKaku" class="sel_100per" <%= cfIIf(apintMeisaiKubun = 8, "", "disabled=""disabled""") %>>
                        <option value="0" <% cwStr(cfCompareToSelected(aplngCreditKaku, 0)) %>>空</option>
                    <% If apKoguchiGenkinDBResult.Code = SQL_SUCCESS Then %>
                    <%  For xIdx = 0 To UBound(apKoguchiGenkinDBResult.RecordTbl, 2) %>
                        <option value="<% cwStr(apKoguchiGenkinDBResult.RecordTbl(0, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngCreditKaku, apKoguchiGenkinDBResult.RecordTbl(0, xIdx))) %>>
                            <% cwStr(apKoguchiGenkinDBResult.RecordTbl(1, xIdx)) %>
                        </option>
                    <%  Next %>
                    <% End If %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分
                </td>
                <td class="cell_field cell_left">
                    <select id="selShiwakeConfigLayer2Edit_CreditTaxKubun" class="sel_100per" onchange="asOnChangeCreditTaxKubun()" <%= cfIIf(apintMeisaiKubun = 8, "", "disabled=""disabled""") %>>
                    <% For xIdx = 0 To UBound(xTaxKubun) %>
                        <option value="<% cwStr(xIdx) %>" data-name="<% cwStr(xTaxKubunName(xIdx)) %>" <% cwStr(cfCompareToSelected(apintCreditTaxKubun, xIdx)) %>>
                            <% cwStr(xTaxKubun(xIdx)) %>
                        </option>
                    <% Next %>
                    </select>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_left">
                    税区分名称
                </td>
                <td class="cell_field cell_left">
                    <input type="text" id="txtShiwakeConfigLayer2Edit_CreditTaxKubunName" class="txt_100per" maxlength="20" value="<% cwStr(apstrCreditTaxKubunName) %>"
                     <%= cfIIf(apintMeisaiKubun = 8, "", "disabled=""disabled""") %> />
                </td>
            </tr>
        </tbody>
        </table>
    </div>
    <div id="divShiwakeConfigLayer2EditButtonArea">
        <img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_button" onclick="onClickShiwakeConfig_MeisaiSave();" />
    </div>
</div>
<% End If %>
<%
End Sub

Sub asCreateHtml_DescriptionContent()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DescriptionContent()
'*  機能概要    : 項目説明の内容のHTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
%>
<div>
    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
    <thead>
        <tr>
            <td class="cell_header cell_center">項目</td>
            <td class="cell_header cell_center">内容</td>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td class="cell_field cell_left">
                明細区分
            </td>
            <td class="cell_field cell_left">
                設定を行う明細の種類を選択します<br>
                ・現金、クレジット、金券、クーポン釣有、クーポン釣無、掛売、その他の支払種別<br>
                ・小口現金科目<br>
                ・現金過不足<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                金券、クーポン釣<br>有無の取得先
            </td>
            <td class="cell_field cell_left">
                金券、クーポン釣有、クーポン釣無の情報取得先を選択します<br>
                ・支払明細<br>
                ・チケット<br>
                が選択可能<br>
                支払明細…売上区分マスタ、売上支払明細<br>
                チケット…チケットマスタ、チケット売上
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                設定項目
            </td>
            <td class="cell_field cell_left">
                選択した明細区分により表示される項目が変わります<br>
                現金、クレジット、掛売、その他の支払種別：現金、掛売、その他…売上区分マスタの売上区分が現金、クレジット、掛売、その他の登録内容<br>
                金券、クーポン釣有、クーポン釣無の支払種別…金券、クーポン釣有無の取得先の選択内容により表示内容変わります<br>
                小口現金科目…小口現金科目マスタの登録内容<br>
                現金過不足…現金過不足（売上日報の過不足）<br>
                過不足の金額が不足(マイナス)の場合、借方と貸方の科目が入れ替わります
            </td>
        </tr>
    </tbody>
    </table>
    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
    <thead>
        <tr>
            <td class="cell_header cell_center" colspan="2">借方</td>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td class="cell_field cell_left">
                科目
            </td>
            <td class="cell_field cell_left">
                選択された設定項目により、表示される項目が変わります<br>
                小口現金科目の場合、設定項目で選択した小口現金科目の名称がラベル表示となります<br>
                それ以外の場合、小口現金科目がリスト表示されます
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目
            </td>
            <td class="cell_field cell_left">
                補助科目を選択します<br>
                空<br>
                自由入力<br>
                店舗名称<br>
                店舗名称＋自由入力<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目<br>自由入力
            </td>
            <td class="cell_field cell_left">
                借方補助科目が自由入力または店舗名称＋自由入力を選択した場合に入力可能となります<br>
                全角20文字入力可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                部門
            </td>
            <td class="cell_field cell_left">
                空<br>
                店舗名称<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                課区
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                小口現金科目がリスト表示されます
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                空<br>
                対象外<br>
                <% = apTaxRateStandard %>%<br>
                <% = apTaxRateReduced %>%(軽)
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分<br>名称
            </td>
            <td class="cell_field cell_left">
                税区分が<% = apTaxRateStandard %>%または<% = apTaxRateReduced %>%(軽)選択時入力可能となります<br>
                全角10文字入力可能<br><br><br>
            </td>
        </tr>
    </tbody>
    </table>
    <table class="tbl_shadow tbl_border" style="width: calc(100% - 20px);">
    <thead>
        <tr>
            <td class="cell_header cell_center" colspan="2">貸方</td>
        </tr>
    </thead>
    <tbody>
        <tr>
            <td class="cell_field cell_left">
                科目
            </td>
            <td class="cell_field cell_left">
                空<br>
                小口現金科目（リスト表示）<br>
                が選択可能<br><br><br><br>
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目
            </td>
            <td class="cell_field cell_left">
                補助科目を選択します<br>
                空<br>
                自由入力<br>
                店舗名称<br>
                店舗名称＋自由入力<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                補助科目<br>自由入力
            </td>
            <td class="cell_field cell_left">
                貸方補助科目が自由入力または店舗名称＋自由入力を選択した場合に入力可能となります<br>
                全角20文字入力可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                部門
            </td>
            <td class="cell_field cell_left">
                空<br>
                店舗名称<br>
                が選択可能
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                課区
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                小口現金科目がリスト表示されます
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分
            </td>
            <td class="cell_field cell_left">
                明細区分が小口現金科目の場合に選択可能となります<br>
                空<br>
                対象外<br>
                <% = apTaxRateStandard %>%<br>
                <% = apTaxRateReduced %>%(軽)
            </td>
        </tr>
        <tr>
            <td class="cell_field cell_left">
                税区分<br>名称
            </td>
            <td class="cell_field cell_left">
                税区分が<% = apTaxRateStandard %>%または<% = apTaxRateReduced %>%(軽)選択時入力可能となります<br>
                全角10文字入力可能<br>
                ※明細区分が現金の場合、課税<% = apTaxRateStandard %>% or 課税<% = apTaxRateReduced %>%(軽)が表示されます
            </td>
        </tr>
    </tbody>
    </table>
</div>
<%
End Sub
%>
