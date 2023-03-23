<%@ Language=VBScript %>
<% Option Explicit %>
<!-- shiwakeConfig_loadLayer1List.asp -->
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
'*  ファイル名  : shiwakeConfig_loadLayer1List.asp
'*  機能概要    : 売上・小口現金仕訳設定 設定一覧レイヤ
'*  備考        :
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Const P_CON_METHOD_LIST   = 0
Const P_CON_METHOD_UPDATE = 3
Dim apintMethod
Dim aplngKigyoCode  '企業CD
Dim aplngTenpoCode  '店舗CD
Dim apstrTenpoName
Dim apintOutputType
Dim aplngShokuchiCode
Dim aplngDeleteCount
Dim apRequestDataMap
Dim apTaxRateStandard   '標準税率
Dim apTaxRateReduced    '軽減税率
Dim apHeaderDBResult
Dim apMeisaiDBResult
Dim aplngResultCode
Dim apstrResultMessage
    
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
    apintMethod     = apRequestDataMap.GetInt("intMethod", P_CON_METHOD_LIST)
    aplngKigyoCode  = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    aplngTenpoCode  = apRequestDataMap.GetLng("lngTenpoCode", 0)
    If apintMethod = P_CON_METHOD_UPDATE Then
        apintOutputType   = apRequestDataMap.GetInt("intOutputType", 0)
        aplngShokuchiCode = apRequestDataMap.GetLng("lngShokuchiCode", 0)
        aplngDeleteCount  = apRequestDataMap.GetLng("lngDeleteCount", 0)
    End If
    agstrLogName    = SESSION("PROCID")
    'agblnDebugMode  = True
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apstrResultMessage = ""
    If agblnDebugMode Then
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer1List.asp):apintMethod=" & apintMethod, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer1List.asp):aplngKigyoCode=" & aplngKigyoCode, "Debug", agstrLogName)
        Call csOutputLogTxt(err.number, "(shiwakeConfig_loadLayer1List.asp):aplngTenpoCode=" & aplngTenpoCode, "Debug", agstrLogName)
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apintMethod = P_CON_METHOD_UPDATE Then
            '更新処理
            objConn.BeginTrans
            If afUpdate() Then
                objConn.CommitTrans
            Else
                objConn.RollbackTrans
            End If
        End If
        '設定一覧データ取得
        Call asLoadList()
        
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
Dim xIdx
    
    afUpdate = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(ヘッダレコード更新・※UPDATEでよいはずだが念のためMERGE文)
    xSql = ""
    xSql = xSql & "MERGE INTO [M_会計連携売上小口現金仕訳設定] USING ("
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [企業CD]"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    xSql = xSql & ",? AS [店舗CD]"
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    xSql = xSql & ",? AS [売上データ出力時仕訳区分]"
    Call xParameterList.AddInteger(apintOutputType)
    xSql = xSql & ",? AS [諸口CD]"
    Call xParameterList.AddNumeric(aplngShokuchiCode, 4, 0)
    xSql = xSql & ",? AS [ユーザID]"
    Call xParameterList.AddVarchar(SESSION("LogonID"), 8)
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(cfSetDateTime(), 19)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " ON [M_会計連携売上小口現金仕訳設定].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [M_会計連携売上小口現金仕訳設定].[店舗CD] = TMP.[店舗CD]"
    xSql = xSql & " WHEN MATCHED"
    xSql = xSql & " THEN"
    xSql = xSql & " UPDATE SET"
    xSql = xSql & " [売上データ出力時仕訳区分] = TMP.[売上データ出力時仕訳区分]"
    xSql = xSql & ",[諸口CD] = TMP.[諸口CD]"
    xSql = xSql & ",[ユーザID] = TMP.[ユーザID]"
    xSql = xSql & ",[更新日付] = TMP.[更新日付]"
    xSql = xSql & " WHEN NOT MATCHED"
    xSql = xSql & " THEN"
    xSql = xSql & " INSERT "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[売上データ出力時仕訳区分]"
    xSql = xSql & ",[諸口CD]"
    xSql = xSql & ",[ユーザID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(TMP.[企業CD]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & ",TMP.[売上データ出力時仕訳区分]"
    xSql = xSql & ",TMP.[諸口CD]"
    xSql = xSql & ",TMP.[ユーザID]"
    xSql = xSql & ",TMP.[更新日付]"
    xSql = xSql & ");"
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdate(shiwakeConfig_loadLayer1List.asp)")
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
    
    If aplngDeleteCount > 0 Then
        For xIdx = 0 To aplngDeleteCount - 1
            'SQL文(明細レコード削除)
            xSql = ""
            xSql = xSql & "DELETE FROM [M_会計連携売上小口現金仕訳設定明細]"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [明細区分] = ?"
            xSql = xSql & " AND [金券クーポン釣有無の取得先] = ?"
            xSql = xSql & " AND [設定項目CD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
            Call xParameterList.AddInteger(apRequestDataMap.GetInt("intMeisaiKubun_" & xIdx, 0))
            Call xParameterList.AddInteger(apRequestDataMap.GetInt("intDataSource_" & xIdx, 0))
            Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngSettingItem_" & xIdx, 0), 4, 0)
            'SQL実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdate(shiwakeConfig_loadLayer1List.asp)")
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
        Next
    End If
    
    'SQL文(明細レコードが０になった場合、ヘッダレコード削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [M_会計連携売上小口現金仕訳設定]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND NOT EXISTS"
    xSql = xSql & "(SELECT * FROM [M_会計連携売上小口現金仕訳設定明細]"
    xSql = xSql & " WHERE [M_会計連携売上小口現金仕訳設定明細].[企業CD] = [M_会計連携売上小口現金仕訳設定].[企業CD]"
    xSql = xSql & " AND [M_会計連携売上小口現金仕訳設定明細].[店舗CD] = [M_会計連携売上小口現金仕訳設定].[店舗CD]"
    xSql = xSql & ")"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    'SQL実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdate(shiwakeConfig_loadLayer1List.asp)")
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
    
    afUpdate = True
    apstrResultMessage = MSG_INF003
    
End Function

Sub asLoadList()
'************************************************************************
'*  関数名      : Function asLoadMeisai()
'*  機能概要    : 設定一覧データ取得処理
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
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer1List.asp)")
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
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer1List.asp)")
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
    
    'SQL文(ヘッダ情報取得)
    xSql = ""
    If aplngTenpoCode = 0 Then
        xSql = xSql & "SELECT"
        xSql = xSql & " ISNULL(企業基本設定.[売上データ出力時仕訳区分], 0) AS 売上データ出力時仕訳区分"
        xSql = xSql & ",ISNULL(企業基本設定.[諸口CD], 9999) AS 諸口CD"
        xSql = xSql & ",'企業基本設定' AS 名称"
        xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_会計連携売上小口現金仕訳設定] AS 企業基本設定 WITH(NOLOCK)"
        xSql = xSql & " ON 企業基本設定.[企業CD] = [M_企業].[企業CD]"
        xSql = xSql & " AND 企業基本設定.[店舗CD] = 0"
        xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Else
        xSql = xSql & "SELECT"
        xSql = xSql & " ISNULL(店舗設定.[売上データ出力時仕訳区分], ISNULL(企業基本設定.[売上データ出力時仕訳区分], 0)) AS 売上データ出力時仕訳区分"
        xSql = xSql & ",ISNULL(店舗設定.[諸口CD], ISNULL(企業基本設定.[諸口CD], 9999)) AS 諸口CD"
        xSql = xSql & ",[M_店舗].[店舗名称]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_会計連携売上小口現金仕訳設定] AS 企業基本設定 WITH(NOLOCK)"
        xSql = xSql & " ON 企業基本設定.[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND 企業基本設定.[店舗CD] = 0"
        xSql = xSql & " LEFT JOIN [M_会計連携売上小口現金仕訳設定] AS 店舗設定 WITH(NOLOCK)"
        xSql = xSql & " ON 店舗設定.[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND 店舗設定.[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    End If
    
    'SQL実行
    Set apHeaderDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer1List.asp)")
    Select Case apHeaderDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
    Case Else
        'DBエラー
        aplngResultCode = G_CON_RESULT_CODE_NG
        apstrResultMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Sub
    End Select
    xParameterList.Clear()
    
    'SQL文(明細情報取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 明細.[明細区分]"                    '0
    xSql = xSql & ",CASE [明細区分]"
    xSql = xSql & " WHEN 1 THEN '現金'"
    xSql = xSql & " WHEN 2 THEN 'クレジット'"
    xSql = xSql & " WHEN 3 THEN '金券'"
    xSql = xSql & " WHEN 4 THEN 'クーポン釣有'"
    xSql = xSql & " WHEN 5 THEN 'クーポン釣無'"
    xSql = xSql & " WHEN 6 THEN '掛売'"
    xSql = xSql & " WHEN 7 THEN 'その他支払種別'"
    xSql = xSql & " WHEN 8 THEN '小口現金科目'"
    xSql = xSql & " WHEN 9 THEN '現金過不足'"
    xSql = xSql & " END AS 明細区分名称"                '1
    xSql = xSql & ",[金券クーポン釣有無の取得先]"       '2
    xSql = xSql & ",[設定項目CD]"                       '3
    xSql = xSql & ",CASE [明細区分]"
    xSql = xSql & " WHEN 1 THEN ISNULL(設定項目_売上区分1.[支払項目名],ISNULL(設定項目_売上区分2.[支払項目名],ISNULL(設定項目_売上区分3.[支払項目名],設定項目_売上区分4.[支払項目名])))"
    xSql = xSql & " WHEN 2 THEN ISNULL(設定項目_売上区分1.[支払項目名],ISNULL(設定項目_売上区分2.[支払項目名],ISNULL(設定項目_売上区分3.[支払項目名],設定項目_売上区分4.[支払項目名])))"
    xSql = xSql & " WHEN 3 THEN"
    xSql = xSql & " (CASE WHEN [金券クーポン釣有無の取得先] = 1"
    xSql = xSql & " THEN 設定項目_チケット.[名称]"
    xSql = xSql & " ELSE ISNULL(設定項目_売上区分1.[支払項目名],ISNULL(設定項目_売上区分2.[支払項目名],ISNULL(設定項目_売上区分3.[支払項目名],設定項目_売上区分4.[支払項目名])))"
    xSql = xSql & " END)"
    xSql = xSql & " WHEN 4 THEN"
    xSql = xSql & " (CASE WHEN [金券クーポン釣有無の取得先] = 1"
    xSql = xSql & " THEN 設定項目_チケット.[名称]"
    xSql = xSql & " ELSE ISNULL(設定項目_売上区分1.[支払項目名],ISNULL(設定項目_売上区分2.[支払項目名],ISNULL(設定項目_売上区分3.[支払項目名],設定項目_売上区分4.[支払項目名])))"
    xSql = xSql & " END)"
    xSql = xSql & " WHEN 5 THEN"
    xSql = xSql & " (CASE WHEN [金券クーポン釣有無の取得先] = 1"
    xSql = xSql & " THEN 設定項目_チケット.[名称]"
    xSql = xSql & " ELSE ISNULL(設定項目_売上区分1.[支払項目名],ISNULL(設定項目_売上区分2.[支払項目名],ISNULL(設定項目_売上区分3.[支払項目名],設定項目_売上区分4.[支払項目名])))"
    xSql = xSql & " END)"
    xSql = xSql & " WHEN 6 THEN ISNULL(設定項目_売上区分1.[支払項目名],ISNULL(設定項目_売上区分2.[支払項目名],ISNULL(設定項目_売上区分3.[支払項目名],設定項目_売上区分4.[支払項目名])))"
    xSql = xSql & " WHEN 7 THEN ISNULL(設定項目_売上区分1.[支払項目名],ISNULL(設定項目_売上区分2.[支払項目名],ISNULL(設定項目_売上区分3.[支払項目名],設定項目_売上区分4.[支払項目名])))"
    xSql = xSql & " WHEN 8 THEN 設定項目_小口現金科目.[科目名称]"
    xSql = xSql & " WHEN 9 THEN '現金過不足'"
    xSql = xSql & " END AS 設定項目名称"                '4
    xSql = xSql & ",[借方_科目CD]"                      '5
    xSql = xSql & ",借方科目_小口現金科目.[科目名称] AS 借方_科目名称"  '6
    xSql = xSql & ",[借方_補助科目]"                    '7
    xSql = xSql & ",CASE [借方_補助科目]"
    xSql = xSql & " WHEN 1 THEN '自由入力'"
    xSql = xSql & " WHEN 2 THEN '店舗名称'"
    xSql = xSql & " WHEN 3 THEN '店舗名称 + 自由入力'"
    xSql = xSql & " ELSE '空'"
    xSql = xSql & " END AS 借方_補助科目名称"           '8
    xSql = xSql & ",[借方_補助科目自由入力]"            '9
    xSql = xSql & ",[借方_部門]"                        '10
    xSql = xSql & ",CASE [借方_部門]"
    xSql = xSql & " WHEN 1 THEN '店舗名称'"
    xSql = xSql & " ELSE '空'"
    xSql = xSql & " END AS 借方_部門名称"               '11
    xSql = xSql & ",[借方_課区]"                        '12
    xSql = xSql & ",CASE WHEN [明細区分] = 8 AND [借方_課区] <> 0"
    xSql = xSql & " THEN 借方課区_小口現金科目.科目名称"
    xSql = xSql & " ELSE '空'"
    xSql = xSql & " END AS 借方_課区名称"               '13
    xSql = xSql & ",[借方_税区分]"                      '14
    xSql = xSql & ",CASE WHEN [明細区分] = 8"
    xSql = xSql & " THEN (CASE [借方_税区分] WHEN 1 THEN '対象外' WHEN 2 THEN '" & apTaxRateStandard & "%' WHEN 3 THEN '" & apTaxRateReduced & "%(軽)' ELSE '空' END)"
    xSql = xSql & " ELSE ''"
    xSql = xSql & " END AS 借方_税区分区分名称"         '15
    xSql = xSql & ",[借方_税区分名称]"                  '16
    xSql = xSql & ",[貸方_科目CD]"                      '17
    xSql = xSql & ",CASE WHEN [貸方_科目CD] = 0"
    xSql = xSql & " THEN '空'"
    xSql = xSql & " ELSE 貸方科目_小口現金科目.[科目名称]"
    xSql = xSql & " END AS 貸方_科目名称"               '18
    xSql = xSql & ",[貸方_補助科目]"                    '19
    xSql = xSql & ",CASE [貸方_補助科目]"
    xSql = xSql & " WHEN 1 THEN '自由入力'"
    xSql = xSql & " WHEN 2 THEN '店舗名称'"
    xSql = xSql & " WHEN 3 THEN '店舗名称 + 自由入力'"
    xSql = xSql & " ELSE '空'"
    xSql = xSql & " END AS 貸方_補助科目名称"           '20
    xSql = xSql & ",[貸方_補助科目自由入力]"            '21
    xSql = xSql & ",[貸方_部門]"                        '22
    xSql = xSql & ",CASE [貸方_部門]"
    xSql = xSql & " WHEN 1 THEN '店舗名称'"
    xSql = xSql & " ELSE '空'"
    xSql = xSql & " END AS 貸方_部門名称"               '23
    xSql = xSql & ",[貸方_課区]"                        '24
    xSql = xSql & ",CASE WHEN [明細区分] = 8 AND [貸方_課区] <> 0"
    xSql = xSql & " THEN 貸方課区_小口現金科目.科目名称"
    xSql = xSql & " ELSE '空' END"
    xSql = xSql & " AS 貸方_課区名称"                   '25
    xSql = xSql & ",[貸方_税区分]"                      '26
    xSql = xSql & ",CASE WHEN [明細区分] = 8"
    xSql = xSql & " THEN (CASE [貸方_税区分] WHEN 1 THEN '対象外' WHEN 2 THEN '" & apTaxRateStandard & "%' WHEN 3 THEN '" & apTaxRateReduced & "%(軽)' ELSE '空' END)"
    xSql = xSql & " ELSE '' END AS 貸方_税区分区分名称" '27
    xSql = xSql & ",[貸方_税区分名称]"                  '28
    xSql = xSql & " FROM [M_会計連携売上小口現金仕訳設定明細] AS 明細 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_売上区分] AS 設定項目_売上区分1 WITH(NOLOCK)"
    xSql = xSql & " ON 設定項目_売上区分1.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 設定項目_売上区分1.[店舗CD] = 明細.[店舗CD]"
    xSql = xSql & " AND 設定項目_売上区分1.[売上区分CD] = 明細.[設定項目CD]"
    xSql = xSql & " LEFT JOIN [M_売上区分2] AS 設定項目_売上区分2 WITH(NOLOCK)"
    xSql = xSql & " ON 設定項目_売上区分2.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 設定項目_売上区分2.[店舗CD] = 明細.[店舗CD]"
    xSql = xSql & " AND 設定項目_売上区分2.[売上区分CD] = 明細.[設定項目CD]"
    xSql = xSql & " LEFT JOIN [M_売上区分] AS 設定項目_売上区分3 WITH(NOLOCK)"
    xSql = xSql & " ON 設定項目_売上区分3.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 設定項目_売上区分3.[店舗CD] = 0"
    xSql = xSql & " AND 設定項目_売上区分3.[売上区分CD] = 明細.[設定項目CD]"
    xSql = xSql & " LEFT JOIN [M_売上区分2] AS 設定項目_売上区分4 WITH(NOLOCK)"
    xSql = xSql & " ON 設定項目_売上区分4.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 設定項目_売上区分4.[店舗CD] = 0"
    xSql = xSql & " AND 設定項目_売上区分4.[売上区分CD] = 明細.[設定項目CD]"
    xSql = xSql & " LEFT JOIN [M_売上ﾁｹｯﾄ] AS 設定項目_チケット WITH(NOLOCK)"
    xSql = xSql & " ON 設定項目_チケット.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 設定項目_チケット.[ﾁｹｯﾄCD] = 明細.[設定項目CD]"
    xSql = xSql & " LEFT JOIN [M_小口現金科目] AS 設定項目_小口現金科目 WITH(NOLOCK)"
    xSql = xSql & " ON 設定項目_小口現金科目.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 設定項目_小口現金科目.[科目CD] = 明細.[設定項目CD]"
    xSql = xSql & " LEFT JOIN [M_小口現金科目] AS 借方科目_小口現金科目 WITH(NOLOCK)"
    xSql = xSql & " ON 借方科目_小口現金科目.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 借方科目_小口現金科目.[科目CD] = 明細.[借方_科目CD]"
    xSql = xSql & " LEFT JOIN [M_小口現金科目] AS 借方課区_小口現金科目 WITH(NOLOCK)"
    xSql = xSql & " ON 借方課区_小口現金科目.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 借方課区_小口現金科目.[科目CD] = 明細.[借方_課区]"
    xSql = xSql & " LEFT JOIN [M_小口現金科目] AS 貸方科目_小口現金科目 WITH(NOLOCK)"
    xSql = xSql & " ON 貸方科目_小口現金科目.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 貸方科目_小口現金科目.[科目CD] = 明細.[貸方_科目CD]"
    xSql = xSql & " LEFT JOIN [M_小口現金科目] AS 貸方課区_小口現金科目 WITH(NOLOCK)"
    xSql = xSql & " ON 貸方課区_小口現金科目.[企業CD] = 明細.[企業CD]"
    xSql = xSql & " AND 貸方課区_小口現金科目.[科目CD] = 明細.[貸方_課区]"
    xSql = xSql & " WHERE 明細.[企業CD] = ?"
    xSql = xSql & " AND 明細.[店舗CD] = ?"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 明細.[明細区分]"
    xSql = xSql & ",明細.[金券クーポン釣有無の取得先]"
    xSql = xSql & ",明細.[設定項目CD]"
    Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)
    
    'SQL実行
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "asLoadList(shiwakeConfig_loadLayer1List.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        '成功（データあり）
    Case SQL_DATA_NONE
        'データ無し
        Call csOutputLogTxt(err.number, "asLoadList(shiwakeConfig_loadLayer1List.asp):apMeisaiDBResult.Code=データ無し", "Debug", agstrLogName)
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
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************
Dim xHasGray
Dim xIdx

    xHasGray = False
    If apMeisaiDBResult.RecordCnt() > 0 Then
        For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2)
            If IsNull(apMeisaiDBResult.RecordTbl(4, xIdx)) Then
                xHasGray = True
                Exit For
            End If
            If IsNull(apMeisaiDBResult.RecordTbl(6, xIdx)) Then
                xHasGray = True
                Exit For
            End If
            If IsNull(apMeisaiDBResult.RecordTbl(13, xIdx)) Then
                xHasGray = True
                Exit For
            End If
            If IsNull(apMeisaiDBResult.RecordTbl(18, xIdx)) Then
                xHasGray = True
                Exit For
            End If
            If IsNull(apMeisaiDBResult.RecordTbl(25, xIdx)) Then
                xHasGray = True
                Exit For
            End If
        Next
    End If
    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="common_search_div_title">
    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
    <div style="float: left;">売上・小口現金仕訳設定（設定一覧）</div>
    <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopupAtLevel(1);" />
    <div style="clear:both;"></div>
</div>
<div id="divShiwakeConfigLayer1ListMessageBlock" style="margin-top:20px; margin-bottom:20px;<%= cfIIf(apstrResultMessage = "", "display:none;", "") %>">
    <div class="forMessage" id="divShiwakeConfigLayer1ListMessage"><%= apstrResultMessage %></div>
</div>
<input type="hidden" id="hidShiwakeConfigLayer1List_Method" value="<%= apintMethod %>">
<input type="hidden" id="hidShiwakeConfigLayer1List_ResultCode" value="<%= aplngResultCode %>">
<input type="hidden" id="hidShiwakeConfigLayer1List_TenpoCode" value="<%= aplngTenpoCode %>">
<% If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then %>
<div id="divShiwakeConfigLayer1ListHeaderContainer" class="container">
    <table id="tblShiwakeConfigLayer1ListHeader" class="tbl_shadow tbl_border">
    <tr>
        <td class="cell_header cell_left" colspan="3"><% cwStr(apstrTenpoName) %></td>
    </tr>
    <tr>
        <td class="cell_header cell_left">売上データの出力</td>
        <td class="cell_field cell_left">
            <label for="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_MULTI) %>">
                <input type="radio" name="rdoOutputType" id="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_MULTI) %>"
                 value="<% cwStr(P_CON_OUTPUT_TYPE_MULTI) %>" onchange="onChangeOutputType()"
                 <%= cfCompareToChecked(apHeaderDBResult.RecordTbl(0, 0), P_CON_OUTPUT_TYPE_MULTI) %> />複合仕訳
            </label>
            <label for="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_SINGLE) %>">
                <input type="radio" name="rdoOutputType" id="rdoOutputType_<% cwStr(P_CON_OUTPUT_TYPE_SINGLE) %>"
                 value="<% cwStr(P_CON_OUTPUT_TYPE_SINGLE) %>" onchange="onChangeOutputType()"
                 <%= cfCompareToChecked(apHeaderDBResult.RecordTbl(0, 0), P_CON_OUTPUT_TYPE_SINGLE) %> />単一仕訳
            </label>
        </td>
        <td class="cell_field cell_left">
            諸口コード
            <input type="text" id="txtShiwakeConfigLayer1ListShokuchiCode" maxlength="4" value="<%= apHeaderDBResult.RecordTbl(1, 0) %>" 
             <%= cfIIf(apHeaderDBResult.RecordTbl(0, 0) = P_CON_OUTPUT_TYPE_SINGLE, "", "disabled=""disabled""") %> />
        </td>
    </tr>
    </table>
    <% If apMeisaiDBResult.RecordCnt() > 0 Then %>
    <img src="<% = G_CON_IMG_CMD_COPY %>" alt="複写登録" class="img_left img_button" onclick="onClickShiwakeConfig_Copy();" />
    <% End If %>
    <% If xHasGray Then %>
    <table style="height: 26px; margin: auto 0 auto 50px;">
    <tbody>
        <tr>
            <td style="width: 40px; background:linear-gradient(to bottom, #C0C0C0, #999999);"></td>
            <td style="padding: 0 10px;">参照するマスタデータ無</td>
        </tr>
    </tbody>
    </table>
    <% End If %>
</div>

<%  If apMeisaiDBResult.RecordCnt() > 0 Then %>
<div id="divShiwakeConfigLayer1ListCheckAllButton" class="container">
    <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" alt="全選択" class="img_button" onclick="onClickShiwakeConfig_CheckAll(true);" />
    <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" alt="全選択解除" class="img_button" onclick="onClickShiwakeConfig_CheckAll(false);" />
</div>
<%  End If %>
<div id="divShiwakeConfigLayer1ListMeisaiContainer" class="container">
    <table id="tblShiwakeConfigLayer1ListMeisai" class="tbl_shadow tbl_border">
    <thead>
        <tr>
            <td class="cell_header cell_center">明細区分</td>
            <td class="cell_header cell_center" colspan="2">設定項目</td>
            <td class="cell_header cell_center" colspan="2">借方科目</td>
            <td class="cell_header cell_center">借方補助科目</td>
            <td class="cell_header cell_center">借方補助科目<br>自由入力</td>
            <td class="cell_header cell_center">部門</td>
            <td class="cell_header cell_center" colspan="2">課区</td>
            <td class="cell_header cell_center" colspan="2">税区分</td>
            <td class="cell_header cell_center" colspan="2">貸方科目</td>
            <td class="cell_header cell_center">貸方補助科目</td>
            <td class="cell_header cell_center">貸方補助科目<br>自由入力</td>
            <td class="cell_header cell_center">部門</td>
            <td class="cell_header cell_center" colspan="2">課区</td>
            <td class="cell_header cell_center" colspan="2">税区分</td>
            <td class="cell_header cell_center">削除</td>
        </tr>
    </thead>
    <% If apMeisaiDBResult.RecordCnt() > 0 Then %>
    <tbody>
        <% For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl, 2) %>
        <tr>
            <td class="cell_field cell_left">
                <%'0:明細区分、1:明細区分名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(1, xIdx)) %>
            </td>
            <td class="cell_field cell_right">
                <%'2:金券クーポン釣有無の取得先、3:設定項目CD %>
                <% cwStr(apMeisaiDBResult.RecordTbl(3, xIdx)) %>
            </td>
            <td class="cell_field cell_left<%= cfIIf(IsNull(apMeisaiDBResult.RecordTbl(4, xIdx)), " cell_gray", "")%>">
                <%'0&2&3:主キー項目、4:設定項目名称 %>
                <span class="forLinkText" onclick="asLoadLayerEdit(<% cwStr(apMeisaiDBResult.RecordTbl(0, xIdx)) %>,<% cwStr(apMeisaiDBResult.RecordTbl(2, xIdx)) %>,<% cwStr(apMeisaiDBResult.RecordTbl(3, xIdx)) %>)">
                <% cwStr(apMeisaiDBResult.RecordTbl(4, xIdx)) %>
                </span>
            </td>
            <td class="cell_field cell_right">
                <%'5:借方_科目CD %>
                <% cwStr(apMeisaiDBResult.RecordTbl(5, xIdx)) %>
            </td>
            <td class="cell_field cell_left<%= cfIIf(IsNull(apMeisaiDBResult.RecordTbl(6, xIdx)), " cell_gray", "")%>">
                <%'6:借方_科目名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(6, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'7:借方_補助科目、8:借方_補助科目名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(8, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'9:借方_補助科目自由入力 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(9, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'10:借方_部門、11:借方_部門名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(11, xIdx)) %>
            </td>
            <td class="cell_field cell_right">
                <%'12:借方_課区 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(12, xIdx)) %>
            </td>
            <td class="cell_field cell_left<%= cfIIf(IsNull(apMeisaiDBResult.RecordTbl(13, xIdx)), " cell_gray", "")%>">
                <%'13:借方_課区名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(13, xIdx)) %>
            </td>
            <td class="cell_field cell_right">
                <%'14:借方_税区分、15:借方_税区分区分名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(15, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'16:借方_税区分名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(16, xIdx)) %>
            </td>
            <td class="cell_field cell_right">
                <%'17:貸方_科目CD %>
                <% cwStr(apMeisaiDBResult.RecordTbl(17, xIdx)) %>
            </td>
            <td class="cell_field cell_left<%= cfIIf(IsNull(apMeisaiDBResult.RecordTbl(18, xIdx)), " cell_gray", "")%>">
                <%'18:貸方_科目名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(18, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'19:貸方_補助科目、20:貸方_補助科目名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(20, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'21:貸方_補助科目自由入力 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(21, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'22:貸方_部門、23:貸方_部門名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(23, xIdx)) %>
            </td>
            <td class="cell_field cell_right">
                <%'24:貸方_課区 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(24, xIdx)) %>
            </td>
            <td class="cell_field cell_left<%= cfIIf(IsNull(apMeisaiDBResult.RecordTbl(25, xIdx)), " cell_gray", "")%>">
                <%'25:貸方_課区名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(25, xIdx)) %>
            </td>
            <td class="cell_field cell_right">
                <%'26:貸方_税区分、27:貸方_税区分区分名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(27, xIdx)) %>
            </td>
            <td class="cell_field cell_left">
                <%'29:貸方_税区分名称 %>
                <% cwStr(apMeisaiDBResult.RecordTbl(28, xIdx)) %>
            </td>
            <td class="cell_field cell_center">
                <%'0:明細区分、2:金券クーポン釣有無の取得先、3:設定項目CD %>
                <input type="checkbox" class="deleteFlag"
                 data-meisai-kubun="<% cwStr(apMeisaiDBResult.RecordTbl(0, xIdx)) %>"
                 data-data-source="<% cwStr(apMeisaiDBResult.RecordTbl(2, xIdx)) %>"
                 data-setting-item="<% cwStr(apMeisaiDBResult.RecordTbl(3, xIdx)) %>" />
            </td>
        </tr>
        <% Next %>
    </tbody>
    <% End If %>
    </table>
</div>
<div id="divShiwakeConfigLayer1ListAddRowButton" class="container">
    <img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" alt="行追加" class="img_button" onclick="asLoadLayerEdit(0);" />
</div>
<%  If apMeisaiDBResult.RecordCnt() > 0 Then %>
<div id="divShiwakeConfigLayer1ListSaveButton" class="container">
    <img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_button" onclick="onClickShiwakeConfig_ListSave();" />
</div>
<%  End If %>
<% End If %>
<%
End Sub
%>
