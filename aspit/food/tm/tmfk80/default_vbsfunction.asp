<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case G_CON_RESULT_CODE_DUPLICATE
        xMessage = "既に登録済みのレイアウト名です。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetLayoutList()
'************************************************************************
'*  関数名      : Function afGetLayoutList
'*  機能概要    : レイアウトリスト取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : apLayoutListDBResultにレイアウトリストを取得
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetLayoutList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_調理工程帳票レイアウト].[レイアウトCD]"
    xSql = xSql & ",[M_調理工程帳票レイアウト].[レイアウト名称]"
    xSql = xSql & ",COUNT(TMP.[調理工程表ID]) AS 利用件数"
    xSql = xSql & ",CASE WHEN [M_調理工程帳票レイアウト].[企業CD] = 0 THEN 1 ELSE 0 END AS 標準レイアウト"
    xSql = xSql & " FROM [M_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [C_調理工程表].[選択レイアウトCD]"
    xSql = xSql & ",[C_調理工程表].[調理工程表ID]"
    xSql = xSql & " FROM [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_調理工程表].[企業CD] = ?"
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [M_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_調理工程帳票レイアウト].[レイアウトCD] = [C_調理工程表].[選択レイアウトCD]"
    xSql = xSql & " AND [M_調理工程帳票レイアウト].[企業CD] IN (0, ?)"
    xSql = xSql & ")"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xSql = xSql & " "
    xSql = xSql & "UNION"
    xSql = xSql & " "
    xSql = xSql & "SELECT"
    xSql = xSql & " [C_一時保存_調理工程表].[選択レイアウトCD]"
    xSql = xSql & ",[C_一時保存_調理工程表].[調理工程表ID]"
    xSql = xSql & " FROM [C_一時保存_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " ON [C_調理工程表].[調理工程表ID] = [C_一時保存_調理工程表].[調理工程表ID]"
    xSql = xSql & " WHERE [C_調理工程表].[企業CD] = ?"
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [M_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_調理工程帳票レイアウト].[レイアウトCD] = [C_調理工程表].[選択レイアウトCD]"
    xSql = xSql & " AND [M_調理工程帳票レイアウト].[企業CD] IN (0, ?)"
    xSql = xSql & ")"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " ON TMP.[選択レイアウトCD] = [M_調理工程帳票レイアウト].[レイアウトCD]"
    xSql = xSql & " WHERE [M_調理工程帳票レイアウト].[企業CD] IN (0, ?)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [M_調理工程帳票レイアウト].[レイアウトCD]"
    xSql = xSql & ",[M_調理工程帳票レイアウト].[レイアウト名称]"
    xSql = xSql & ",[M_調理工程帳票レイアウト].[企業CD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_調理工程帳票レイアウト].[企業CD] DESC"
    xSql = xSql & ",[M_調理工程帳票レイアウト].[レイアウトCD]"
    
    Set apLayoutListDBResult = cfSelectArrayData(xSql, xParameterList, "afGetLayoutList(default_vbsfunction.asp)")
    Select Case apLayoutListDBResult.Code
    Case SQL_SUCCESS
        afGetLayoutList = True
    Case SQL_DATA_NONE
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLogError_Param("afGetLayoutList(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
        If apLayoutListDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork()
'************************************************************************
'*  関数名      : Function afInsertWork
'*  機能概要    : ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]の作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork = False
    
    Set xParameterList = New ParameterList
    'SQL文(ワークテーブル[WM_調理工程帳票レイアウト]の作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_調理工程帳票レイアウト] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[レイアウトCD]"
    xSql = xSql & ",[レイアウト名称]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[標準レイアウトCD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    If apblnIsCopy Then
        xSql = xSql & ",0 AS レイアウトCD"
        xSql = xSql & ",CONVERT(varchar(60), 'コピー：' + [レイアウト名称]) AS レイアウト名称"
        xSql = xSql & ",? AS [企業CD]"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & ",[レイアウトCD]"
        xSql = xSql & ",[レイアウト名称]"
        xSql = xSql & ",[企業CD]"
    End If
    xSql = xSql & ",[標準レイアウトCD]"
    xSql = xSql & " FROM [M_調理工程帳票レイアウト]"
    xSql = xSql & " WHERE [レイアウトCD] = ?"
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0)   'レイアウトCD, numeric(8, 0)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    xParameterList.Clear()
    
    'SQL文(ワークテーブル[WM_調理工程帳票レイアウト詳細]の作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_調理工程帳票レイアウト詳細] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[帳票項目ID]"
    xSql = xSql & ",[項目No]"
    xSql = xSql & ",[項目非表示化]"
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[帳票項目名]"
    xSql = xSql & ",[表示位置]"
    xSql = xSql & ",[端数処理区分]"
    xSql = xSql & ",[端数処理有効桁数]"
    xSql = xSql & ",[出力書式]"
    xSql = xSql & ",[店舗非表示化]"
    xSql = xSql & ",[未入力時非表示化]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ",[帳票項目ID]"
    xSql = xSql & ",[項目No]"
    xSql = xSql & ",[項目非表示化]"
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[帳票項目名]"
    xSql = xSql & ",[表示位置]"
    xSql = xSql & ",[端数処理区分]"
    xSql = xSql & ",[端数処理有効桁数]"
    xSql = xSql & ",[出力書式]"
    xSql = xSql & ",[店舗非表示化]"
    xSql = xSql & ",[未入力時非表示化]"
    xSql = xSql & " FROM [M_調理工程帳票レイアウト詳細]"
    xSql = xSql & " WHERE [レイアウトCD] = ?"
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0)    'レイアウトCD, numeric(8, 0)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afInsertWork = True
    
End Function

Function afUpdateWork()
'************************************************************************
'*  関数名      : Function afUpdateWork
'*  機能概要    : ワークテーブル[WM_調理工程帳票レイアウト]・[WM_調理工程帳票レイアウト詳細]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xDBResult_IdList
    Dim xColumnId
    Dim xLayoutColumnId
    Dim xIdx
    
    afUpdateWork = False
    
    Set xParameterList = New ParameterList
    'SQL文(ワークテーブル[WM_調理工程帳票レイアウト]の更新)
    xSql = ""
    xSql = xSql & "UPDATE [WM_調理工程帳票レイアウト] SET"
    xSql = xSql & " [レイアウト名称] = ?"
    Call xParameterList.AddVarchar(apstrLayoutName, 50) 'レイアウト名称, varchar(50)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(ワークテーブル[WM_調理工程帳票レイアウト詳細]の[帳票項目ID]リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [帳票項目ID]"
    xSql = xSql & " FROM [WM_調理工程帳票レイアウト詳細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult_IdList = cfSelectArrayData(xSql, xParameterList, "afUpdateWork(default_vbsfunction.asp)")
    Select Case xDBResult_IdList.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult_IdList.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    
    For xIdx = 0 To xDBResult_IdList.RecordCnt - 1
        xParameterList.Clear()
        xColumnId = xDBResult_IdList.RecordTbl(0, xIdx)
        xLayoutColumnId = aplngBaseLayoutCode & "_" & xColumnId
        
        'SQL文(ワークテーブル[WM_調理工程帳票レイアウト詳細]の更新)
        xSql = ""
        xSql = xSql & "UPDATE [WM_調理工程帳票レイアウト詳細] SET"
        xSql = xSql & " [項目非表示化] = ?"
        Call xParameterList.AddInteger(1 - apRequestDataMap.GetLng("lngDisplayFlag_" & xLayoutColumnId, 0))         '<項目非表示化, bit,>
        xSql = xSql & ",[表示内容ID] = ?"
        Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strContentsType_" & xLayoutColumnId), 8)            '<表示内容ID, varchar(8),>
        xSql = xSql & ",[帳票項目名] = ?"
        Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strColumnLabel_" & xLayoutColumnId), 50)            '<帳票項目名, varchar(50),>
        xSql = xSql & ",[表示位置] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngPosition_" & xLayoutColumnId, 0), 1, 0)          '<表示位置, numeric(1,0),>
        xSql = xSql & ",[端数処理区分] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngRoundingMethod_" & xLayoutColumnId, 9), 1, 0)    '<端数処理区分, numeric(1,0),>
        xSql = xSql & ",[端数処理有効桁数] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngRoundingDigit_" & xLayoutColumnId, 0), 1, 0)     '<端数処理有効桁数, numeric(1,0),>
        xSql = xSql & ",[出力書式] = ?"
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngOutputFormat_" & xLayoutColumnId, 0), 1, 0)      '<出力書式, numeric(1,0),>
        xSql = xSql & ",[店舗非表示化] = ?"
        Call xParameterList.AddInteger(apRequestDataMap.GetLng("lngHideFromTenpo_" & xLayoutColumnId, 0))           '<店舗非表示化, bit,>
        xSql = xSql & ",[未入力時非表示化] = ?"
        Call xParameterList.AddInteger(apRequestDataMap.GetLng("lngHideIfNoInput_" & xLayoutColumnId, 0))           '<未入力時非表示化, bit,>
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [帳票項目ID] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        Call xParameterList.AddVarchar(xColumnId, 7)            '帳票項目ID, varchar(7)
        
        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork(default_vbsfunction.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Exit Function
        End Select
    Next
    Set xParameterList = Nothing
    
    afUpdateWork = True
    
End Function
%>
