<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_eigyoshoMeisai.asp
'*  機能概要    : 営業所検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
    apstrEigyoshoCodeFrom               = apRequestDataMap.GetStr("strEigyoshoCodeFrom")
    apstrEigyoshoCodeTo                 = apRequestDataMap.GetStr("strEigyoshoCodeTo")
    apstrEigyoshoName                   = apRequestDataMap.GetStr("strEigyoshoName")
    aplngDisplayCount                   = apRequestDataMap.GetLng("lngEigyoshoSettingDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    agstrLogName                        = apRequestDataMap.GetStr("strLogName") 
    apstrWorkCreateDate                 = apRequestDataMap.GetStrNullToDefault("strEigyoshoSettingWorkCreateDate", cfSetDatetime())
    aplngCurrentPage                    = apRequestDataMap.GetLng("lngEigyoshoSettingCurrentPage", 1)
    apstrSourceId                       = apRequestDataMap.GetStr("strSourceId")
    aplngSelectedKigyoCode              = apRequestDataMap.GetStr("hidEigyoshoSettingSelectedKigyoCode")
    aplngEigyoshoCheckAll               = apRequestDataMap.GetLng("lngEigyoshoSettingCheckAll", 0)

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
        Call asCreateHtml()
    Else
        Call asCreateHtml_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 一時保存ワークテーブルを取得
        '--------------------------------------------------------
        If Not afGetWork_TempSaveSearch() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' ワークテーブルから「全て選択」の有無を取得
        '--------------------------------------------------------
        If Not afGetWork_CheckAllSearch() Then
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
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afGetWork_TempSaveSearch()
'************************************************************************
'*  関数名      : Function afGetWork_TempSaveSearch
'*  機能概要    : 一時保存ワークテーブルを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWork_TempSaveSearch = False

    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "      営業所CD "                         '0
    xSql = xSql & "     ,営業所名称 "                       '1
    xSql = xSql & "     ,選択ﾌﾗｸﾞ "                         '2
    xSql = xSql & "     ,行番号 "                           '3
    xSql = xSql & " FROM "
    xSql = xSql & "     WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     SESSIONID = ? "
    xSql = xSql & " AND サーバー名 = ? "
    xSql = xSql & " AND 仕入先CD = ? "
    xSql = xSql & " AND 企業CD = ? "
    xSql = xSql & " AND 営業所CD = 9999 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWork_TempSaveSearch(kensakuLoad_eigyoshoMeisai.asp)")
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

    ' 一時保存データの有無でﾌﾗｸﾞ判断
    IF apMeisaiDBResult.RecordCnt > 0 Then
        aplngEigyoshoCheckAll = P_CON_EIGYOSHO_SETTING_CHECK_ALL_ON
    End if

    afGetWork_TempSaveSearch = True
    
End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 <= ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_eigyoshoMeisai.asp)")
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
    xSql = xSql & " INSERT INTO WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定 "
    xSql = xSql & " ( "
    xSql = xSql & "      SESSIONID "
    xSql = xSql & "     ,作成日時 "
    xSql = xSql & "     ,サーバー名 "
    xSql = xSql & "     ,企業CD "
    xSql = xSql & "     ,仕入先CD "
    xSql = xSql & "     ,営業所CD "
    xSql = xSql & "     ,営業所名称 "
    xSql = xSql & "     ,選択ﾌﾗｸﾞ "
    xSql = xSql & "     ,行番号"
    xSql = xSql & " ) "

    xSql = xSql & " SELECT"
    xSql = xSql & "      ? AS SESSIONID"
    xSql = xSql & "     ,? AS 作成日時"
    xSql = xSql & "     ,? AS サーバー名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "     ,? AS 企業CD"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & "     ,? AS 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    xSql = xSql & "     ,0 AS 営業所CD "
    xSql = xSql & "     ,'選択なし' AS 営業所名称 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.選択ﾌﾗｸﾞ, "
    xSql = xSql & "                (CASE WHEN M_FTP出荷ﾃﾞｰﾀ更新営業所設定.営業所CD IS NULL THEN 0 ELSE 1 END)) AS 選択ﾌﾗｸﾞ "
    xSql = xSql & "     ,0 AS 行番号 "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_仕入先 WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_FTP出荷ﾃﾞｰﾀ更新営業所設定 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     M_FTP出荷ﾃﾞｰﾀ更新営業所設定.仕入先CD = M_仕入先.仕入先CD "
    xSql = xSql & " AND M_FTP出荷ﾃﾞｰﾀ更新営業所設定.営業所CD = 0 "
    xSql = xSql & " AND M_FTP出荷ﾃﾞｰﾀ更新営業所設定.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.仕入先CD = M_仕入先.仕入先CD "
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.営業所CD = 0 "
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & " WHERE "
    xSql = xSql & "     M_仕入先.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT"
    xSql = xSql & "      ? AS SESSIONID"
    xSql = xSql & "     ,? AS 作成日時"
    xSql = xSql & "     ,? AS サーバー名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "     ,? AS 企業CD"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & "     ,M_仕入先営業所.仕入先CD "
    xSql = xSql & "     ,M_仕入先営業所.営業所CD "
    xSql = xSql & "     ,ISNULL(WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.営業所名称, "
    xSql = xSql & "            (ISNULL(M_取引設定_営業所情報.営業所名称 ,M_仕入先営業所.営業所名称))) AS 営業所名称 "
    xSql = xSql & "     ,ISNULL(WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.選択ﾌﾗｸﾞ, "
    xSql = xSql & "            (CASE WHEN M_FTP出荷ﾃﾞｰﾀ更新営業所設定.営業所CD IS NULL THEN 0 ELSE 1 END)) AS 選択ﾌﾗｸﾞ "
    xSql = xSql & "     ,ROW_NUMBER() OVER(ORDER BY M_仕入先営業所.営業所CD) AS 行番号 "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_仕入先営業所 WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_取引設定_営業所情報 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     M_取引設定_営業所情報.仕入先CD = M_仕入先営業所.仕入先CD "
    xSql = xSql & " AND M_取引設定_営業所情報.営業所CD = M_仕入先営業所.営業所CD "
    xSql = xSql & " AND M_取引設定_営業所情報.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     M_FTP出荷ﾃﾞｰﾀ更新営業所設定 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     M_FTP出荷ﾃﾞｰﾀ更新営業所設定.仕入先CD = M_仕入先営業所.仕入先CD "
    xSql = xSql & " AND M_FTP出荷ﾃﾞｰﾀ更新営業所設定.営業所CD = M_仕入先営業所.営業所CD "
    xSql = xSql & " AND M_FTP出荷ﾃﾞｰﾀ更新営業所設定.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "     WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & "     WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.仕入先CD = M_仕入先営業所.仕入先CD "
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.営業所CD = M_仕入先営業所.営業所CD "
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)             '企業CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & " WHERE "
    xSql = xSql & "     M_仕入先営業所.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)             '仕入先CD, numeric(8, 0)
    If apstrEigyoshoCodeFrom <> "" AND apstrEigyoshoCodeTo <> "" Then
        xSql = xSql & " AND M_仕入先営業所.営業所CD BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(apstrEigyoshoCodeFrom, 8,0)           '営業所CD, numeric(8, 0)
        Call xParameterList.AddNumeric(apstrEigyoshoCodeTo, 8,0)             '営業所CD, numeric(8, 0)
    ElseIf apstrEigyoshoCodeFrom <> "" Then
        xSql = xSql & " AND M_仕入先営業所.営業所CD >= ? "
        Call xParameterList.AddNumeric(apstrEigyoshoCodeFrom, 8,0)           '営業所CD, numeric(8, 0)
    ElseIf apstrEigyoshoCodeTo <> "" Then
        xSql = xSql & " AND M_仕入先営業所.営業所CD <= ? "
        Call xParameterList.AddNumeric(apstrEigyoshoCodeTo, 8,0)             '営業所CD, numeric(8, 0)
    End if
    If apstrEigyoshoName <> "" Then
        xSql = xSql & " AND (M_仕入先営業所.営業所名称 LIKE ? OR M_仕入先営業所.営業所略称 LIKE ? OR M_仕入先営業所.営業所ｶﾅ名称 LIKE ? OR M_取引設定_営業所情報.営業所名称 LIKE ? )"
        Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)    '営業所名称, varchar(50)
        Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)    '営業所名称, varchar(50)
        Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)    '営業所名称, varchar(50)
        Call xParameterList.AddVarchar("%" & apstrEigyoshoName & "%", 52)    '営業所名称, varchar(50)
    End if
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_eigyoshoMeisai.asp)")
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

Function afGetWork_CheckAllSearch()
'************************************************************************
'*  関数名      : Function afGetWork_CheckAllSearch
'*  機能概要    : M_FTP出荷ﾃﾞｰﾀ更新営業所設定から「全て選択」の有無を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWork_CheckAllSearch = False

    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "      企業CD "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_FTP出荷ﾃﾞｰﾀ更新営業所設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     仕入先CD = ? "
    xSql = xSql & " AND 企業CD = ? "
    xSql = xSql & " AND 営業所CD = 9999 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWork_CheckAllSearch(kensakuLoad_eigyoshoMeisai.asp)")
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

    ' 全て選択の有無でﾌﾗｸﾞ判断
    IF apMeisaiDBResult.RecordCnt > 0 Then
        aplngEigyoshoCheckAll = P_CON_EIGYOSHO_SETTING_CHECK_ALL_ON
    End if

    afGetWork_CheckAllSearch = True
    
End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngEigyoshoSettingRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_eigyoshoMeisai.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xlngEigyoshoCode
    Dim xlngSelectFlg
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngEigyoshoCode    = apRequestDataMap.GetLng("idEigyoshoCode_" & vIdx, 0)
    xlngSelectFlg       = apRequestDataMap.GetLng("chkEigyosho_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定 SET"
    xSql = xSql & " 選択ﾌﾗｸﾞ = ?"
    Call xParameterList.AddNumeric(xlngSelectFlg, 1, 0)             '選択ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " WHERE SESSIONID = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " AND 仕入先CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 営業所CD = ?"
    Call xParameterList.AddNumeric(xlngEigyoshoCode, 8,0)           '営業所CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_eigyoshoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定 SET"
    xSql = xSql & " 行番号 = 0"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_eigyoshoMeisai.asp)")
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
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定 SET"
    xSql = xSql & " 行番号 = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.SESSIONID"
    xSql = xSql & ",WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.作成日時"
    xSql = xSql & ",WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.営業所CD"
    xSql = xSql & ",WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.サーバー名"
    xSql = xSql & ",WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.企業CD"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.営業所CD"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定"
    xSql = xSql & " WHERE WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.SESSIONID = ?"
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.作成日時 = ?"
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.サーバー名 = ?"
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.企業CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.SESSIONID = WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.SESSIONID"
    xSql = xSql & " AND TMP.作成日時 = WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.作成日時"
    xSql = xSql & " AND TMP.サーバー名 = WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.サーバー名"
    xSql = xSql & " AND TMP.企業CD = WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.企業CD"
    xSql = xSql & " AND TMP.営業所CD = WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定.営業所CD"
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_eigyoshoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumber = True
    Case Else
        afUpdateWork_RowNumber = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
    xSql = xSql & " FROM WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 企業CD = ?"
    xSql = xSql & " AND 行番号 > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_eigyoshoMeisai.asp)")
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
    xSql = xSql & " SELECT"
    xSql = xSql & "      営業所CD "                         '1
    xSql = xSql & "     ,営業所名称 "                       '2
    xSql = xSql & "     ,選択ﾌﾗｸﾞ "                         '3
    xSql = xSql & "     ,行番号 "                           '4
    xSql = xSql & " FROM "
    xSql = xSql & "     WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     SESSIONID = ? "
    xSql = xSql & " AND 作成日時 = ? "
    xSql = xSql & " AND サーバー名 = ? "
    xSql = xSql & " AND 企業CD = ? "
    xSql = xSql & " AND 行番号 BETWEEN ? AND ? "
    xSql = xSql & " ORDER BY 行番号 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)            '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)              '行番号, numeric(4, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_eigyoshoMeisai.asp)")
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

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml()
'*  機能概要    : 処理結果HTMLの出力処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div id="divResult_EigyoshoSettingMeisaiSearch">
<% Call asCreateHtml_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_Result()
    End If
End Sub

Sub asCreateHtml_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Result()
'*  機能概要    : 処理結果HTMLの出力処理(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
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
<form id="frmResult_EigyoshoSettingMeisaiSearch">

<table id="tblEigyoshoPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_EigyoshoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_EigyoshoSettingMeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_EigyoshoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_EigyoshoSettingMeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngEigyoshoSettingCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_EigyoshoSettingMeisaiSearch(this);">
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
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_EigyoshoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_EigyoshoSettingMeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_EigyoshoSettingMeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_EigyoshoSettingMeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="hidEigyoshoSettingDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_EigyoshoSettingMeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrEigyoshoSearchMaxCount) %>
            <option value="<% cwStr(aparrEigyoshoSearchMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrEigyoshoSearchMaxCount(xIdx))) %>><% cwStr(aparrEigyoshoSearchMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border" id="tblResult_EigyoshoSettingMeisaiSearch">
<%
Call asCreateHtml_TableHeader()
Call asCreateHtml_TableField_AllSelect()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_TableField(xIdx)
    Next
End If
%>
</table>
<img src="<% cwStr(G_CON_IMG_BTN_SUB_TEMPSAVE) %>" id="imgTempSaveEigyoshoSetting" name="imgTempSaveEigyoshoSetting" class="img_button img_right" >

<input type="hidden" id="hidEigyoshoSettingMeisaiSearchResult"      value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidEigyoshoSettingWorkCreateDate"          value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngEigyoshoSettingRecordCnt"               value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidEigyoshoSettingCurrentPage"             value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidEigyoshoSettingMaxPage"                 value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidEigyoshoSettingSelectedKigyoCode"       value="<% cwStr(aplngSelectedKigyoCode) %>" />
<input type="hidden" id="lngEigyoshoSettingCheckAll"                value="<% cwStr(aplngEigyoshoCheckAll) %>" />
    
<input type="hidden" id="strSourceId" />

</form>
<%
End Sub


Sub asCreateHtml_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableHeader()
'*  機能概要    : 処理結果HTMLの出力処理（テーブルヘッダ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<thead>
    <tr>
        <td class="cell_header cell_center" width="50px" nowrap>選択</td>
        <td class="cell_header cell_center" width="100px" nowrap>営業所コード</td>
        <td class="cell_header cell_center" width="150px" nowrap>営業所名称</td>
    </tr>
</thead>
<%
End Sub

Sub asCreateHtml_TableField_AllSelect()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableField_AllSelect()
'*  機能概要    : 処理結果HTMLの出力処理（テーブル明細に「全ての営業所」を追加）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" value="1" id="chkEigyosho_ALL" name="chkEigyosho_ALL" />
    </td>
    <td class="cell_field cell_right" nowrap>
        
    </td>
    <td class="cell_field cell_left" nowrap>
        全ての営業所
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableField()
'*  機能概要    : 処理結果HTMLの出力処理（テーブル明細）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Const IDX_EIGYOSHO_CODE         = 0
    Const IDX_EIGYOSHO_NAME         = 1
    Const IDX_EIGYOSHO_SELECTED_FLG = 2
    Const IDX_ROWNUMBER             = 3
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_SELECTED_FLG, vIdx)) %>" " id="chkEigyosho_<% cwStr(vIdx) %>" name="chkEigyosho_<% cwStr(vIdx) %>" <% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_SELECTED_FLG, vIdx) = "1","checked","")) %>/>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_CODE, vIdx)) %>
        <input type="hidden" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_CODE, vIdx)) %>" " id="idEigyoshoCode_<% cwStr(vIdx) %>" name="idEigyoshoCode_<% cwStr(vIdx) %>" />
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_NAME, vIdx)) %> 
    </td>
</tr>

<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : 処理結果HTMLの出力処理（エラー時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
    Case Else
        '"サーバーエラーです。"
        xMessage = afGetMessage(G_CON_RESULT_CODE_NG)
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div class="messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
    <div class="forMessage" style="width:100%; text-align:center;"><% Response.Write xMessage %></div>
</div>
<input type="hidden" id="hidEigyoshoSettingMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
