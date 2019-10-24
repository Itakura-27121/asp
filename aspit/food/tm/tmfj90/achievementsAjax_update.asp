<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : achievementsAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim apRowCounts
    
    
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
    apRowCounts                 = apRequestDataMap.GetInt("intAchievementsSelectAtLine", 1)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    

    Call csOutputLogDebug("Main(achievementsAjax_update.asp)", "POSTデータ確認（DataMap）" , apblnConst_DebugMode)
    Call csOutputLogDebug("Main(achievementsAjax_update.asp)", "ログ名" & apRequestDataMap.GetStr("strLogName") , apblnConst_DebugMode)
    Call csOutputLogDebug("Main(achievementsAjax_update.asp)", "ソースID" & apRequestDataMap.GetStr("strSourceId") , apblnConst_DebugMode)
    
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afMain_Update = False
    
    '--------------------------------------------------------
    ' 実テーブルのDELETE-INSERT
    '--------------------------------------------------------
    If Not afDeleteTable_Achievements() Then
        Exit Function
    End If
    If Not afDeleteTable_RowCounts() Then
        Exit Function
    End If

    If Not afInsertTable_Achievements() Then
        Exit Function
    End If
    If Not afInsertTable_RowCounts() Then
        Exit Function
    End If
    
    afMain_Update = True
    
End Function



Function afDeleteTable_Achievements()
'************************************************************************
'*  関数名      : Function afDeleteTable_Achievements
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    Dim xlngKigyoCode
    Dim xintRowKubun
    Dim xstrAchievementsName
    Dim xintDisplayOrder
    Dim xintDisplayFlg
    Dim xlngUpdateKigyoCode
    Dim xintUpdateUserID
    Dim xstrUpdateDate
    
    Dim xSqlReturn
    
    afDeleteTable_Achievements = False

    xlngKigyoCode = cLng(Session("wk_ComCd"))

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_営業日報_実績項目設定] "
    xSql = xSql & "  WHERE 企業CD = ?"           '企業CD
    xSql = xSql & "  AND   ｶﾃｺﾞﾘ区分 = ?"        '画面で選択したカテゴリ

    Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)                                            '企業コード,   numeric(8)
    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("rdoSelectCategory"), 1, 0)             '選択カテゴリ, numeric(1)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteTable_Achievements(achievementsAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing
    
    afDeleteTable_Achievements = True
    
End Function

Function afDeleteTable_RowCounts()
'************************************************************************
'*  関数名      : Function afDeleteTable_RowCounts
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    Dim xlngKigyoCode
    
    Dim xSqlReturn
    
    afDeleteTable_RowCounts = False

    xlngKigyoCode = cLng(Session("wk_ComCd"))

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_営業日報_実績項目設定_列項目数] "
    xSql = xSql & "  WHERE 企業CD = ?"           '企業CD

    Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)                                            '企業コード,   numeric(8)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteTable_RowCounts(achievementsAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing

    afDeleteTable_RowCounts = True
    
End Function


Function afInsertTable_Achievements()
'************************************************************************
'*  関数名      : Function afInsertTable_Achievements
'*  機能概要    : 実テーブルの更新・追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Dim xlngRecordCnt
    Dim xIdx
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    afInsertTable_Achievements = False
    
    Call csOutputLogDebug("afInsertTable_Achievements(achievementsAjax_update.asp)", "INSERT処理開始" , apblnConst_DebugMode)
    '列設定テーブル分
    For xIdx = 0 To xlngRecordCnt - 1
        If Not afInsertTable_Achievements_Sub(xIdx) Then
            Exit Function
        End If
    Next
    
    afInsertTable_Achievements = True
End Function

Function afInsertTable_Achievements_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afInsertTable_Achievements_Sub
'*  機能概要    : 実テーブルの更新・追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    Dim xlngKigyoCode
    Dim xintCategoryKubun
    Dim xintKoumokuID
    Dim xstrDisplayName
    Dim xstrPosition
    Dim xstrLinkID

    Dim xlngUpdateKigyoCode
    Dim xintUpdateUserID
    Dim xstrUpdateDate
    
    afInsertTable_Achievements_Sub = False

    'まず表示位置を取得し、INSERT自体行うか判断する
    xstrPosition      = apRequestDataMap.GetStr("intAchievementsPosition_" & vIdx)
    if (xstrPosition = "") Then
        'データ登録不要（正常終了）
        afInsertTable_Achievements_Sub = True
        Exit Function
    End If
    

    xlngKigyoCode     = cLng(Session("wk_ComCd"))
    xintCategoryKubun = apRequestDataMap.GetInt("strCategoryKubun_" & vIdx, 0)
    xintKoumokuID     = apRequestDataMap.GetStr("strKoumokuID_" & vIdx)
    xstrDisplayName   = apRequestDataMap.GetStr("strAchievementsName_" & vIdx)
    
    xstrLinkID        = apRequestDataMap.GetStr("intAchievementsLink_" & vIdx)
    if (xstrLinkID = "0") Then
        xstrLinkID = ""
    End If

    xlngUpdateKigyoCode = cLng(Session("ComCd"))
    xintUpdateUserID    = (Session("LogonID"))
    xstrUpdateDate      = apstrWorkCreateDate

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_営業日報_実績項目設定] "
    xSql = xSql & " ( "
    xSql = xSql & "    企業CD "
    xSql = xSql & "  , ｶﾃｺﾞﾘ区分 "
    xSql = xSql & "  , 項目ID "
    xSql = xSql & "  , 実績項目表示名称 "
    xSql = xSql & "  , 表示位置 "
    xSql = xSql & "  , 機能ID "
    xSql = xSql & "  , 更新ﾕｰｻﾞ企業CD "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & " ) "
    xSql = xSql & " VALUES("
    xSql = xSql & "    ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & ")"
    
    Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)        '企業コード, numeric(8)
    Call xParameterList.AddNumeric(apRequestDataMap.GetStr("rdoSelectCategory"), 1, 0)    'カテゴリ区分, numeric(1) ※画面選択のオプションより取得
    Call xParameterList.AddNumeric(xintKoumokuID, 3, 0)        '項目ID, numeric(3)
    Call xParameterList.AddVarchar(xstrDisplayName, 30)        '実績項目表示名称, varchar(30)
    Call xParameterList.AddNumeric(xstrPosition, 2, 0)         '表示位置, numeric(2)
    Call xParameterList.AddVarchar(xstrLinkID, 5)              '機能ID(リンク先), varchar(5)
    Call xParameterList.AddNumeric(xlngUpdateKigyoCode, 8, 0)  '更新ユーザ企業コード, numeric(8)
    Call xParameterList.AddVarchar(xintUpdateUserID, 8)        '更新ユーザID, varchar(8)
    Call xParameterList.AddVarchar(xstrUpdateDate, 19)         '更新日, varchar(19)

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable_Achievements_Sub(achievementsAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing

    afInsertTable_Achievements_Sub = True
    
End Function


Function afInsertTable_RowCounts()
'************************************************************************
'*  関数名      : Function afInsertTable_RowCounts
'*  機能概要    : 実テーブルの更新・追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    Dim xlngKigyoCode
    Dim xintRowCounts

    Dim xlngUpdateKigyoCode
    Dim xintUpdateUserID
    Dim xstrUpdateDate
    
    afInsertTable_RowCounts = False

    xlngKigyoCode     = cLng(Session("wk_ComCd"))
    
    xintRowCounts     = apRowCounts

    xlngUpdateKigyoCode = cLng(Session("ComCd"))
    xintUpdateUserID    = (Session("LogonID"))
    xstrUpdateDate      = apstrWorkCreateDate

    Set xParameterList = New ParameterList
    'SQL文

    xSql = ""
    xSql = xSql & "INSERT INTO [M_営業日報_実績項目設定_列項目数] "
    xSql = xSql & " ( "
    xSql = xSql & "    企業CD "
    xSql = xSql & "  , 表示列項目数 "
    xSql = xSql & "  , 更新ﾕｰｻﾞ企業CD "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & " ) "
    xSql = xSql & " VALUES("
    xSql = xSql & "    ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & ")"

    Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)        '企業コード, numeric(8, 0)

    Call xParameterList.AddNumeric(xintRowCounts, 1, 0)        '1行表示数, numeric(1, 0)

    Call xParameterList.AddNumeric(xlngUpdateKigyoCode, 8, 0)  '更新ユーザ企業コード, numeric(8, 0)
    Call xParameterList.AddVarchar(xintUpdateUserID, 8)        '更新ユーザID, varchar(8)
    Call xParameterList.AddVarchar(xstrUpdateDate, 19)         '更新日, varchar(19)

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable_RowCounts(achievementsAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing
    
    afInsertTable_RowCounts = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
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
