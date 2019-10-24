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
'*  ファイル名  : categoryAjax_update.asp
'*  機能概要    : 見出し（カテゴリ）更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    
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
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    Call csOutputLogDebug("Main(categoryAjax_update.asp)", "ログ名" & apRequestDataMap.GetStr("strLogName") , apblnConst_DebugMode)
    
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
    If Not afDeleteTable() Then
        Exit Function
    End If
    If Not afInsertTable() Then
        Exit Function
    End If
    
    afMain_Update = True
    
End Function


Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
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
    Dim xintCategoryKubun
    Dim xstrCategoryName
    Dim xintDisplayOrder
    Dim xintDisplayFlg
    Dim xlngUpdateKigyoCode
    Dim xintUpdateUserID
    Dim xstrUpdateDate
    
    Dim xSqlReturn
    
    afDeleteTable = False

    Call csOutputLogDebug("afDeleteTable(categoryAjax_update.asp)", err.Description , apblnConst_DebugMode)
    
    xlngKigyoCode = cLng(Session("wk_ComCd"))

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [M_営業日報_ｶﾃｺﾞﾘ] WHERE"
    xSql = xSql & "  企業CD = ?"           '企業CD

    Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)        '企業コード, numeric(8)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteTable(categoryAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing

    afDeleteTable = True
    
End Function




Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルの更新・削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Dim xlngRecordCnt
    Dim xIdx
    
    xlngRecordCnt = CInt(P_CON_CATEGORY_MEISAI_LINECOUNT)
    afInsertTable = False
    
    Call csOutputLogDebug("afInsertTable(categoryAjax_update.asp)", "INSERT処理開始" , apblnConst_DebugMode)
    For xIdx = 0 To xlngRecordCnt - 1
        If Not afInsertTable_Sub(xIdx) Then
            Exit Function
        End If
    Next
    
    afInsertTable = True
End Function

Function afInsertTable_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afInsertTable_Sub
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
    Dim xintCategoryKubun
    Dim xstrCategoryName
    Dim xstrDisplayOrder
    Dim xintDisplayOrder
    Dim xintDisplayFlg
    Dim xlngUpdateKigyoCode
    Dim xintUpdateUserID
    Dim xstrUpdateDate
    
    afInsertTable_Sub = False

    Call csOutputLogDebug("afInsertTable_Sub(categoryAjax_update.asp)", err.Description , apblnConst_DebugMode)
    
    xlngKigyoCode = cLng(Session("wk_ComCd"))
    xintCategoryKubun = CInt(vIdx)
    xstrCategoryName = apRequestDataMap.GetStr("strCategoryName_" & vIdx)
    xstrDisplayOrder = apRequestDataMap.GetStr("strDisplayOrder_" & vIdx)
    if (xstrDisplayOrder = "") Then
        xintDisplayOrder = 99
    Else
        xintDisplayOrder = apRequestDataMap.GetInt("strDisplayOrder_" & vIdx, 0)
    End If
    xintDisplayFlg = apRequestDataMap.GetInt("blnDisplayFlg_" & vIdx, 0)
    xlngUpdateKigyoCode = cLng(Session("ComCd"))
    xintUpdateUserID = (Session("LogonID"))
    xstrUpdateDate = apstrWorkCreateDate

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_営業日報_ｶﾃｺﾞﾘ] "
    xSql = xSql & "( "
    xSql = xSql & "   企業CD "
    xSql = xSql & " , ｶﾃｺﾞﾘ区分 "
    xSql = xSql & " , ｶﾃｺﾞﾘ名称 "
    xSql = xSql & " , 表示順 "
    xSql = xSql & " , 表示制御ﾌﾗｸﾞ "
    xSql = xSql & " , 更新ﾕｰｻﾞ企業CD "
    xSql = xSql & " , ﾕｰｻﾞID "
    xSql = xSql & " , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & " VALUES("
    xSql = xSql & "    ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & "  , ?"
    xSql = xSql & ")"

    Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)        '企業コード, numeric(8)
    Call xParameterList.AddNumeric(xintCategoryKubun, 2, 0)    'カテゴリ区分, numeric(2)
    Call xParameterList.AddVarchar(xstrCategoryName, 50)       'カテゴリ名称, varchar(50)
    Call xParameterList.AddNumeric(xintDisplayOrder, 2, 0)     '表示順, numeric(2)
    Call xParameterList.AddNumeric(xintDisplayFlg, 1, 0)       '表示制御フラグ, bit
    Call xParameterList.AddNumeric(xlngUpdateKigyoCode, 8, 0)  '更新ユーザ企業コード, numeric(8)
    Call xParameterList.AddVarchar(xintUpdateUserID, 8)        '更新ユーザID, varchar(8)
    Call xParameterList.AddVarchar(xstrUpdateDate, 19)         '更新日, varchar(19)

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable_Sub(categoryAjax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing

    afInsertTable_Sub = True
    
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
