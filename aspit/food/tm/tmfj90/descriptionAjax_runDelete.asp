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
'*  ファイル名  : descriptionAjax_runDelete.asp
'*  機能概要    : 削除処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    Const IDX_MENU_CD   = 0
    Const IDX_MENU_NAME = 1

    'Ajax内変数定義
    Dim apstrMenuSearch_targetDayYMD
    Dim apintMenuSearch_SelDisplayCount
    
    Dim apintRegistMode  '１：新規、２：更新、３：複写
    
    Dim apintSetupUnit   '０：企業、１：業態、２：店舗
    
    Dim apintGyotaiCd
    Dim apintTenpoCd
    
    Dim apPatternMy
    Dim apPatternOther
    
    Dim apintOtherPatternCnt
    Dim aptblOtherPatternTable()

    Dim apintExistTenpoMenu  '0：なし、1：あり

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    Call csOutputLogDebug("MAIN(descriptionAjax_runDelete.asp)", "【明細グループ設定削除開始】" , apblnConst_DebugMode)
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------------
    '固有情報の取得（DataMapより）
    '--------------------------------------------------------
    If afSet_NeedItems() Then
    
    End If
    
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
    If afMain_Delete() Then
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
    Call asCreateJSON_MeisaiDelete()
    
    Set apRequestDataMap = Nothing

    Call csOutputLogDebug("MAIN(descriptionAjax_menusearchLayer.asp)", "【メニュー検索表示Ajax終了】" , apblnConst_DebugMode)
    


Function afSet_NeedItems()
'************************************************************************
'*  関数名      : Function afSet_NeedItems()
'*  機能概要    : POSTデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    afSet_NeedItems = false


    apintRegistMode = apRequestDataMap.GetInt("hidRegistMode", 0)
    
    If apintRegistMode = P_CON_REGIST_MODE_UPD Then
        '更新の場合は、hiddenからもってくる
        apintGyotaiCd  = apRequestDataMap.GetInt("hidSelectedGyotai", 0)
        apintTenpoCd   = apRequestDataMap.GetInt("hidSelectedTenpo", 0)

        If apintGyotaiCd = 0 and apintTenpoCd = 0 Then
            apintSetupUnit = P_CON_DATA_KUBUN_KIGYO
        ElseIf apintGyotaiCd <> 0 Then
            apintSetupUnit = P_CON_DATA_KUBUN_GYOTAI
        ElseIf apintTenpoCd <> 0 Then
            apintSetupUnit = P_CON_DATA_KUBUN_TENPO
        End If

    Else
        '新規、複写の場合は、画面設置各オブジェクトからもってくる
        apintSetupUnit = apRequestDataMap.GetInt("intSetupUnitSelect_Name", 0)
        apintGyotaiCd  = apRequestDataMap.GetInt("idGyotaiSelector_Unique", 0)
        apintTenpoCd   = apRequestDataMap.GetInt("idTenpoSelector_Unique", 0)

    End If

    apPatternMy = apRequestDataMap.GetInt("intPatternSelect_Name", 1)
    if apPatternMy = 1 then
        apPatternOther = 2
    else
        apPatternOther = 1
    End if

    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    
    afSet_NeedItems = true
    
    
End Function

Function afMain_Delete()
'************************************************************************
'*  関数名      : Function afMain_Delete()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    afMain_Delete = False
    
    '--------------------------------------------------------
    ' 別パターンデータ存在チェック取得
    '--------------------------------------------------------
    If Not afGet_OtherPatternInfo() Then
        Exit Function
    End If
    
    If (apintOtherPatternCnt <> 0) Then
        If Not afUpdateEndDate_OtherPattern() Then
            Exit Function
        End If
    End If

    If Not afDeleteMeisai() Then
        Exit Function
    End If
    
    afMain_Delete = True
    
End Function


Function afGet_OtherPatternInfo()
'************************************************************************
'*  関数名      : Function afGet_OtherPatternInfo()
'*  機能概要    : 事前処理／同一対象の別パターン情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************

    Dim xSql
    Dim xParameterList

    afGet_OtherPatternInfo = false
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql + " SELECT "
    xSql = xSql + "   TOP 1  "
    xSql = xSql + "     ﾊﾟﾀｰﾝ使用開始日 "
    xSql = xSql + "   , ﾊﾟﾀｰﾝ使用終了日 "
    xSql = xSql + " FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql + " WHERE "
    xSql = xSql + "   企業CD = ? "
    xSql = xSql + "   AND 業態CD = ? "
    xSql = xSql + "   AND 店舗CD = ? "
    xSql = xSql + "   AND ﾊﾟﾀｰﾝCD = ? "
    
    'パラメタ設定
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)               '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apintGyotaiCD, 4, 0)                     '業態コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)                      '店舗コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apPatternOther, 1, 0)                    'パターンコード（自分じゃないほう）, numeric(1, 0)

    'SQL文
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintOtherPatternCnt, aptblOtherPatternTable, "afGet_OtherPatternInfo(descriptionAjax_runDelete.asp)", apstrLogName, apblnConst_DebugMode)

    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintOtherPatternCnt = 0
        Erase aptblOtherPatternTable
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGet_OtherPatternInfo = true
    
End Function



Function afUpdateEndDate_OtherPattern()
'************************************************************************
'*  関数名      : Function afUpdateEndDate_OtherPattern
'*  機能概要    : 別パターンの終了日更新
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateEndDate_OtherPattern = false

    If apintOtherPatternCnt = 0 Then
        Call csOutputLogDebug("MAIN(descriptionAjax_runDelete.asp)", "更新対象データ無し（別パターン登録なし）", apblnConst_DebugMode)
        afUpdateEndDate_OtherPattern  = true
        Exit function
    End If
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql + " UPDATE M_営業日報_明細設定 "
    xSql = xSql + " SET "
    xSql = xSql + "   ﾊﾟﾀｰﾝ使用終了日 = ? "
    xSql = xSql + "   , 更新ﾕｰｻﾞ企業CD = ? "
    xSql = xSql + "   , ﾕｰｻﾞID = ? "
    xSql = xSql + "   , 更新日付 = ? "
    xSql = xSql + " WHERE "
    xSql = xSql + "       企業CD = ? "
    xSql = xSql + "   AND 業態CD = ? "
    xSql = xSql + "   AND 店舗CD = ? "
    xSql = xSql + "   AND ﾊﾟﾀｰﾝCD = ? "

    'パラメタ設定
    '更新内容
    Call xParameterList.AddVarchar("9999/99/99", 10)               'ﾊﾟﾀｰﾝ使用終了日, varchar(10)
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)      '企業コード, numeric(8, 0)
    Call xParameterList.AddVarchar(Session("LogonID"), 8)          'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)        '作成日時, varchar(19)

    '条件
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)      '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apintGyotaiCD, 4, 0)            '業態コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)             '店舗コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apPatternOther, 1, 0)           'ﾊﾟﾀｰﾝCD, numeric(1, 0)
    
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateEndDate_OtherPattern(descriptionAjax_runDelete.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
    Set xParameterList = Nothing

    afUpdateEndDate_OtherPattern = true
    
End Function

Function afDeleteMeisai()
'************************************************************************
'*  関数名      : Function afDeleteMeisai
'*  機能概要    : 実テーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCntWork
    
    aplngRecordCnt = 0  '検索HIT数（画面表示数で絞ったあとの件数）
    aplngDataCount = 0  '最大HIT数（画面表示数で絞る前のCOUNT件数）

    afDeleteMeisai = false
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM M_営業日報_明細設定 "
    xSql = xSql + " WHERE "
    xSql = xSql + "       企業CD = ? "
    xSql = xSql + "   AND 業態CD = ? "
    xSql = xSql + "   AND 店舗CD = ? "
    xSql = xSql + "   AND ﾊﾟﾀｰﾝCD = ? "

    '条件
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)      '企業コード, numeric(8, 0)
    Call xParameterList.AddNumeric(apintGyotaiCD, 4, 0)            '業態コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)             '店舗コード, numeric(4, 0)
    Call xParameterList.AddNumeric(apPatternMy, 1, 0)              'ﾊﾟﾀｰﾝCD, numeric(1, 0)
    
    If Not cfExecSql_Param(xSql, xParameterList, xCntWork, "afDeleteMeisai(descriptionAjax_runDelete.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xCntWork)
    Set xParameterList = Nothing

    afDeleteMeisai = true
    
End Function


Sub asCreateJSON_MeisaiDelete()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiDelete()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    Dim xMessage

    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"削除が終了しました。"
        xMessage = MSG_INF002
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

