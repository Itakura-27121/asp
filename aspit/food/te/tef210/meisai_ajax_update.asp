<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef210/const.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_jinkenhi_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 21.10.6  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 松尾
'************************************************************************
    Dim apstrUpdateDate             '更新日付'
    Dim apintResultCode_TotalInfo   '総計取得情報の結果コード'
    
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
    apstrLogName          = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate   = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateTargetKikanFrom = apRequestDataMap.GetStr("targetKikanFrom")
    apdateTargetKikanTo   = apRequestDataMap.GetStr("targetKikanTo")
    aplngKigyo            = apRequestDataMap.GetLng("lngKigyo", aplngLogonKigyoCd)
    apintTenpoCd          = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBusho            = apRequestDataMap.GetInt("intBusho", 0)
    apstrLastUpdateDate   = apRequestDataMap.GetStr("strLastUpdateDate")
    apintFcMode           = apRequestDataMap.GetInt("intFcMode", G_CON_FC_MODE_NORMAL)
    apstrUpdateDate = cfSetDatetime()
    apintResultCode = G_CON_RESULT_CODE_NG
    apintResultCode_TotalInfo = G_CON_RESULT_CODE_NO_DATA
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiUpdate()
    If apRequestDataMap.GetStr("strButtonName") = "imgCmdUpdateAndShow" Then
        apstrTotalWorkTime       = "0.00"
        apstrTotalShiftJinkenHi  = "0"
        apstrRateOfShiftJinkenHi = "0.00"
        If afGetTotalInfo() Then
            apintResultCode_TotalInfo = G_CON_RESULT_CODE_SUCCESSFUL
        Else
            apintResultCode_TotalInfo = G_CON_RESULT_CODE_NG
        End If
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
    
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    
    '--------------------------------------------------------
    ' 人件費計算を実施（計算が必要な場合だけ実施）
    '--------------------------------------------------------
    If Not afUpdateWork_TargetFlag() Then
        Exit Sub
    End If
    Select Case afSelectExistWork_TargetFlag()
    Case SQL_NG
        Exit Sub
    Case SQL_DATA_NONE
    Case Else
        If Not afUpdateWork_CaluculateJinkenhi(0, apdateTargetKikanFrom, apdateTargetKikanTo) Then
            Exit Sub
        End If
        If Not afDelete_WE_JininHaichiF(aplngKigyo, 0, "", "") Then
            Exit Sub
        End If
        If Not afInsert_WE_JininHaichiF(aplngKigyo, 0, "", "") Then
            Exit Sub
        End If
        If Not afDelete_WE_KintaiF(aplngKigyo, 0, "", "") Then
            Exit Sub
        End If
        If Not afInsert_WE_KintaiF(aplngKigyo, 0, "", "") Then
            Exit Sub
        End If
    End Select
    
    '--------------------------------------------------------
    ' [WE_月給人件費F]の登録
    '--------------------------------------------------------
    If Not afDelete_WE_GekkyuJinkenhiF() Then
        Exit Sub
    End If
    If Not afInsert_WE_GekkyuJinkenhiF() Then
        Exit Sub
    End If
    
    objConn.BeginTrans
    
    '--------------------------------------------------------
    ' [WE_人員配置F]⇒[E_人員配置F]
    '--------------------------------------------------------
    If Not(afUpdate_E_JininHaichiF()) Then
        objConn.RollbackTrans
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_勤怠F]⇒[E_勤怠F]
    '--------------------------------------------------------
    If Not(afUpdate_E_KintaiF()) Then
        objConn.RollbackTrans
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [E_月給人件費]の更新（※te/common共通関数）
    '--------------------------------------------------------
    If Not cfKoushinGekkyuFileFromWork(Session.SessionID, apstrWorkCreateDate) Then
        objConn.RollbackTrans
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [PE_公休ｼﾌﾄ登録]の実行（月給者の公休データ作成）
    '--------------------------------------------------------
    If Not afExecutePEKoukyuShift() Then
        objConn.RollbackTrans
        Exit Sub
    End If
    
    If err<>0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(Err.Number, "asMain_MeisaiUpdate(meisai_ajax_update.asp):" & Err.Description, "Error", apstrLogName)
        objConn.RollbackTrans
        Exit Sub
    End If
    
    objConn.CommitTrans
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{" & afWrapStr("intResultCode")     & ":" & afWrapVal(apintResultCode)
    Response.Write "," & afWrapStr("strResultMessage")  & ":" & afWrapStr(xMessage)
    Response.Write "," & afWrapStr("strUpdateDate")     & ":" & afWrapStr(apstrUpdateDate)
    Response.Write "," & afWrapStr("intResultCode_TotalInfo")   & ":" & afWrapVal(apintResultCode_TotalInfo)
    Response.Write "," & afWrapStr("strTotalWorkTime")          & ":" & afWrapStr(apstrTotalWorkTime)
    Response.Write "," & afWrapStr("strTotalShiftJinkenHi")     & ":" & afWrapStr(apstrTotalShiftJinkenHi)
    Response.Write "," & afWrapStr("strRateOfShiftJinkenHi")    & ":" & afWrapStr(apstrRateOfShiftJinkenHi)
    Response.Write "}"
End Sub



'******
'*----- サブルーチン関数群
'******

Function afUpdate_E_JininHaichiF()
'************************************************************************
'*  関数名      : Function afUpdate_E_JininHaichiF
'*  機能概要    : [WE_人員配置F]⇒[E_人員配置F]
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdate_E_JininHaichiF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [E_人員配置F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = [E_人員配置F].[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = [E_人員配置F].[年月日]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = [E_人員配置F].[企業CD]"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_E_JininHaichiF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    xParameterList.Clear()
    
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [E_人員配置F] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ",[交通費]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ",[交通費]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID:Varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)         '更新日付:Varchar(19)
    xSql = xSql & " FROM [WE_人員配置F]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    xSql = xSql & " AND [勤務区分] <> 2"                        '公休のレコードは作成しない
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_E_JininHaichiF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdate_E_JininHaichiF = True
    
End Function

Function afUpdate_E_KintaiF()
'************************************************************************
'*  関数名      : Function afUpdate_E_KintaiF
'*  機能概要    : [WE_勤怠F]⇒[E_勤怠F]
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdate_E_KintaiF = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [E_勤怠F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = [E_勤怠F].[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = [E_勤怠F].[年月日]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = [E_勤怠F].[企業CD]"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_E_KintaiF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    xParameterList.Clear()
    
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [E_勤怠F]"
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[休憩1開始時間]"
    xSql = xSql & ",[休憩1終了時間]"
    xSql = xSql & ",[休憩2開始時間]"
    xSql = xSql & ",[休憩2終了時間]"
    xSql = xSql & ",[休憩3開始時間]"
    xSql = xSql & ",[休憩3終了時間]"
    xSql = xSql & ",[実労働時間]"
    xSql = xSql & ",[全休憩時間]"
    xSql = xSql & ",[残業時間]"
    xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[休憩1開始時間]"
    xSql = xSql & ",[休憩1終了時間]"
    xSql = xSql & ",[休憩2開始時間]"
    xSql = xSql & ",[休憩2終了時間]"
    xSql = xSql & ",[休憩3開始時間]"
    xSql = xSql & ",[休憩3終了時間]"
    xSql = xSql & ",[実労働時間]"
    xSql = xSql & ",[全休憩時間]"
    xSql = xSql & ",[残業時間]"
    xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID:Varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)         '更新日付:Varchar(19)
    xSql = xSql & " FROM [WE_勤怠F]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_E_KintaiF(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdate_E_KintaiF = True
    
End Function

Function afExecutePEKoukyuShift()
'************************************************************************
'*  関数名      : Function afExecutePEKoukyuShift
'*  機能概要    : [PE_公休ｼﾌﾄ登録]の実行（月給者の公休データ作成）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xListCnt
    Dim xListTbl()
    Dim xGatsudoFrom
    Dim xGatsudoTo
    Dim xTargetDateFrom
    Dim xTargetDateTo
    Dim xTempDate
    Dim xIdx
    
    afExecutePEKoukyuShift = False
    
    Set xParameterList = New ParameterList
    'SQL文(対象社員データ取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " シフトデータ.[企業CD]"
    xSql = xSql & ",シフトデータ.[社員CD]"
    xSql = xSql & ",CASE WHEN シフトデータ.[社員区分] = 0"
    xSql = xSql & " THEN [VM_店舗別勤怠設定].[締日]"
    xSql = xSql & " ELSE [VM_店舗別勤怠設定].[締日PA]"
    xSql = xSql & " END AS 締日"
    xSql = xSql & ",CASE WHEN シフトデータ.[社員区分] = 0 "
    xSql = xSql & " THEN [VM_店舗別勤怠設定].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " ELSE [VM_店舗別勤怠設定].[月度ﾌﾗｸﾞPA]"
    xSql = xSql & " END AS 月度ﾌﾗｸﾞ "
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[所属店舗CD]"
    xSql = xSql & ",[WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員区分]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " INNER JOIN [M_社員]"
    xSql = xSql & " ON [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = [M_社員].[企業CD] "
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = [M_社員].[社員CD] "
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [M_社員].[給与区分] = 0"    '※月給者
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    xSql = xSql & ") AS シフトデータ"
    xSql = xSql & " INNER JOIN [VM_店舗別勤怠設定]"
    xSql = xSql & " ON [VM_店舗別勤怠設定].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [VM_店舗別勤怠設定].[店舗CD] = シフトデータ.[所属店舗CD]"
    xSql = xSql & " WHERE [VM_店舗別勤怠設定].[月給計上] = 0"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "afExecutePEKoukyuShift(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afExecutePEKoukyuShift(meisai_ajax_update.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
    Case Else
        'SQL_SUCCESS
        For xIdx = 0 To Ubound(xListTbl, 2)
            '月度を取得
            Call csGetGetudo(apdateTargetKikanFrom, xListTbl(2,xIdx), xListTbl(3,xIdx), xGatsudoFrom)
            Call csGetGetudo(apdateTargetKikanTo, xListTbl(2,xIdx), xListTbl(3,xIdx), xGatsudoTo)
            '月度開始日・終了日取得
            Call csGetGetudoDate(xGatsudoFrom, xListTbl(2,xIdx), xListTbl(3,xIdx), xTargetDateFrom, xTempDate)
            Call csGetGetudoDate(xGatsudoTo, xListTbl(2,xIdx), xListTbl(3,xIdx), xTempDate, xTargetDateTo)
            xSql = ""
            xSql = xSql & "PE_公休ｼﾌﾄ登録"
            xSql = xSql & " " & xListTbl(0,xIdx)
            xSql = xSql & "," & xListTbl(1,xIdx)
            xSql = xSql & ",'" & xTargetDateFrom & "'"
            xSql = xSql & ",'" & xTargetDateTo & "'"
            xSql = xSql & ",'" & apstrLogonUserId & "'"
            
            On Error Resume Next
            
            objConn.EXECUTE xSql
            If err<>0 Then
                Call csOutputLogTxt(err.number, "afExecutePEKoukyuShift(meisai_ajax_update.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrLogName)
                apintResultCode = G_CON_RESULT_CODE_NG
                Set xParameterList = Nothing
                Exit Function
            End If
            
            On Error GoTo 0
        Next
    End Select
    Set xParameterList = Nothing
    
    afExecutePEKoukyuShift = True
    
End Function
%>
