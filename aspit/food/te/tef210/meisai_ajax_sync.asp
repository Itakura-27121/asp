<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef210/const.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_jinkenhi_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisai_ajax_sync.asp
'*  機能概要    : データメンテナンス用のajax処理
'*  備考        : 以下のイベントを起点に、画面の情報をDBに反映する。
'*              : 起点イベントは以下の３つ。
'*              : ・チェックボックス押下時（※人件費計算あり）
'*              : ・レイヤの設定ボタン押下時（※人件費計算あり）
'*              : ・申請（休暇）一括反映ボタン押下時
'*              : 同期対象のテーブルは以下の３つ。
'*              : ・[WE_ｼﾌﾄﾃﾞｰﾀ更新F]
'*              : ・[WE_人員配置F]
'*              : ・[WE_勤怠F]
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*              : Rev 21.10.6  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 松尾
'************************************************************************
    Dim apShainCd       '表示用社員CD
    Dim apNaibuShainCd  '内部用社員CD
    Dim apintSyncType
    Dim apTargetDate_F
    Dim apTargetDate_T
    Dim apWorkKubun
    Dim apPatternCd
    Dim apWorkTime_F
    Dim apWorkTime_T
    Dim apRestTime1_F
    Dim apRestTime1_T
    Dim apRestTime2_F
    Dim apRestTime2_T
    Dim apRestTime3_F
    Dim apRestTime3_T
    Dim apOuenCount
    Dim apIsMaster
    Dim apstrKey
    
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
    apintSyncType         = apRequestDataMap.GetInt("intSyncType", P_CON_SYNC_TYPE_DAY)
    apstrWorkCreateDate   = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateTargetKikanFrom = apRequestDataMap.GetStr("targetKikanFrom")
    apdateTargetKikanTo   = apRequestDataMap.GetStr("targetKikanTo")
    aplngKigyo            = apRequestDataMap.GetLng("lngKigyo", aplngLogonKigyoCd)
    apintTenpoCd          = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBusho            = apRequestDataMap.GetInt("intBusho", 0)
    apShainCd             = apRequestDataMap.GetStr("shainCd")
    apTargetDate_F        = apRequestDataMap.GetStr("targetDate_F")
    apTargetDate_T        = apRequestDataMap.GetStr("targetDate_T")
    apWorkKubun           = apRequestDataMap.GetInt("workKubun", 2)
    apPatternCd           = apRequestDataMap.GetInt("patternCd", 0)
    apWorkTime_F          = apRequestDataMap.GetStr("workTime_F")
    apWorkTime_T          = apRequestDataMap.GetStr("workTime_T")
    apRestTime1_F         = apRequestDataMap.GetStr("restTime1_F")
    apRestTime1_T         = apRequestDataMap.GetStr("restTime1_T")
    apRestTime2_F         = apRequestDataMap.GetStr("restTime2_F")
    apRestTime2_T         = apRequestDataMap.GetStr("restTime2_T")
    apRestTime3_F         = apRequestDataMap.GetStr("restTime3_F")
    apRestTime3_T         = apRequestDataMap.GetStr("restTime3_T")
    apOuenCount           = apRequestDataMap.GetInt("ouenCount", 0)
    apIsMaster            = apRequestDataMap.GetStr("isMaster")
    apstrKey              = apRequestDataMap.GetStr("strKey")
    apintFcMode           = apRequestDataMap.GetInt("intFcMode", G_CON_FC_MODE_NORMAL)
    apintResultCode = G_CON_RESULT_CODE_NG
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    '--------------------------------------------------
    ' 表示用社員CDから内部用社員CDを取得
    '--------------------------------------------------
    apNaibushainCd = 0
    If apShainCd > 0 Then
        If afSelectNaibuShainCd() = False Then
            Response.End
        End If
    End If
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Select Case apintSyncType
    Case P_CON_SYNC_TYPE_DAY, P_CON_SYNC_TYPE_JYUGYOIN
        Call asMain_Sync()
    Case P_CON_SYNC_TYPE_REST_APPLY
        Call asMain_SyncRestApply()
    End Select
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_Sync()
    Set apRequestDataMap = Nothing
    
Sub asMain_Sync()
'************************************************************************
'*  関数名      : Sub asMain_Sync()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xWorkTime_F
    Dim xWorkTime_T
    
    '--------------------------------------------------------
    ' [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の事前削除(応援レコードまたは、応援のある日付を除く)
    '--------------------------------------------------------
    If Not afDeleteWork_WithoutOuen() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の作成
    '--------------------------------------------------------
    If Not afInsertWork_ShiftPatternDayData() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 人件費計算を実施
    '--------------------------------------------------------
    If Not afUpdateWork_CaluculateJinkenhi(apShainCd, apTargetDate_F, apTargetDate_T) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_人員配置F]の更新
    '--------------------------------------------------------
    If Not afDelete_WE_JininHaichiF(aplngKigyo, apNaibuShainCd, apTargetDate_F, apTargetDate_T) Then
        Exit Sub
    End If
    If Not afInsert_WE_JininHaichiF(aplngKigyo, apShainCd, apTargetDate_F, apTargetDate_T) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_勤怠F]の更新
    '--------------------------------------------------------
    If Not afDelete_WE_KintaiF(aplngKigyo, apNaibuShainCd, apTargetDate_F, apTargetDate_T) Then
        Exit Sub
    End If
    If Not afInsert_WE_KintaiF(aplngKigyo, apShainCd, apTargetDate_F, apTargetDate_T) Then
        Exit Sub
    End If
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    If err<>0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(Err.Number, "asMain_Sync(meisai_ajax_sync.asp):" & Err.Description, "Error", apstrLogName)
    End If
    
End Sub


Sub asCreateJSON_Sync()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Sync()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% = apintResultCode %>
,"strKey"           : "<% = apstrKey %>"
}
<%
End Sub



'******
'*----- サブルーチン関数群
'******

Function afSelectNaibuShainCd()
'************************************************************************
'*  関数名      : Function afSelectNaibuShainCd
'*  機能概要    : 表示用社員CDをもとに、通常の社員CD（内部用社員CD）を取得する
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xData
    
    afSelectNaibuShainCd = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [社員CD] AS 内部用社員CD"
    xSql = xSql & "  FROM [M_社員] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_社員].[企業CD] = ?"
    xSql = xSql & "   AND [M_社員].[表示用社員CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apShainCd, 8, 0)         '表示用社員CD:Numeric(8, 0)
    
    Select Case cfSelectFirstData_CPT(xSql, xParameterList, xData, "afSelectNaibuShainCd(meisai_search_sync.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afSelectNaibuShainCd(meisai_search_sync.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_SUCCESS
        apNaibuShainCd = CLng(xData)
    End Select
    Set xParameterList = Nothing
    
    afSelectNaibuShainCd = True
    
End Function


Function afDeleteWork_WithoutOuen()
'************************************************************************
'*  関数名      : Function afDeleteWork_WithoutOuen
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の事前削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 日単位のDB同期の場合、応援データを除く
'*              : 従業員単位のDB同期の場合、応援データがある日付を除く
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteWork_WithoutOuen = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [表示用社員CD] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apShainCd, 8, 0)             '表示用社員CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '年月日:Varchar(10)
    Select Case apintSyncType
    Case P_CON_SYNC_TYPE_DAY
        '日単位のDB同期の場合、応援データを除く
        If apintBusho = 0 Then
            xSql = xSql & " AND [店舗CD] = ?"
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Else
            xSql = xSql & " AND ([店舗CD] = ? AND [部署CD] = ?)"
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
        End If
    Case P_CON_SYNC_TYPE_JYUGYOIN
        '従業員単位のDB同期の場合、退職データ・応援データがある日付を除く
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
        xSql = xSql & " WHERE TMP.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
        xSql = xSql & " AND TMP.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
        xSql = xSql & " AND TMP.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
        xSql = xSql & " AND TMP.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
        xSql = xSql & " AND TMP.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
        xSql = xSql & " AND TMP.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
        If apintBusho = 0 Then
            xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ?)"
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Else
            xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
        End If
        xSql = xSql & ")"
    End Select
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_WithoutOuen(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_WithoutOuen = True
    
End Function


Function afInsertWork_ShiftPatternDayData()
'************************************************************************
'*  関数名      : Function afInsertWork_ShiftPatternDayData
'*  機能概要    : 画面指定内容から対応するワークテーブルにデータを登録する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xintJugyoinCnt
    Dim xarrJugyoinData()
    
    afInsertWork_ShiftPatternDayData = False
    
    If apIsMaster Then
        '勤務区分(従業員マスタ)
        If Not afGetJugyoinData(xintJugyoinCnt, xarrJugyoinData) Then
            Exit Function
        End If
        If Not afInsertWork_ShiftPatternDayData_IsMaster(1, xarrJugyoinData) Then
            Exit Function
        End If
        If Not afInsertWork_ShiftPatternDayData_IsMaster(2, xarrJugyoinData) Then
            Exit Function
        End If
        If Not afInsertWork_ShiftPatternDayData_IsMaster(3, xarrJugyoinData) Then
            Exit Function
        End If
        If Not afInsertWork_ShiftPatternDayData_IsMaster(4, xarrJugyoinData) Then
            Exit Function
        End If
    Else
        If apRestTime1_F = "" Then
            If (apWorkTime_F <> "" And apWorkTime_T <> "") Or apOuenCount = 0 Then
                '出勤時刻～退勤時刻
                If Not afInsertWork_ShiftPatternDayData_ByWorkTime(1, apWorkTime_F, apWorkTime_T) Then
                    Exit Function
                End If
            End If
        Else
            '出勤時刻～休憩１開始時刻
            If Not afInsertWork_ShiftPatternDayData_ByWorkTime(1, apWorkTime_F, apRestTime1_F) Then
                Exit Function
            End If
            If apRestTime2_F = "" Then
                '休憩１終了時刻～退勤時刻
                If Not afInsertWork_ShiftPatternDayData_ByWorkTime(2, apRestTime1_T, apWorkTime_T) Then
                    Exit Function
                End If
            Else
                '休憩１終了時刻～休憩２開始時刻
                If Not afInsertWork_ShiftPatternDayData_ByWorkTime(2, apRestTime1_T, apRestTime2_F) Then
                    Exit Function
                End If
                If apRestTime3_F = "" Then
                    '休憩２終了時刻～退勤時刻
                    If Not afInsertWork_ShiftPatternDayData_ByWorkTime(3, apRestTime2_T, apWorkTime_T) Then
                        Exit Function
                    End If
                Else
                    '休憩２終了時刻～休憩３開始時刻
                    If Not afInsertWork_ShiftPatternDayData_ByWorkTime(3, apRestTime2_T, apRestTime3_F) Then
                        Exit Function
                    End If
                    '休憩３終了時刻～退勤時刻
                    If Not afInsertWork_ShiftPatternDayData_ByWorkTime(4, apRestTime3_T, apWorkTime_T) Then
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    
    afInsertWork_ShiftPatternDayData = True
    
End Function


Function afGetJugyoinData(ByRef rListCnt, ByRef rListTbl)
'************************************************************************
'*  関数名      : Function afGetJugyoinData
'*  機能概要    : 従業員の[M_社員]シフト情報を取得(勤務区分(従業員マスタ)指定の処理用)
'*  引数        : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByRef rListTbl：リストデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    
    afGetJugyoinData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    For xIdx = 0 To 7
        If xIdx > 0 Then
            xSql = xSql & ","
        End If
        xSql = xSql & " CASE [M_社員].[出勤区分" & xIdx & "]"
        xSql = xSql & " WHEN 0 THEN 0"
        xSql = xSql & " WHEN 1 THEN 2"
        xSql = xSql & " END AS 勤務区分" & xIdx                '0
        xSql = xSql & ",[M_社員].[出勤ｼﾌﾄﾊﾟﾀｰﾝCD" & xIdx & "]" '1
        xSql = xSql & ",[M_社員].[出勤時間開始" & xIdx & "]"   '2
        xSql = xSql & ",[M_社員].[出勤時間終了" & xIdx & "]"   '3
        xSql = xSql & ",[M_社員].[休憩開始時間" & xIdx & "]"   '4
        xSql = xSql & ",[M_社員].[休憩終了時間" & xIdx & "]"   '5
        xSql = xSql & ",[M_社員].[休憩開始時間" & xIdx & "_2]" '6
        xSql = xSql & ",[M_社員].[休憩終了時間" & xIdx & "_2]" '7
        xSql = xSql & ",[M_社員].[休憩開始時間" & xIdx & "_3]" '8
        xSql = xSql & ",[M_社員].[休憩終了時間" & xIdx & "_3]" '9
    Next
    xSql = xSql & " FROM [M_社員] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_社員].[企業CD] = ?"
    xSql = xSql & " AND [M_社員].[表示用社員CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apShainCd, 8, 0)         '表示用社員CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetJugyoinData(meisai_search_sync.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(Err.Number, Err.Description, "afGetJugyoinData(meisai_search_sync.asp):SQL_DATA_NONE", xSql, xParameterList, "Debug", apstrLogName, apblnConst_DebugMode)
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetJugyoinData = True
    
End Function


Function afInsertWork_ShiftPatternDayData_IsMaster(ByVal vShiftOrder, ByVal vJugyoinData)
'************************************************************************
'*  関数名      : Function afInsertWork_ShiftPatternDayData_IsMaster
'*  機能概要    : 画面指定内容から対応するワークテーブルにデータを登録する(勤務区分(従業員マスタ)指定)
'*  引数        : ByVal vShiftOrder  : ｼﾌﾄ順
'*              : ByVal vJugyoinData : 従業員の[M_社員]シフト情報
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xWorkTime_F
    Dim xWorkTime_T
    Dim xIdx
    
    afInsertWork_ShiftPatternDayData_IsMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_ｼﾌﾄﾃﾞｰﾀ更新F] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ順]"
    xSql = xSql & ",[複写元年月日]"
    xSql = xSql & ",[複写ﾌﾗｸﾞ]"
    xSql = xSql & ",[退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ",[所属店舗CD]"
    xSql = xSql & ",[所属店舗名称]"
    xSql = xSql & ",[所属部署CD]"
    xSql = xSql & ",[所属部署名称]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾗﾝｸ]"
    xSql = xSql & ",[評価]"
    xSql = xSql & ",[管理区分名称1]"
    xSql = xSql & ",[管理区分名称2]"
    xSql = xSql & ",[管理区分名称3]"
    xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[申請数]"
    xSql = xSql & ",[申請_勤務区分]"
    xSql = xSql & ",[申請_勤務区分種別]"
    xSql = xSql & ",[申請_出勤OKﾌﾗｸﾞ]"
    xSql = xSql & ",[ｺﾒﾝﾄ]"
    xSql = xSql & ",[ｺﾒﾝﾄﾌﾗｸﾞ]"
    xSql = xSql & ",[時間指定ﾌﾗｸﾞ]"
    xSql = xSql & ",[労働時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[休憩時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[社員追加順]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[対象ﾌﾗｸﾞ]"
    xSql = xSql & ",[表示用社員CD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " 社員情報.[作成日時]"
    xSql = xSql & ",社員情報.[SESSIONID]"
    xSql = xSql & ",社員情報.[サーバー名]"
    xSql = xSql & ",社員情報.[企業CD]"
    xSql = xSql & ",社員情報.[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",? AS ｼﾌﾄ順"
    Call xParameterList.AddNumeric(vShiftOrder, 2, 0)       'ｼﾌﾄ順:Numeric(2, 0)
    xSql = xSql & ",'0000/00/00' AS 複写元年月日"
    xSql = xSql & ",0 AS [複写ﾌﾗｸﾞ]"
    xSql = xSql & ",0 AS [退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",? AS 店舗CD"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & ",? AS 部署CD"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)    '部署CD:Numeric(4, 0)
    Else
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 部署CD"
    End If
    xSql = xSql & ",CASE WHEN [M_祝祭日].[年月日] IS NULL"
    xSql = xSql & " THEN"
    xSql = xSql & " CASE DATEPART(WEEKDAY, [Z_年月日].[年月日])"
    xSql = xSql & " WHEN 1 THEN ?"
    xSql = xSql & " WHEN 2 THEN ?"
    xSql = xSql & " WHEN 3 THEN ?"
    xSql = xSql & " WHEN 4 THEN ?"
    xSql = xSql & " WHEN 5 THEN ?"
    xSql = xSql & " WHEN 6 THEN ?"
    xSql = xSql & " WHEN 7 THEN ?"
    xSql = xSql & " END"
    xSql = xSql & " ELSE ?"
    xSql = xSql & " END AS 勤務区分"
    For xIdx = 0 To 7
        Call xParameterList.AddNumeric(vJugyoinData(xIdx * 10, 0), 2, 0)    '勤務区分:Numeric(2, 0)
    Next
    xSql = xSql & ",CASE WHEN [M_祝祭日].[年月日] IS NULL"
    xSql = xSql & " THEN"
    xSql = xSql & " CASE DATEPART(WEEKDAY, [Z_年月日].[年月日])"
    xSql = xSql & " WHEN 1 THEN ?"
    xSql = xSql & " WHEN 2 THEN ?"
    xSql = xSql & " WHEN 3 THEN ?"
    xSql = xSql & " WHEN 4 THEN ?"
    xSql = xSql & " WHEN 5 THEN ?"
    xSql = xSql & " WHEN 6 THEN ?"
    xSql = xSql & " WHEN 7 THEN ?"
    xSql = xSql & " END"
    xSql = xSql & " ELSE ?"
    xSql = xSql & " END AS 出勤時間"
    For xIdx = 0 To 7
        Select Case vShiftOrder
        Case 1
            xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 2, 0))  '出勤時間開始?
        Case 2
            xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 5, 0))  '休憩終了時間?
        Case 3
            xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 7, 0))  '休憩終了時間?_2
        Case 4
            xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 9, 0))  '休憩終了時間?_3
        End Select
        Call xParameterList.AddVarchar(xWorkTime_F, 5)      '出勤時間:Varchar(5)
    Next
    xSql = xSql & ",CASE WHEN [M_祝祭日].[年月日] IS NULL"
    xSql = xSql & " THEN"
    xSql = xSql & " CASE DATEPART(WEEKDAY, [Z_年月日].[年月日])"
    xSql = xSql & " WHEN 1 THEN ?"
    xSql = xSql & " WHEN 2 THEN ?"
    xSql = xSql & " WHEN 3 THEN ?"
    xSql = xSql & " WHEN 4 THEN ?"
    xSql = xSql & " WHEN 5 THEN ?"
    xSql = xSql & " WHEN 6 THEN ?"
    xSql = xSql & " WHEN 7 THEN ?"
    xSql = xSql & " END"
    xSql = xSql & " ELSE ?"
    xSql = xSql & " END AS 退勤時間"
    For xIdx = 0 To 7
        Select Case vShiftOrder
        Case 1
            xWorkTime_T = CStr(vJugyoinData(xIdx * 10 + 4, 0))  '休憩開始時間?
        Case 2
            xWorkTime_T = CStr(vJugyoinData(xIdx * 10 + 6, 0))  '休憩開始時間?_2
        Case 3
            xWorkTime_T = CStr(vJugyoinData(xIdx * 10 + 8, 0))  '休憩開始時間?_3
        Case 4
            xWorkTime_T = CStr(vJugyoinData(xIdx * 10 + 3, 0))  '出勤時間終了?
        End Select
        If xWorkTime_T = "" Then
            xWorkTime_T = CStr(vJugyoinData(xIdx * 10 + 3, 0))  '出勤時間終了?
        End If
        Call xParameterList.AddVarchar(xWorkTime_T, 5)      '退勤時間:Varchar(5)
    Next
    xSql = xSql & ",0 AS 労働時間"
    xSql = xSql & ",0 AS 人件費"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
    xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
    xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
    xSql = xSql & ",社員情報.[社員区分]"
    xSql = xSql & ",社員情報.[氏名]"
    xSql = xSql & ",0 AS 生年月日ﾌﾗｸﾞ"
    xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
    xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
    xSql = xSql & ",社員情報.[管理区分名称1]"
    xSql = xSql & ",社員情報.[管理区分名称2]"
    xSql = xSql & ",社員情報.[管理区分名称3]"
    xSql = xSql & ",CASE WHEN [M_祝祭日].[年月日] IS NULL"
    xSql = xSql & " THEN"
    xSql = xSql & " CASE DATEPART(WEEKDAY, [Z_年月日].[年月日])"
    xSql = xSql & " WHEN 1 THEN ?"
    xSql = xSql & " WHEN 2 THEN ?"
    xSql = xSql & " WHEN 3 THEN ?"
    xSql = xSql & " WHEN 4 THEN ?"
    xSql = xSql & " WHEN 5 THEN ?"
    xSql = xSql & " WHEN 6 THEN ?"
    xSql = xSql & " WHEN 7 THEN ?"
    xSql = xSql & " END"
    xSql = xSql & " ELSE ?"
    xSql = xSql & " END AS ｼﾌﾄﾊﾟﾀｰﾝCD"
    For xIdx = 0 To 7
        Call xParameterList.AddNumeric(vJugyoinData(xIdx * 10 + 1, 0), 5, 0)    'ｼﾌﾄﾊﾟﾀｰﾝCD:Numeric(5, 0)
    Next
    xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
    xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
    xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
    xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
    xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
    xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
    xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
    xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
    Call xParameterList.AddVarchar(apTargetDate_F, 10)      '指定範囲開始日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)      '指定範囲終了日:Varchar(10)
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 社員追加順"
    xSql = xSql & ",0 AS 表示順"
    xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ"
    xSql = xSql & ",社員情報.[表示用社員CD]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apTargetDate_F, 10)      '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)      '年月日:Varchar(10)
    xSql = xSql & " LEFT JOIN [M_祝祭日] WITH(NOLOCK)"
    xSql = xSql & " ON [M_祝祭日].[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
    xSql = xSql & ",COUNT(*) AS 申請数"
    xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
    xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",MAX([理由]) AS 理由"
    xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
    xSql = xSql & ") AS シフト申請"
    xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
    xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
    xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
    xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
    xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
    xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
    xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
    xSql = xSql & " AND 社員情報.[サーバー名] = ?"
    xSql = xSql & " AND 社員情報.[企業CD] = ?"
    xSql = xSql & " AND 社員情報.[表示用社員CD] = ?"
    xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apShainCd, 8, 0)         '表示用社員CD:Numeric(8, 0)
    If vShiftOrder > 1 Then
        'ｼﾌﾄ順＞１では、出勤時間＝''となるレコードを登録しない
        xSql = xSql & " AND CASE WHEN [M_祝祭日].[年月日] IS NULL"
        xSql = xSql & " THEN"
        xSql = xSql & " CASE DATEPART(WEEKDAY, [Z_年月日].[年月日])"
        xSql = xSql & " WHEN 1 THEN ?"
        xSql = xSql & " WHEN 2 THEN ?"
        xSql = xSql & " WHEN 3 THEN ?"
        xSql = xSql & " WHEN 4 THEN ?"
        xSql = xSql & " WHEN 5 THEN ?"
        xSql = xSql & " WHEN 6 THEN ?"
        xSql = xSql & " WHEN 7 THEN ?"
        xSql = xSql & " END"
        xSql = xSql & " ELSE ?"
        For xIdx = 0 To 7
            Select Case vShiftOrder
            Case 1
                xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 2, 0))  '出勤時間開始?
            Case 2
                xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 5, 0))  '休憩終了時間?
            Case 3
                xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 7, 0))  '休憩終了時間?_2
            Case 4
                xWorkTime_F = CStr(vJugyoinData(xIdx * 10 + 9, 0))  '休憩終了時間?_3
            End Select
            Call xParameterList.AddVarchar(xWorkTime_F, 5)      '出勤時間:Varchar(5)
        Next
        xSql = xSql & " END <> ''"
    End If
    '退職データ・応援データがある日付は明細チェック処理の対象外
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = 社員情報.[作成日時]"
    xSql = xSql & " AND TMP.[SESSIONID] = 社員情報.[SESSIONID]"
    xSql = xSql & " AND TMP.[サーバー名] = 社員情報.[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND TMP.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND TMP.[年月日] = [Z_年月日].[年月日]"
    If apintBusho = 0 Then
        xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Else
        xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_ShiftPatternDayData_IsMaster(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsertWork_ShiftPatternDayData_IsMaster = True
    
End Function

Function afInsertWork_ShiftPatternDayData_ByWorkTime(ByVal vShiftOrder, ByVal vWorkTime_F, ByVal vWorkTime_T)
'************************************************************************
'*  関数名      : Function afInsertWork_ShiftPatternDayData_ByWorkTime
'*  機能概要    : 画面指定内容から対応するワークテーブルにデータを登録する(開始終了指定)
'*  引数        : ByVal vShiftOrder   : ｼﾌﾄ順
'*              : ByVal vWorkTime_F   : 出勤時間
'*              : ByVal vWorkTime_T   : 退勤時間
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsertWork_ShiftPatternDayData_ByWorkTime = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_ｼﾌﾄﾃﾞｰﾀ更新F] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ順]"
    xSql = xSql & ",[複写元年月日]"
    xSql = xSql & ",[複写ﾌﾗｸﾞ]"
    xSql = xSql & ",[退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ",[所属店舗CD]"
    xSql = xSql & ",[所属店舗名称]"
    xSql = xSql & ",[所属部署CD]"
    xSql = xSql & ",[所属部署名称]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾗﾝｸ]"
    xSql = xSql & ",[評価]"
    xSql = xSql & ",[管理区分名称1]"
    xSql = xSql & ",[管理区分名称2]"
    xSql = xSql & ",[管理区分名称3]"
    xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[申請数]"
    xSql = xSql & ",[申請_勤務区分]"
    xSql = xSql & ",[申請_勤務区分種別]"
    xSql = xSql & ",[申請_出勤OKﾌﾗｸﾞ]"
    xSql = xSql & ",[ｺﾒﾝﾄ]"
    xSql = xSql & ",[ｺﾒﾝﾄﾌﾗｸﾞ]"
    xSql = xSql & ",[時間指定ﾌﾗｸﾞ]"
    xSql = xSql & ",[労働時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[休憩時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[社員追加順]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[対象ﾌﾗｸﾞ]"
    xSql = xSql & ",[表示用社員CD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " 社員情報.[作成日時]"
    xSql = xSql & ",社員情報.[SESSIONID]"
    xSql = xSql & ",社員情報.[サーバー名]"
    xSql = xSql & ",社員情報.[企業CD]"
    xSql = xSql & ",社員情報.[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",ISNULL("
    xSql = xSql & "(SELECT MAX([WE_ｼﾌﾄﾃﾞｰﾀ更新F].[ｼﾌﾄ順])"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = 社員情報.[作成日時]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = 社員情報.[SESSIONID]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = 社員情報.[サーバー名]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & "), 0) + 1 AS ｼﾌﾄ順"
    xSql = xSql & ",'0000/00/00' AS 複写元年月日"
    xSql = xSql & ",0 AS [複写ﾌﾗｸﾞ]"
    xSql = xSql & ",0 AS [退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",? AS 店舗CD"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apintBusho > 0 Then
        xSql = xSql & ",? AS 部署CD"
        Call xParameterList.AddNumeric(apintBusho, 4, 0)    '部署CD:Numeric(4, 0)
    Else
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 部署CD"
    End If
    xSql = xSql & ",? AS 勤務区分"
    Call xParameterList.AddNumeric(apWorkKubun, 2, 0)       '勤務区分:Numeric(2, 0)
    xSql = xSql & ",? AS 出勤時間"
    Call xParameterList.AddVarchar(vWorkTime_F, 5)          '出勤時間:Varchar(5)
    xSql = xSql & ",? AS 退勤時間"
    Call xParameterList.AddVarchar(vWorkTime_T, 5)          '退勤時間:Varchar(5)
    xSql = xSql & ",0 AS 労働時間"
    xSql = xSql & ",0 AS 人件費"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
    xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
    xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
    xSql = xSql & ",社員情報.[社員区分]"
    xSql = xSql & ",社員情報.[氏名]"
    xSql = xSql & ",0 AS 生年月日ﾌﾗｸﾞ"
    xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
    xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
    xSql = xSql & ",社員情報.[管理区分名称1]"
    xSql = xSql & ",社員情報.[管理区分名称2]"
    xSql = xSql & ",社員情報.[管理区分名称3]"
    xSql = xSql & ",? AS ｼﾌﾄﾊﾟﾀｰﾝCD"
    Call xParameterList.AddNumeric(apPatternCd, 5, 0)       'ｼﾌﾄﾊﾟﾀｰﾝCD:Numeric(5, 0)
    xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
    xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
    xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
    xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
    xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
    xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
    xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
    xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
    Call xParameterList.AddVarchar(apTargetDate_F, 10)      '指定範囲開始日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)      '指定範囲終了日:Varchar(10)
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 社員追加順"
    xSql = xSql & ",0 AS 表示順"
    xSql = xSql & ",1 AS 対象ﾌﾗｸﾞ"
    xSql = xSql & ",社員情報.[表示用社員CD]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apTargetDate_F, 10)      '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)      '年月日:Varchar(10)
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
    xSql = xSql & ",COUNT(*) AS 申請数"
    xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
    xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",MAX([理由]) AS 理由"
    xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
    xSql = xSql & ") AS シフト申請"
    xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
    xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
    xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
    xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
    xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
    xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
    xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
    xSql = xSql & " AND 社員情報.[サーバー名] = ?"
    xSql = xSql & " AND 社員情報.[企業CD] = ?"
    xSql = xSql & " AND 社員情報.[表示用社員CD] = ?"
    xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apShainCd, 8, 0)         '表示用社員CD:Numeric(8, 0)
    If apintSyncType = P_CON_SYNC_TYPE_JYUGYOIN Then
        '応援データがある日付は従業員単位一括チェック処理の対象外
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
        xSql = xSql & " WHERE TMP.[作成日時] = 社員情報.[作成日時]"
        xSql = xSql & " AND TMP.[SESSIONID] = 社員情報.[SESSIONID]"
        xSql = xSql & " AND TMP.[サーバー名] = 社員情報.[サーバー名]"
        xSql = xSql & " AND TMP.[企業CD] = 社員情報.[企業CD]"
        xSql = xSql & " AND TMP.[社員CD] = 社員情報.[社員CD]"
        xSql = xSql & " AND TMP.[年月日] = [Z_年月日].[年月日]"
        If apintBusho = 0 Then
            xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ?)"
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Else
            xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
        End If
        xSql = xSql & ")"
    End If
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_ShiftPatternDayData_ByWorkTime(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsertWork_ShiftPatternDayData_ByWorkTime = True
    
End Function



'******
'*----- 休暇申請を反映
'******
    
Sub asMain_SyncRestApply()
'************************************************************************
'*  関数名      : Sub asMain_SyncRestApply()
'*  機能概要    : メイン処理（休暇申請を反映）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    
    '--------------------------------------------------------
    ' [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の事前削除
    '--------------------------------------------------------
    If Not afDeleteWork_SyncRestApply() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の作成
    '--------------------------------------------------------
    If Not afInsertWork_SyncRestApply() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_人員配置F]の更新
    '--------------------------------------------------------
    If Not afDelete_WE_JininHaichiF_SyncRestApply() Then
        Exit Sub
    End If
    If Not afInsert_WE_JininHaichiF_SyncRestApply() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' [WE_勤怠F]の更新
    '--------------------------------------------------------
    If Not afDelete_WE_KintaiF_SyncRestApply() Then
        Exit Sub
    End If
    If Not afInsert_WE_KintaiF_SyncRestApply() Then
        Exit Sub
    End If
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    If err<>0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(Err.Number, "asMain_SyncRestApply(meisai_ajax_sync.asp):" & Err.Description, "Error", apstrLogName)
    End If
    
End Sub


Function afDeleteWork_SyncRestApply()
'************************************************************************
'*  関数名      : Function afDeleteWork_SyncRestApply
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の事前削除処理（休暇申請を反映）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteWork_SyncRestApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [申請_勤務区分種別] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '年月日:Varchar(10)
    '退職データ・応援データがある日付を除く
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & " AND TMP.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & " AND TMP.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND TMP.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND TMP.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    If apintBusho = 0 Then
        xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Else
        xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_SyncRestApply(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_SyncRestApply = True
    
End Function

Function afInsertWork_SyncRestApply()
'************************************************************************
'*  関数名      : Function afInsertWork_SyncRestApply
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]にデータを登録する（休暇申請を反映）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsertWork_SyncRestApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_ｼﾌﾄﾃﾞｰﾀ更新F] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ順]"
    xSql = xSql & ",[複写元年月日]"
    xSql = xSql & ",[複写ﾌﾗｸﾞ]"
    xSql = xSql & ",[退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ",[所属店舗CD]"
    xSql = xSql & ",[所属店舗名称]"
    xSql = xSql & ",[所属部署CD]"
    xSql = xSql & ",[所属部署名称]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[生年月日ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾗﾝｸ]"
    xSql = xSql & ",[評価]"
    xSql = xSql & ",[管理区分名称1]"
    xSql = xSql & ",[管理区分名称2]"
    xSql = xSql & ",[管理区分名称3]"
    xSql = xSql & ",[ｼﾌﾄﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[申請数]"
    xSql = xSql & ",[申請_勤務区分]"
    xSql = xSql & ",[申請_勤務区分種別]"
    xSql = xSql & ",[申請_出勤OKﾌﾗｸﾞ]"
    xSql = xSql & ",[ｺﾒﾝﾄ]"
    xSql = xSql & ",[ｺﾒﾝﾄﾌﾗｸﾞ]"
    xSql = xSql & ",[時間指定ﾌﾗｸﾞ]"
    xSql = xSql & ",[労働時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[休憩時間ﾌﾗｸﾞ]"
    xSql = xSql & ",[社員追加順]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[対象ﾌﾗｸﾞ]"
    xSql = xSql & ",[表示用社員CD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " 社員情報.[作成日時]"
    xSql = xSql & ",社員情報.[SESSIONID]"
    xSql = xSql & ",社員情報.[サーバー名]"
    xSql = xSql & ",社員情報.[企業CD]"
    xSql = xSql & ",社員情報.[社員CD]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",1 AS ｼﾌﾄ順"
    xSql = xSql & ",'0000/00/00' AS 複写元年月日"
    xSql = xSql & ",0 AS [複写ﾌﾗｸﾞ]"
    xSql = xSql & ",0 AS [退職者ﾌﾗｸﾞ]"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 店舗CD"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 部署CD"
    xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 勤務区分"
    xSql = xSql & ",'' AS 出勤時間"
    xSql = xSql & ",'' AS 退勤時間"
    xSql = xSql & ",0 AS 労働時間"
    xSql = xSql & ",0 AS 人件費"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 所属店舗CD"
    xSql = xSql & ",所属店舗.[店舗名称] AS 所属店舗名称"
    xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 所属部署CD"
    xSql = xSql & ",所属部署.[部署名称] AS 所属部署名称"
    xSql = xSql & ",社員情報.[社員区分]"
    xSql = xSql & ",社員情報.[氏名]"
    xSql = xSql & ",0 AS 生年月日ﾌﾗｸﾞ"
    xSql = xSql & ",[M_社員].[ｼﾌﾄ用ﾗﾝｸ] AS ﾗﾝｸ"
    xSql = xSql & ",ISNULL([M_社員].[評価], '') AS 評価"
    xSql = xSql & ",社員情報.[管理区分名称1]"
    xSql = xSql & ",社員情報.[管理区分名称2]"
    xSql = xSql & ",社員情報.[管理区分名称3]"
    xSql = xSql & ",0 AS ｼﾌﾄﾊﾟﾀｰﾝCD"
    xSql = xSql & ",ISNULL(シフト申請.申請数, 0) AS 申請数"
    xSql = xSql & ",ISNULL(シフト申請.勤務区分, -1) AS 申請_勤務区分"
    xSql = xSql & ",ISNULL(勤務区分設定.種別, 0) AS 申請_勤務区分種別"
    xSql = xSql & ",ISNULL(シフト申請.出勤OKﾌﾗｸﾞ, 0) AS 申請_出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",ISNULL(シフト申請.理由, '') AS ｺﾒﾝﾄ"
    xSql = xSql & ",CASE WHEN ISNULL(シフト申請.理由, '') <> '' OR EXISTS "
    xSql = xSql & "(SELECT * FROM [E_ｼﾌﾄ申請ｺﾒﾝﾄF] AS コメント WITH(NOLOCK)"
    xSql = xSql & " WHERE コメント.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND コメント.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND コメント.[指定範囲開始日] <= ?"
    xSql = xSql & " AND コメント.[指定範囲終了日] >= ?"
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '指定範囲開始日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '指定範囲終了日:Varchar(10)
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS ｺﾒﾝﾄﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 社員追加順"
    xSql = xSql & ",0 AS 表示順"
    xSql = xSql & ",0 AS 対象ﾌﾗｸﾞ"
    xSql = xSql & ",社員情報.[表示用社員CD]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 社員情報 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " LEFT JOIN [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " ON [Z_年月日].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '年月日:Varchar(10)
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT [企業CD],[社員CD],[年月日]"
    xSql = xSql & ",COUNT(*) AS 申請数"
    xSql = xSql & ",MAX([勤務区分]) AS 勤務区分"
    xSql = xSql & ",MAX([出勤OKﾌﾗｸﾞ]) AS 出勤OKﾌﾗｸﾞ"
    xSql = xSql & ",MAX([理由]) AS 理由"
    xSql = xSql & " FROM [E_ｼﾌﾄ申請F] WITH(NOLOCK)"
    xSql = xSql & " GROUP BY [企業CD],[社員CD],[年月日]"
    xSql = xSql & ") AS シフト申請"
    xSql = xSql & " ON シフト申請.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND シフト申請.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND シフト申請.[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [VM_勤怠基本勤務区分設定] AS 勤務区分設定 WITH(NOLOCK)"
    xSql = xSql & " ON 勤務区分設定.[企業CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[店舗CD] = ?"
    xSql = xSql & " AND 勤務区分設定.[区分] = シフト申請.勤務区分"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    xSql = xSql & " LEFT JOIN [M_店舗] AS 所属店舗 WITH(NOLOCK)"
    xSql = xSql & " ON 所属店舗.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属店舗.[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END"
    xSql = xSql & " LEFT JOIN [M_部署] AS 所属部署 WITH(NOLOCK)"
    xSql = xSql & " ON 所属部署.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND 所属部署.[部署CD] = CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END"
    xSql = xSql & " WHERE 社員情報.[作成日時] = ?"
    xSql = xSql & " AND 社員情報.[SESSIONID] = ?"
    xSql = xSql & " AND 社員情報.[サーバー名] = ?"
    xSql = xSql & " AND 社員情報.[年月日] = '9999/99/99'"
    xSql = xSql & " AND ISNULL(勤務区分設定.種別, 0) = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    '退職データ・応援データがある日付は処理の対象外
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = 社員情報.[作成日時]"
    xSql = xSql & " AND TMP.[SESSIONID] = 社員情報.[SESSIONID]"
    xSql = xSql & " AND TMP.[サーバー名] = 社員情報.[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = 社員情報.[企業CD]"
    xSql = xSql & " AND TMP.[社員CD] = 社員情報.[社員CD]"
    xSql = xSql & " AND TMP.[年月日] = [Z_年月日].[年月日]"
    If apintBusho = 0 Then
            xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Else
            xSql = xSql & " AND ([退職者ﾌﾗｸﾞ] = 1 OR TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_SyncRestApply(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsertWork_SyncRestApply = True
    
End Function


Function afDelete_WE_JininHaichiF_SyncRestApply()
'************************************************************************
'*  関数名      : Function afDelete_WE_JininHaichiF_SyncRestApply
'*  機能概要    : [WE_人員配置F]の事前削除処理（休暇申請を反映）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDelete_WE_JininHaichiF_SyncRestApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_人員配置F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = [WE_人員配置F].[作成日時]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = [WE_人員配置F].[SESSIONID]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = [WE_人員配置F].[サーバー名]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = [WE_人員配置F].[企業CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = [WE_人員配置F].[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = [WE_人員配置F].[年月日]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[申請_勤務区分種別] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '年月日:Varchar(10)
    '応援データがある日付は処理の対象外
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & " AND TMP.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & " AND TMP.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND TMP.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND TMP.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    If apintBusho = 0 Then
        xSql = xSql & " AND TMP.[店舗CD] <> ?"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Else
        xSql = xSql & " AND (TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    xSql = xSql & ")"
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_WE_JininHaichiF_SyncRestApply(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDelete_WE_JininHaichiF_SyncRestApply = True
    
End Function


Function afInsert_WE_JininHaichiF_SyncRestApply()
'************************************************************************
'*  関数名      : Function afInsert_WE_JininHaichiF_SyncRestApply
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F] → [WE_人員配置F]（休暇申請を反映）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_WE_JininHaichiF_SyncRestApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_人員配置F] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",[出勤時間]"
    xSql = xSql & ",[退勤時間]"
    xSql = xSql & ",[労働時間]"
    xSql = xSql & ",[人件費]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [申請_勤務区分種別] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '年月日:Varchar(10)
    '応援データがある日付を除く
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & " AND TMP.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & " AND TMP.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND TMP.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND TMP.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    If apintBusho = 0 Then
        xSql = xSql & " AND TMP.[店舗CD] <> ?"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Else
        xSql = xSql & " AND (TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_WE_JininHaichiF_SyncRestApply(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsert_WE_JininHaichiF_SyncRestApply = True
    
End Function


Function afDelete_WE_KintaiF_SyncRestApply()
'************************************************************************
'*  関数名      : Function afDelete_WE_KintaiF_SyncRestApply
'*  機能概要    : [WE_勤怠F]の事前削除処理（休暇申請を反映）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDelete_WE_KintaiF_SyncRestApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WE_勤怠F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = [WE_勤怠F].[作成日時]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = [WE_勤怠F].[SESSIONID]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = [WE_勤怠F].[サーバー名]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = [WE_勤怠F].[企業CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = [WE_勤怠F].[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = [WE_勤怠F].[年月日]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[申請_勤務区分種別] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '年月日:Varchar(10)
    '応援データがある日付は処理の対象外
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & " AND TMP.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & " AND TMP.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND TMP.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND TMP.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    If apintBusho = 0 Then
        xSql = xSql & " AND TMP.[店舗CD] <> ?"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Else
        xSql = xSql & " AND (TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    xSql = xSql & ")"
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_WE_KintaiF_SyncRestApply(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDelete_WE_KintaiF_SyncRestApply = True
    
End Function


Function afInsert_WE_KintaiF_SyncRestApply()
'************************************************************************
'*  関数名      : Function afInsert_WE_KintaiF_SyncRestApply
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F] → [WE_勤怠F]（休暇申請を反映）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsert_WE_KintaiF_SyncRestApply = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WE_勤怠F] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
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
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[勤務区分]"
    xSql = xSql & ",'' AS 出勤時間"
    xSql = xSql & ",'' AS 退勤時間"
    xSql = xSql & ",'' AS 休憩1開始時間"
    xSql = xSql & ",'' AS 休憩1終了時間"
    xSql = xSql & ",'' AS 休憩2開始時間"
    xSql = xSql & ",'' AS 休憩2終了時間"
    xSql = xSql & ",'' AS 休憩3開始時間"
    xSql = xSql & ",'' AS 休憩3終了時間"
    xSql = xSql & ",0 AS 実労働時間"
    xSql = xSql & ",0 AS 全休憩時間"
    xSql = xSql & ",0 AS 残業時間"
    xSql = xSql & ",0 AS ｼﾌﾄﾊﾟﾀｰﾝCD"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [申請_勤務区分種別] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apTargetDate_F, 10)          '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apTargetDate_T, 10)          '年月日:Varchar(10)
    '応援データがある日付を除く
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & " AND TMP.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & " AND TMP.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & " AND TMP.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & " AND TMP.[年月日] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日]"
    If apintBusho = 0 Then
        xSql = xSql & " AND TMP.[店舗CD] <> ?"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Else
        xSql = xSql & " AND (TMP.[店舗CD] <> ? OR TMP.[部署CD] <> ?)"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBusho, 4, 0)        '部署CD:Numeric(4, 0)
    End If
    xSql = xSql & ")"
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_WE_KintaiF_SyncRestApply(meisai_ajax_sync.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsert_WE_KintaiF_SyncRestApply = True
    
End Function
%>
