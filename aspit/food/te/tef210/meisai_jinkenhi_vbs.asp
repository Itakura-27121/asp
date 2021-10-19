<!-- meisai_jinkenhi_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../tb/common_old/vbs_clsBKintaiF.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_clsWBKintaiDataKoushinF.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_clsWEShiftDataKoushinF.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_clsDakokuData.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_clsShainSetting.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_clsTankaTimeSetting.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_common.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_kintai_data_update.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/vbs_kintai_data_update_shift.asp"-->
<!--#INCLUDE FILE="../../te/common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_jinkenhi_vbs.asp
'*  機能概要    : 人件費計算処理のVBScriptのaspファイル
'*  備考        : シフト用の為、INCLUDEは勤怠・勤怠サブ・タイムレコーダ無し
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 21.10.6  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 松尾
'************************************************************************


Function afUpdateWork_CaluculateJinkenhi(ByVal vShainCd, ByVal vDate_F, ByVal vDate_T)
'************************************************************************
'*  関数名      : Function afUpdateWork_CaluculateJinkenhi
'*  機能概要    : [WE_ｼﾌﾄﾃﾞｰﾀ更新F]の労働時間・人件費を更新（tb/commonの共通関数使用）
'*  引数        : ByVal vShainCd : 表示用社員CD（0は省略扱い）(IN)
'*              : ByVal vDate_F  : 年月日(IN)
'*              : ByVal vDate_T  : 年月日(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xListTbl()
    Dim xPlaceName
    Dim xResultCode
    Dim xIdx
    
    afUpdateWork_CaluculateJinkenhi = False
    
    xPlaceName = "afUpdateWork_CaluculateJinkenhi(meisai_jinkenhi_vbs.asp)"
    
    '１．処理対象の社員CD・年月日リストを取得
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    If vShainCd > 0 Then
        xSql = xSql & " AND [表示用社員CD] = ?"
        Call xParameterList.AddNumeric(vShainCd, 8, 0)      '表示用社員CD:Numeric(8, 0)
    End If
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [対象ﾌﾗｸﾞ] = 1"
    xSql = xSql & " AND [出勤時間] <> ''"
    Call xParameterList.AddVarchar(vDate_F, 10)             '年月日:Varchar(10)
    Call xParameterList.AddVarchar(vDate_T, 10)             '年月日:Varchar(10)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCount, xListTbl, xPlaceName, apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        '対象データ無し, 処理成功
    Case Else
        'SQL_SUCCESS
    End Select
    xParameterList.Clear
    
    If xRcdCount > 0 Then
        '２．単価時間設定を[WM_単価時間設定]に登録
        If Not cfKintaiCommon_RegistTankaSettingWork(Session.SessionID, apstrWorkCreateDate, aplngKigyo, "", vDate_F, vDate_T, False) Then
            Call csOutputLogTxt(err.number, xPlaceName & ":" & err.Description & ":Failed to create TankaSettingWork.", "Error", apstrLogName)
            apintResultCode = G_CON_RESULT_CODE_NG
            Exit Function
        End If
        
        '３．人件費計算共通部品呼び出し
        For xIdx = 0 To Ubound(xListTbl, 2)
            xResultCode = cfKintaiDataUpdate(G_CON_TB_PROC_FLAG_SHIFT, Session.SessionID, apstrWorkCreateDate, apstrLogonUserId, aplngKigyo, _
                                             xListTbl(0,xIdx), xListTbl(1,xIdx), "", "", "", "", "", False)
            Select Case xResultCode
            Case G_CON_TB_RETURN_VAL_DB_ERROR, G_CON_TB_RETURN_VAL_OTHER_ERROR, G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
                '続行NGなエラー
                Set xParameterList = Nothing
                Call csOutputLogTxt(err.number, xPlaceName & ":" & err.Description & ":【ResultCode】" & xResultCode, "Error", apstrLogName)
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit Function
            Case G_CON_TB_RETURN_VAL_NODATA
                '対象ﾃﾞｰﾀ無し
            Case G_CON_TB_RETURN_VAL_SUCCESS
                '処理成功
            End Select
        Next
    End If
    
    '４．対象ﾌﾗｸﾞを０更新
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WE_ｼﾌﾄﾃﾞｰﾀ更新F] SET"
    xSql = xSql & " [対象ﾌﾗｸﾞ] = 0"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    If vShainCd > 0 Then
        xSql = xSql & " AND [表示用社員CD] = ?"
        Call xParameterList.AddNumeric(vShainCd, 8, 0)      '表示用社員CD:Numeric(8, 0)
    End If
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [対象ﾌﾗｸﾞ] = 1"
    xSql = xSql & " AND [出勤時間] <> ''"
    Call xParameterList.AddVarchar(vDate_F, 10)             '年月日:Varchar(10)
    Call xParameterList.AddVarchar(vDate_T, 10)             '年月日:Varchar(10)
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, xPlaceName, apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateWork_CaluculateJinkenhi = True
    
End Function

Function afUpdateWork_TargetFlag()
'************************************************************************
'*  関数名      : Function afUpdateWork_TargetFlag
'*  機能概要    : 前回更新日時以降にマスタ更新があった従業員について、[WE_ｼﾌﾄﾃﾞｰﾀ更新F]の対象ﾌﾗｸﾞを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [M_社員]または、[M_単価時間設定]の更新日付＞期間シフト入力の前回更新日時が対象
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xKigyoCd
    Dim xLatestUpdateDate_TankaTime
    
    afUpdateWork_TargetFlag = False
    
    If Not (afGetKintaiKigyoCd(aplngKigyo, apintTenpoCd, xKigyoCd)) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    'SQL文(単価時間帯最新更新日付の取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " ISNULL((SELECT MAX([更新日付]) FROM [M_単価時間設定] WHERE [企業CD] = ? AND [店舗CD] = ?)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If aplngKigyo <> xKigyoCd Then
        xSql = xSql & ",ISNULL((SELECT MAX([更新日付]) FROM [M_単価時間設定] WHERE [企業CD] = ? AND [業態CD] = 0 AND [店舗CD] = 0)"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)      '企業CD:Numeric(8, 0)
    End If
    xSql = xSql & ",ISNULL((SELECT MAX([更新日付]) FROM [M_単価時間設定] WHERE [企業CD] = ? AND [業態CD] = (SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ?) AND [店舗CD] = 0)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & ",(SELECT MAX([更新日付]) FROM [M_単価時間設定] WHERE [企業CD] = ? AND [業態CD] = 0 AND [店舗CD] = 0)"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xSql = xSql & ")"
    If aplngKigyo <> xKigyoCd Then
        xSql = xSql & ")"
    End If
    xSql = xSql & ") AS 単価時間帯最新更新日付"
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xLatestUpdateDate_TankaTime, "afUpdateWork_TargetFlag(meisai_jinkenhi_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        xLatestUpdateDate_TankaTime = ""
    Case Else
        'SQL_SUCCESS
        xLatestUpdateDate_TankaTime = CStr(xLatestUpdateDate_TankaTime)
    End Select
    xParameterList.Clear
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WE_ｼﾌﾄﾃﾞｰﾀ更新F] SET"
    xSql = xSql & " [対象ﾌﾗｸﾞ] = 1"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    If apstrLastUpdateDate <> "" Then
        If xLatestUpdateDate_TankaTime <= apstrLastUpdateDate Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_社員]"
            xSql = xSql & " WHERE [M_社員].[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
            xSql = xSql & " AND [M_社員].[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
            xSql = xSql & " AND [M_社員].[更新日付] > ?"
            Call xParameterList.AddVarchar(apstrLastUpdateDate, 19) '更新日付:Varchar(19)
            xSql = xSql & ")"
        End If
    Else
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM"
        xSql = xSql & "(SELECT"
        xSql = xSql & " ワーク.[作成日時]"
        xSql = xSql & ",ワーク.[SESSIONID]"
        xSql = xSql & ",ワーク.[サーバー名]"
        xSql = xSql & ",ワーク.[企業CD]"
        xSql = xSql & ",ワーク.[社員CD]"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS ワーク"
        xSql = xSql & " LEFT JOIN [E_人員配置F]"
        xSql = xSql & " ON [E_人員配置F].[企業CD] = ワーク.[企業CD]"
        xSql = xSql & " AND [E_人員配置F].[社員CD] = ワーク.[社員CD]"
        xSql = xSql & " AND [E_人員配置F].[年月日] = ワーク.[年月日]"
        xSql = xSql & " AND [E_人員配置F].[出勤時間] = ワーク.[出勤時間]"
        xSql = xSql & " LEFT JOIN [M_社員]"
        xSql = xSql & " ON [M_社員].[企業CD] = ワーク.[企業CD]"
        xSql = xSql & " AND [M_社員].[社員CD] = ワーク.[社員CD]"
        xSql = xSql & " WHERE ワーク.[作成日時] = ?"
        xSql = xSql & " AND ワーク.[SESSIONID] = ?"
        xSql = xSql & " AND ワーク.[サーバー名] = ?"
        xSql = xSql & " AND ワーク.[企業CD] = ?"
        xSql = xSql & " AND ワーク.[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
        Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
        xSql = xSql & " AND ISNULL([E_人員配置F].[更新日付], '') < (CASE WHEN [M_社員].[更新日付] > ? THEN [M_社員].[更新日付] ELSE ? END)"
        Call xParameterList.AddVarchar(xLatestUpdateDate_TankaTime, 19) '更新日付:Varchar(19)
        Call xParameterList.AddVarchar(xLatestUpdateDate_TankaTime, 19) '更新日付:Varchar(19)
        xSql = xSql & ") AS TEMP"
        xSql = xSql & " WHERE TEMP.[作成日時] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時]"
        xSql = xSql & " AND TEMP.[SESSIONID] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID]"
        xSql = xSql & " AND TEMP.[サーバー名] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名]"
        xSql = xSql & " AND TEMP.[企業CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD]"
        xSql = xSql & " AND TEMP.[社員CD] = [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD]"
        xSql = xSql & ")"
    End If
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_TargetFlag(meisai_jinkenhi_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateWork_TargetFlag = True
    
End Function

Function afSelectExistWork_TargetFlag()
'************************************************************************
'*  関数名      : Function afSelectExistWork_TargetFlag
'*  機能概要    : 対象ﾌﾗｸﾞの有無を取得
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE ﾃﾞｰﾀ無し
'*              : SQL_SUCCESS   成功(データあり)
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 (関数のファイル移動) by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResult
    
    afSelectExistWork_TargetFlag = SQL_NG
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [対象ﾌﾗｸﾞ] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    
    xResult = cfIsExistData_Param(xSql, xParameterList, "afSelectExistWork_TargetFlag(meisai_jinkenhi_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResult
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afSelectExistWork_TargetFlag = xResult
    
End Function

%>
