<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_IsanLayer.asp
'*  機能概要    : 違算詳細レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

    Dim aplngShoriMode
    Dim apblnExecuteBatchFlg
    Dim apReCalcMeisaiDBResult
    Dim apblnReCalcCheckFlg
    Dim apblnMeisaiResultFlg
    
    Dim aplngJinkenhiSum
    Dim aplngReCalcJinkenhiSum
    Dim aplngJinkenhiSabunSum

    Dim aplngJitenKoutsuhiSum
    Dim aplngTatenKoutsuhiSum
    Dim aplngReCalcJitenKoutsuhiSum
    Dim aplngReCalcTatenKoutsuhiSum
    Dim aplngKoutsuhiSabunSum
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngShoriMode              = apRequestDataMap.GetLng("lngShoriMode", 1)
    aplngMeisaiIdx              = apRequestDataMap.GetLng("lngMeisaiIdx", 0)
    aplngStaffCd                = apRequestDataMap.GetLng("lngStaffCode_" & aplngMeisaiIdx, 0)
    apstrStaffName              = apRequestDataMap.GetStr("strStaffName_" & aplngMeisaiIdx)
    apstrGatsudo                = apRequestDataMap.GetStr("hidGatsudo")
    apstrGatsudoFrom            = apRequestDataMap.GetStr("hidGatsudoFrom")
    apstrGatsudoTo              = apRequestDataMap.GetStr("hidGatsudoTo")
    aplngKigyoCd                = apRequestDataMap.GetLng("lngKigyoCd_" & aplngMeisaiIdx, 0)
    aplngOwnerKigyoCd           = apRequestDataMap.GetLng("lngOwnerKigyoCd_" & aplngMeisaiIdx, 0)
    aplngStaffKbn               = apRequestDataMap.GetLng("lngStaffKubun_" & aplngMeisaiIdx, 0)
    aplngHyojiJun               = apRequestDataMap.GetLng("lngHyojiJun_" & aplngMeisaiIdx, 0)
    apblnReCalcCheckFlg         = apRequestDataMap.GetBool("blnShoriCheck")
    apblnExecuteBatchFlg        = False
    apblnMeisaiResultFlg        = False
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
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
    If apblnReCalcCheckFlg Then
        Call asCreateHtml_IsanLayer_Result()
    Else
        Call asCreateHtml_IsanLayer()
    End If

    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    If apblnReCalcCheckFlg Then
        '--------------------------------------------------------
        ' 再計算バッチの処理結果を確認
        '--------------------------------------------------------
        If Not afCheckExeBatch() Then
            Exit Sub
        End If
    Else
        '--------------------------------------------------------
        ' 再計算済みのデータ存在チェック(人件費、交通費の場合のみ)
        '--------------------------------------------------------
        If aplngShoriMode <> P_CON_KBN_ISAN_SHOZOKU Then
            If Not afCheckExeReCalc() Then
                Exit Sub
            End If
        End If


    End If


    '--------------------------------------------------------
    ' 指定従業員の給与区分取得
    '--------------------------------------------------------        
    If Not afGetSalaryKbn() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 抽出条件企業CD取得
    '--------------------------------------------------------        
    If Not afGetFcTenpoConfigAndKigyoCd() Then
        Exit Sub
    End If


    '--------------------------------------------------------
    ' 現データ取得
    '--------------------------------------------------------
    If Not afGetMeisaiData() Then
        Exit Sub
    End If

    If aplngShoriMode <> P_CON_KBN_ISAN_SHOZOKU Then
        '--------------------------------------------------------
        ' 再計算データ取得
        '--------------------------------------------------------
        If Not afGetReCalcMeisaiData() Then
            Exit Sub
        End If
    End If

End Sub


Function afCheckExeBatch()
'************************************************************************
'*  関数名      : Function afCheckExeBatch()
'*  機能概要    : 再計算バッチの処理結果を確認
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp
    Dim xIdx
    Dim objBASP
    
    Set objBASP = Server.CreateObject("BASP21")

    afCheckExeBatch = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT"
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_JINKENHI
        xSql = xSql & " [再計算処理ｽﾃｰﾀｽ_人件費]"
    Case P_CON_KBN_ISAN_KOUTSUHI
        xSql = xSql & " [再計算処理ｽﾃｰﾀｽ_交通費]"
    End Select
    xSql = xSql & " FROM [WTB_違算人件費再計算対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [表示順] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngHyojiJun, 8, 0)    '表示順, numeric(8, 0)


    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afCheckExeBatch(kensakuAjax_IsanLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        Select Case CLng(xTemp)
        Case 0
            '一定時間後に再度確認
            aplngResultCode = P_CON_RESULT_MISHORI
        Case 2
            '正常終了
            Set xParameterList = Nothing
            afCheckExeBatch = True
            Exit Function
        Case 9
            'エラー
            aplngResultCode = G_CON_RESULT_CODE_NG
            Call csOutputLogTxt(err.number, "afCheckExeBatch(kensakuAjax_IsanLayer.asp):バッチエラー", "Error", Session("PROCID"))
            Set xParameterList = Nothing
            Exit Function
        End Select
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

End Function

Function afCheckExeReCalc()
'************************************************************************
'*  関数名      : Function afCheckExeReCalc()
'*  機能概要    : 再計算済みのデータ存在チェック
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp

    afCheckExeReCalc = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & " FROM [WTB_違算人件費再計算対象] WITH(NOLOCK)"
    xSql = xSql & " WHERE"
    xSql = xSql & " [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [表示順] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngHyojiJun, 8, 0)    '表示順, numeric(8, 0)
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_JINKENHI
        xSql = xSql & " AND [再計算処理ｽﾃｰﾀｽ_人件費] = 2"   '(正常終了)
    Case P_CON_KBN_ISAN_KOUTSUHI
        xSql = xSql & " AND [再計算処理ｽﾃｰﾀｽ_交通費] = 2"   '(正常終了)
    End Select

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afCheckExeReCalc(kensakuAjax_IsanLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apblnExecuteBatchFlg = True
        'バッチ起動処理
        If Not asExeCuteBatch() Then
            Exit Function
        End If
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afCheckExeReCalc = True

End Function
    

Function asExecuteBatch() 
'************************************************************************
'*  関数名      : Function asExecuteBatch()
'*  機能概要    : バッチ起動処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
	Dim xExe
	Dim xWshShell

    asExecuteBatch = False

    Set xParameterList = New ParameterList
    '処理ｽﾃｰﾀｽ更新
    xSql = ""
    xSql = xSql & " UPDATE [WTB_違算人件費再計算対象]"
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_JINKENHI
        xSql = xSql & " SET [再計算処理ｽﾃｰﾀｽ_人件費] = 0"   '(未処理)
    Case P_CON_KBN_ISAN_KOUTSUHI
        xSql = xSql & " SET [再計算処理ｽﾃｰﾀｽ_交通費] = 0"   '(未処理)
    End Select
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [表示順] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngHyojiJun, 8, 0)     '表示順, numeric(8, 0)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "asExecuteBatch(kensakuAjax_IsanLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

    'バッチ起動

On Error Resume Next

	' バッチ処理EXEを実行
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "\BATCH\TBP320\TBP320.exe"
	xExe = xExe & " """ & aplngShoriMode & """"
	xExe = xExe & " """ & Session.SessionID & """"
    xExe = xExe & " """ & apstrWorkCreateDate & """"
    xExe = xExe & " """ & apstrServerName & """"
    xExe = xExe & " """ & aplngHyojiJun & """"


	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		aplngResultCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(err.number, "asExecuteBatch(kensakuAjax_IsanLayer.asp):" & err.Description, "Error", Session("PROCID"))
		Exit Function
	End If

    
    asExecuteBatch = True

End Function


Function afGetSalaryKbn()
'************************************************************************
'*  関数名      : Function afGetSalaryKbn()
'*  機能概要    : 給与区分を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xTemp
    Dim xParameterList

    afGetSalaryKbn = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [給与区分]"
    xSql = xSql & " FROM [M_社員] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [社員CD] = ?"

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)     '社員CD, numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetSalaryKbn(kensakuAjax_IsanLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngSalaryKbn = CLng(xTemp)
    Case Else
        'SQL_NG 
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetSalaryKbn = True

End Function

Function afGetMeisaiData()
'************************************************************************
'*  関数名      : Function afGetMeisaiData()
'*  機能概要    : 現データを取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xResultCode

    afGetMeisaiData = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [Z_年月日].[年月日]"
    xSql = xSql & ", DATENAME(weekday, [Z_年月日].[年月日]) AS 曜日"
    xSql = xSql & ",[M_祝祭日].[名称]"
    xSql = xSql & ",ISNULL([M_勤怠基本勤務区分設定].[名称],'公休')"
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_SHOZOKU
        xSql = xSql & ",[B_勤怠F].[店舗CD] AS 現店舗CD"
        xSql = xSql & ",WK_店舗.[店舗名称] AS 現店舗名称"
        xSql = xSql & ",[B_勤怠F].[部署CD] AS 現部署CD"
        xSql = xSql & ",WK_部署.[部署名称] AS 現部署名称"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END AS 再計算店舗CD"
        xSql = xSql & ",WK_履歴_店舗.[店舗名称] AS 再計算店舗名称"
        xSql = xSql & ",CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END AS 再計算部署CD"
        xSql = xSql & ",WK_履歴_部署.[部署名称] AS 再計算部署名称"
    Case P_CON_KBN_ISAN_JINKENHI
        xSql = xSql & ",ISNULL([B_勤怠F].[人件費],0) + ISNULL([B_勤怠ｻﾌﾞF].[月給人件費],0) AS 人件費"
    Case P_CON_KBN_ISAN_KOUTSUHI
        xSql = xSql & ",ISNULL([B_勤怠ｻﾌﾞF].[交通費],0) AS 現自店交通費"
        xSql = xSql & ",ISNULL(SUM([B_応援F].[応援交通費]),0) AS 現応援交通費"
        xSql = xSql & ",ISNULL([B_勤怠修正F].[交通費変更フラグ],0)"
        xSql = xSql & ",ISNULL(SUM([B_応援F].[応援交通費変更フラグ]) + SUM([B_応援F].[交通費支払元変更フラグ]),0) AS 他店入力交通費有無チェック"
    End Select
    xSql = xSql & " FROM [Z_年月日] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_祝祭日] WITH(NOLOCK)"
    xSql = xSql & " ON [Z_年月日].[年月日] = [M_祝祭日].[年月日]"
    xSql = xSql & " LEFT JOIN [B_勤怠F] WITH(NOLOCK)"
    xSql = xSql & " ON [B_勤怠F].[企業CD] = ?"
    xSql = xSql & " AND [B_勤怠F].[社員CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngStaffCd, 8, 0)  '社員CD, numeric(8, 0) 
    xSql = xSql & " AND [B_勤怠F].[年月日] = [Z_年月日].[年月日]"
    xSql = xSql & " LEFT JOIN [M_勤怠基本勤務区分設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_勤怠基本勤務区分設定].[企業CD] IN (0,?)"
    xSql = xSql & " AND [M_勤怠基本勤務区分設定].[区分] = [勤務区分]"
    Call xParameterList.AddNumeric(aplngKigyoCd_Old, 8, 0)  '企業CD, numeric(8, 0)
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_SHOZOKU
        xSql = xSql & " LEFT JOIN [M_社員]  WITH(NOLOCK)"
        xSql = xSql & " ON [B_勤怠F].[企業CD] = [M_社員].[企業CD]" 
        xSql = xSql & " AND [B_勤怠F].[社員CD] = [M_社員].[社員CD]" 
        xSql = xSql & " LEFT JOIN [M_店舗] WK_店舗 WITH (NOLOCK) "
        xSql = xSql & " ON [B_勤怠F].[企業CD] = WK_店舗.[企業CD] "
        xSql = xSql & " AND [B_勤怠F].[店舗CD] = WK_店舗.[店舗CD] "

        xSql = xSql & " LEFT JOIN [M_部署] WK_部署 WITH (NOLOCK) "
        xSql = xSql & " ON [B_勤怠F].[企業CD] = WK_部署.[企業CD] "
        xSql = xSql & " AND [B_勤怠F].[部署CD] = WK_部署.[部署CD] "

        xSql = xSql & " LEFT JOIN [M_店舗] WK_履歴_店舗 WITH (NOLOCK) "
        xSql = xSql & " ON [B_勤怠F].[企業CD] = WK_履歴_店舗.[企業CD] "
        xSql = xSql & " AND CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新店舗CD] ELSE [M_社員].[店舗CD] END = WK_履歴_店舗.[店舗CD] "
        xSql = xSql & " LEFT JOIN [M_部署] WK_履歴_部署 WITH (NOLOCK) "
        xSql = xSql & " ON [B_勤怠F].[企業CD] = WK_履歴_部署.[企業CD] "
        xSql = xSql & " AND CASE WHEN [M_社員].[新店舗開始日] <= [Z_年月日].[年月日] THEN [M_社員].[新部署CD] ELSE [M_社員].[部署CD] END = WK_履歴_部署.[部署CD] "
    Case P_CON_KBN_ISAN_JINKENHI
        xSql = xSql & " LEFT JOIN [B_勤怠ｻﾌﾞF] WITH(NOLOCK)"
        xSql = xSql & " ON [B_勤怠F].[企業CD] = [B_勤怠ｻﾌﾞF].[企業CD]"
        xSql = xSql & " AND [B_勤怠F].[社員CD] = [B_勤怠ｻﾌﾞF].[社員CD]"
        xSql = xSql & " AND [B_勤怠F].[年月日] = [B_勤怠ｻﾌﾞF].[年月日]"

    Case P_CON_KBN_ISAN_KOUTSUHI
        xSql = xSql & " LEFT JOIN [B_勤怠修正F] WITH(NOLOCK)"
        xSql = xSql & " ON [B_勤怠F].[企業CD] = [B_勤怠修正F].[企業CD]"
        xSql = xSql & " AND [B_勤怠F].[社員CD] = [B_勤怠修正F].[社員CD]"
        xSql = xSql & " AND [B_勤怠F].[年月日] = [B_勤怠修正F].[年月日]"     
        xSql = xSql & " LEFT JOIN [B_勤怠ｻﾌﾞF] WITH(NOLOCK)"
        xSql = xSql & " ON [B_勤怠F].[企業CD] = [B_勤怠ｻﾌﾞF].[企業CD]"
        xSql = xSql & " AND [B_勤怠F].[社員CD] = [B_勤怠ｻﾌﾞF].[社員CD]"
        xSql = xSql & " AND [B_勤怠F].[年月日] = [B_勤怠ｻﾌﾞF].[年月日]"
        xSql = xSql & " LEFT JOIN [B_応援F] WITH(NOLOCK)"
        xSql = xSql & " ON [B_勤怠F].[企業CD] = [B_応援F].[企業CD]"
        xSql = xSql & " AND [B_勤怠F].[社員CD] = [B_応援F].[社員CD]"
        xSql = xSql & " AND [B_勤怠F].[年月日] = [B_応援F].[年月日]"
    End Select
    xSql = xSql & " WHERE [Z_年月日].[年月日] BETWEEN ? AND ?"

    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
    Call xParameterList.AddVarchar(apstrGatsudoTo, 10)     '対象月度終了日, varchar(10)  
    If aplngShoriMode = P_CON_KBN_ISAN_KOUTSUHI Then
        xSql = xSql & " GROUP BY "  
        xSql = xSql & " [Z_年月日].[年月日] "  
        xSql = xSql & ",[M_祝祭日].[名称] "  
        xSql = xSql & ",[M_勤怠基本勤務区分設定].[名称] "  
        xSql = xSql & ",[B_勤怠ｻﾌﾞF].[交通費] "  
        xSql = xSql & ",[B_勤怠修正F].[交通費変更フラグ] "  
    End If
    xSql = xSql & " ORDER BY [Z_年月日].[年月日]"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afGetMeisaiData(kensakuAjax_IsanLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        Select Case aplngShoriMode
        Case P_CON_KBN_ISAN_JINKENHI
            aplngJinkenhiSum = 0
            For xIdx = 0 To apMeisaiCnt - 1
                aplngJinkenhiSum = aplngJinkenhiSum + CLng(apMeisaiTbl(4,xIdx))
            Next
        Case P_CON_KBN_ISAN_KOUTSUHI
            aplngJitenKoutsuhiSum = 0
            aplngTatenKoutsuhiSum = 0
            For xIdx = 0 To apMeisaiCnt - 1
                aplngJitenKoutsuhiSum = aplngJitenKoutsuhiSum + CLng(apMeisaiTbl(4,xIdx))
                aplngTatenKoutsuhiSum = aplngTatenKoutsuhiSum + CLng(apMeisaiTbl(5,xIdx))
            Next
        End Select
    Case Else
        'SQL_NG 
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetMeisaiData = True

End Function

Function afGetReCalcMeisaiData() 
'************************************************************************
'*  関数名      : Function afGetReCalcMeisaiData()
'*  機能概要    : 再計算データを取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xResultCode

    afGetReCalcMeisaiData = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " WK_年月日.[年月日]"
    
    Select Case aplngShoriMode 
    Case P_CON_KBN_ISAN_JINKENHI
        xSql = xSql & ",ISNULL([再計算人件費],0)"
        xSql = xSql & " FROM"
        xSql = xSql & "(SELECT [年月日] FROM [Z_年月日] WHERE [年月日] BETWEEN ? AND ? ) WK_年月日" 
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apstrGatsudoTo, 10)     '対象月度終了日, varchar(10)
        xSql = xSql & " FULL JOIN"
        xSql = xSql & "(SELECT"
        xSql = xSql & " [年月日]"
        xSql = xSql & " ,[再計算人件費]"
        xSql = xSql & " FROM [WTB_違算人件費再計算対象_再計算人件費] WITH(NOLOCK)"
    Case P_CON_KBN_ISAN_KOUTSUHI
        xSql = xSql & ",ISNULL([再計算交通費_自店],0)"
        xSql = xSql & ",ISNULL([再計算交通費_他店],0)"
        xSql = xSql & " FROM"
        xSql = xSql & "(SELECT [年月日] FROM [Z_年月日] WHERE [年月日] BETWEEN ? AND ? ) WK_年月日" 
        Call xParameterList.AddVarchar(apstrGatsudoFrom, 10)     '対象月度開始日, varchar(10)
        Call xParameterList.AddVarchar(apstrGatsudoTo, 10)     '対象月度終了日, varchar(10)
        xSql = xSql & " FULL JOIN"
        xSql = xSql & "(SELECT"
        xSql = xSql & " [年月日]"
        xSql = xSql & " ,[再計算交通費_自店]"
        xSql = xSql & " ,[再計算交通費_他店]"
        xSql = xSql & " FROM [WTB_違算人件費再計算対象_再計算交通費] WITH(NOLOCK)"


    End Select


    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [表示順] = ?"
    xSql = xSql & ") WK_再計算"
    xSql = xSql & " ON WK_年月日.[年月日] = WK_再計算.[年月日]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngHyojiJun, 8, 0)    '表示順, numeric(8, 0)
    xSql = xSql & " ORDER BY [年月日] ASC"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apReCalcMeisaiCnt, apReCalcMeisaiTbl, "afGetReCalcMeisaiData(kensakuAjax_IsanLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnMeisaiResultFlg = True
        Select Case aplngShoriMode
        Case P_CON_KBN_ISAN_JINKENHI
            aplngReCalcJinkenhiSum = 0
            For xIdx = 0 To apReCalcMeisaiCnt - 1
                aplngReCalcJinkenhiSum = aplngReCalcJinkenhiSum + CLng(apReCalcMeisaiTbl(1,xIdx))
            Next
            aplngJinkenhiSabunSum = aplngReCalcJinkenhiSum - aplngJinkenhiSum
        Case P_CON_KBN_ISAN_KOUTSUHI
            aplngReCalcJitenKoutsuhiSum = 0
            aplngReCalcTatenKoutsuhiSum = 0
            For xIdx = 0 To apReCalcMeisaiCnt - 1
                aplngReCalcJitenKoutsuhiSum = aplngReCalcJitenKoutsuhiSum + CLng(apReCalcMeisaiTbl(1,xIdx))
                aplngReCalcTatenKoutsuhiSum = aplngReCalcTatenKoutsuhiSum + CLng(apReCalcMeisaiTbl(2,xIdx))
            Next
            aplngKoutsuhiSabunSum = aplngReCalcJitenKoutsuhiSum + aplngReCalcTatenKoutsuhiSum - aplngJitenKoutsuhiSum - aplngTatenKoutsuhiSum
        End Select
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG 
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afGetReCalcMeisaiData = True
End Function

Sub asCreateHtml_IsanLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_IsanLayer()
'*  機能概要    : 違算詳細履歴レイヤのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xIdx
%>

<form id="frmIsan" name="frmIsan">
    <div class="clearfix">
        <div class="divKensakuJyoken left divKensakuFrame" style="margin:5px;width:500px;">
            <table>
            <tr>
                <td width="80px" nowrap>
                    従業員コード
                </td>
                <td>：</td>
                <td width="160px" nowrap><% cwStr(aplngStaffCd) %>
                </td>
                <td width="80px" nowrap>従業員区分</td>
                <td>：</td>
                <td width="160px" nowrap>
                    <%
                    Select Case aplngStaffKbn
                    Case 0
                        cwStr("社員")
                    Case 1
                        cwStr("パート")
                    Case 2
                        cwStr("アルバイト")
                    End Select
                    %>
                </td>
            </tr>
            <tr>
                <td width="80px" nowrap>従業員氏名</td>
                <td>：</td>
                <td width="160px" nowrap><% cwStr(apstrStaffName) %></td>
                <td width="80px" nowrap>給与区分</td>
                <td>：</td>
                <td width="160px" nowrap>
                    <%
                    Select Case aplngSalaryKbn
                    Case P_CON_KBN_SALARY_GEKKYU
                        cwStr("月給")
                    Case P_CON_KBN_SALARY_NIKKYU
                        cwStr("日給")
                    Case P_CON_KBN_SALARY_JIKYU
                        cwStr("時給")
                    End Select
                    %>
                </td>
            </tr>
            </table>
        </div>
    </div>
    <div style="margin-top:20px;">
    <% If aplngShoriMode = P_CON_KBN_ISAN_KOUTSUHI Then %>
    <table class="tbl_radius tbl_shadow tbl_border" style="margin:10px 10px 10px 180px;">
        <tr><td class="cell_field_layer_kotsuhi cell_center" style="width:50px;"></td></tr>
        
    </table>
    <div style="margin:-25px 10px 10px 250px;">入力交通費あり</div>
    <% End If %>
    <table class="tbl_radius tbl_shadow tbl_border" style="float:left;">
<% 
        Call asCreateHtml_IsanLayer_Header() 
        If apMeisaiCnt > 0 Then
            For xIdx = 0 To apMeisaiCnt - 1
                Call asCreateHtml_IsanLayer_Meisai(xIdx) 
            Next
        End If
        Call asCreateHtml_IsanLayer_Footer() 
%>

    </table>
    </div>
    <div id="divReCalcResult" style="float:left;">
        <% Call asCreateHtml_IsanLayer_Result() %>
    </div>
    <% Call csWriteHiddenHtml("hidResultCode", "", aplngResultCode, agblnDebugMode) %>

</form>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock_IsanLayer" style="display:none">
</div>
<img id="imgAjaxWait_IsanLayer" src="<% cwStr(G_CON_IMG_ICON_AJAX_WAIT) %>">
<div id="idAjaxWaitBlock_IsanLayer">&nbsp;</div>

<%

End Sub

Sub asCreateHtml_IsanLayer_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_IsanLayer_Header()
'*  機能概要    : 違算詳細履歴レイヤのヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_JINKENHI
%>
<tr>
    <td class="cell_header_layer cell_center" style="width:50px" colspan="3">合計</td>
    <td class="cell_field_layer_same cell_right" id="idAddCalc_Header" name="idAddCalc" style="width:70px"><% cwStr(afFormatCommaNumber(aplngJinkenhiSum,0)) %></td>
</tr>
<%  Case P_CON_KBN_ISAN_KOUTSUHI %>
<tr>
    <td class="cell_header_layer cell_center" style="width:50px" colspan="3">合計</td>
    <td class="cell_field_layer_same cell_right" id="idAddJitenCalc_Header" name="idAddCalc" style="width:70px"><% cwStr(afFormatCommaNumber(aplngJitenKoutsuhiSum,0)) %></td>
    <td class="cell_field_layer_same cell_right" id="idAddTatenCalc_Header" name="idAddCalc" style="width:70px"><% cwStr(afFormatCommaNumber(aplngTatenKoutsuhiSum,0)) %></td>
</tr>
<%  End Select %>
<tr>
    <td class="cell_header_layer cell_center" style="width:50px" rowspan="2">日付</td>
    <td class="cell_header_layer cell_center" style="width:30px" rowspan="2">曜日</td>
    <td class="cell_header_layer cell_center" style="width:50px" rowspan="2">勤務<br />区分</td>
<%
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_SHOZOKU
%>

    <td class="cell_header_layer cell_center" colspan="2">現所属</td>
    <td class="cell_header_layer cell_center" colspan="2">再計算所属</td>
<%  Case P_CON_KBN_ISAN_JINKENHI %>
    <td class="cell_header_layer cell_center" >現人件費</td>
<%  Case P_CON_KBN_ISAN_KOUTSUHI %>
    <td class="cell_header_layer cell_center" colspan="2">現交通費</td>
<%  End Select
%>
</tr>
<tr>
<%
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_SHOZOKU
%>
    <td class="cell_header_layer cell_center" style="width:100px">店舗</td>
    <td class="cell_header_layer cell_center" style="width:100px">部署</td>
    <td class="cell_header_layer cell_center" style="width:100px">店舗</td>
    <td class="cell_header_layer cell_center" style="width:100px">部署</td>
<%  Case P_CON_KBN_ISAN_KOUTSUHI %>
    <td class="cell_header_layer cell_center" style="width:70px">自店</td>
    <td class="cell_header_layer cell_center" style="width:70px">応援</td>
<%  End Select
%>
</tr>


<%  

End Sub

Sub asCreateHtml_IsanLayer_Meisai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_IsanLayer_Meisai()
'*  機能概要    : 違算詳細履歴レイヤの明細HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xColor
    Dim xDate
    Dim xSame
    Dim xDif

    xDate = apMeisaiTbl(0, vIdx)
    Select Case WeekDay(xDate)
    Case 1
        xColor = "color:red"
    Case 7
        xColor = "color:blue"
    Case Else
        xColor = "color:black"
    End Select
    If apMeisaiTbl(2, vIdx) <> "" Then
        xColor = "color:red"
    End If

    xSame = "cell_field_layer_same"
    xDif = "cell_field_layer_kotsuhi"

%>
<tr>
    <td class="cell_field_layer_same cell_center" style="<% cwStr(xColor)%>">
        <% cwStr(apMeisaiTbl(0, vIdx)) %>
    </td>
    <td class="cell_field_layer_same cell_center" style="<% cwStr(xColor)%>">
        <% cwStr(Left(apMeisaiTbl(1, vIdx),1)) %>
    </td>
    <td class="cell_field_layer_same cell_center" nowrap>
        <% cwStr(apMeisaiTbl(3, vIdx)) %>
    </td>
<%
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_SHOZOKU
%>
    <td class="cell_field_layer_same cell_center" nowrap>
        <% cwStr(apMeisaiTbl(5, vIdx)) %>
    </td>
    <td class="cell_field_layer_same cell_center" nowrap>
        <% cwStr(apMeisaiTbl(7, vIdx)) %>
    </td>
    <td class="cell_field_layer_same cell_center" nowrap>
        <% cwStr(apMeisaiTbl(9, vIdx)) %>
    </td>
    <td class="cell_field_layer_same cell_center" nowrap>
        <% cwStr(apMeisaiTbl(11, vIdx)) %>
    </td>

<%  Case P_CON_KBN_ISAN_JINKENHI %>
    <td class="cell_field_layer_same cell_right">
        <% cwStr(afFormatCommaNumber(apMeisaiTbl(4, vIdx),0)) %>
    </td>
<%  Case P_CON_KBN_ISAN_KOUTSUHI %>
    <td class="cell_right <% cwStr(cfIIf(CLng(apMeisaiTbl(6, vIdx))<>1,xSame,xDif)) %>">
        <% cwStr(afFormatCommaNumber(apMeisaiTbl(4, vIdx),0)) %>
    </td>
    <td class="cell_right <% cwStr(cfIIf(CLng(apMeisaiTbl(7, vIdx))<1,xSame,xDif)) %>">
        <% cwStr(afFormatCommaNumber(apMeisaiTbl(5, vIdx),0)) %>
    </td>
<%  End Select
%>
</tr>

<%  
End Sub


Sub asCreateHtml_IsanLayer_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_IsanLayer_Result()
'*  機能概要    : 違算詳細履歴レイヤの再計算明細HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xIdx
    Dim xSame
    Dim xDif
    Dim xColor
    Dim xColorSum

    xSame = "cell_field_layer_same"
    xDif = "cell_field_layer_kotsuhi"
%>

    <table class="tbl_radius tbl_shadow tbl_border">
<%
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_JINKENHI
    
        xColorSum = ""
        If aplngJinkenhiSabunSum < 0 Then
            xColorSum = "color:red;" 
        End If
    
%>
    <!-- 合計ヘッダ -->
    <tr>
        <td class="cell_field_odd cell_right" id="idAddReCalc_Header" name="idAddReCalc" style="width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngReCalcJinkenhiSum,0)) %></td>
        <td class="cell_field_odd cell_right" id="idAddSagaku_Header" name="idAddSagaku" style="<% cwStr(xColorSum)%> width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngJinkenhiSabunSum,0)) %></td>
    </tr>
    <tr>
        <td class="cell_header_layer cell_center" rowspan="2" style="width:70px" nowrap>再計算<br />人件費</td>
        <td class="cell_header_layer cell_center" rowspan="2" style="width:80px" nowrap>差額</td>
    </tr>
    <tr></tr>
    <% If apblnMeisaiResultFlg Then %>
        <% For xIdx = 0 To apReCalcMeisaiCnt - 1
            xColor = ""
            If CCur(apReCalcMeisaiTbl(1,xIdx)) - CCur(apMeisaiTbl(4,xIdx)) < 0 Then
                xColor = "color:red;"
            End If
        %>
        <tr>
            <td class="cell_field_layer_same cell_right" style="width:70px" nowrap><% cwStr(afFormatCommaNumber(apReCalcMeisaiTbl(1,xIdx),0)) %></td>
            <td class="cell_field_layer_same cell_right" style="<% cwStr(xColor)%> width:70px" nowrap><% cwStr(afFormatCommaNumber(CCur(apReCalcMeisaiTbl(1,xIdx)) - CCur(apMeisaiTbl(4,xIdx)),0)) %></td>
        </tr>
        <% Next %>
    <% End If %>
    <!-- 合計フッタ -->

    <tr>
        <td class="cell_field_odd cell_right" style="width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngReCalcJinkenhiSum,0)) %></td>
        <td class="cell_field_odd cell_right" style="<% cwStr(xColorSum)%> width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngJinkenhiSabunSum,0)) %></td>
    </tr>
<%  Case P_CON_KBN_ISAN_KOUTSUHI 
    
        xColorSum = ""
        If aplngKoutsuhiSabunSum < 0 Then
            xColorSum = "color:red;" 
        End If    
%>
    <!-- 合計ヘッダ -->
    <tr>
        <td class="cell_field_odd cell_right" id="idAddReCalcJitenKoutsuhi_Header" name="idAddReCalc" style="width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngReCalcJitenKoutsuhiSum,0)) %></td>
        <td class="cell_field_odd cell_right" id="idAddReCalcTatenKoutsuhi_Header" name="idAddReCalc" style="width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngReCalcTatenKoutsuhiSum,0)) %></td>
        <td class="cell_field_odd cell_right" id="idAddSagakuKoutsuhi_Header" name="idAddSagaku" style="<% cwStr(xColorSum)%> width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngKoutsuhiSabunSum,0)) %></td>
    </tr>
    <tr>
        <td class="cell_header_layer cell_center" colspan="2" nowrap>再計算交通費</td>
        <td class="cell_header_layer cell_center" rowspan="2" nowrap>差額</td>
    </tr>
    <tr>
        <td class="cell_header_layer cell_center" style="width:70px" nowrap>自店</td>
        <td class="cell_header_layer cell_center" style="width:70px" nowrap>他店</td>
    </tr>
    <% If apblnMeisaiResultFlg Then %>
        <% For xIdx = 0 To apReCalcMeisaiCnt - 1%>
        <%
            xColor = ""
            If CCur(apReCalcMeisaiTbl(2,xIdx)) + CCur(apReCalcMeisaiTbl(1,xIdx)) - CCur(apMeisaiTbl(4,xIdx)) - CCur(apMeisaiTbl(5,xIdx)) < 0 Then
                xColor = "color:red;"
            End If
        %>
        <tr>
            <td class="cell_right <% cwStr(cfIIf(CLng(apMeisaiTbl(6, xIdx))<>1,xSame,xDif)) %>">
                <% cwStr(afFormatCommaNumber(apReCalcMeisaiTbl(1,xIdx),0)) %>
            </td>
            <td class="cell_right <% cwStr(cfIIf(CLng(apMeisaiTbl(7, xIdx))<>1,xSame,xDif)) %>">
                <% cwStr(afFormatCommaNumber(apReCalcMeisaiTbl(2,xIdx),0)) %>
            </td>
            <td class="cell_right <% cwStr(xSame) %>" style="<% cwStr(xColor) %>">
                <% cwStr(afFormatCommaNumber(CCur(apReCalcMeisaiTbl(2,xIdx)) + CCur(apReCalcMeisaiTbl(1,xIdx)) - CCur(apMeisaiTbl(4,xIdx)) - CCur(apMeisaiTbl(5,xIdx)),0)) %>
            </td>
        </tr>
        <% Next %>
    <% End If %>
    <!-- 合計フッタ -->
    <tr>
        <td class="cell_field_odd cell_right" style="width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngReCalcJitenKoutsuhiSum,0)) %></td>
        <td class="cell_field_odd cell_right" style="width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngReCalcTatenKoutsuhiSum,0)) %></td>
        <td class="cell_field_odd cell_right" style="<% cwStr(xColorSum)%> width:70px" nowrap><% cwStr(afFormatCommaNumber(aplngKoutsuhiSabunSum,0)) %></td>
    </tr>
<%  End Select %>
    </table>
    <% Call csWriteHiddenHtml("hidResultCode", "", aplngResultCode, agblnDebugMode) %>
<%
End Sub


Function asCreateHtml_IsanLayer_Footer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_IsanLayer_Footer()
'*  機能概要    : 違算詳細履歴レイヤの再計算明細HTML(フッタ)を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Select Case aplngShoriMode
    Case P_CON_KBN_ISAN_JINKENHI
%>
<tr>
    <td class="cell_header_layer cell_center" style="width:50px" colspan="3">合計</td>
    <td class="cell_field_layer_same cell_right" style="width:70px"><% cwStr(afFormatCommaNumber(aplngJinkenhiSum,0)) %></td>

</tr>
<%  Case P_CON_KBN_ISAN_KOUTSUHI %>
<tr>
    <td class="cell_header_layer cell_center" style="width:50px" colspan="3">合計</td>
    <td class="cell_field_layer_same cell_right" style="width:70px"><% cwStr(afFormatCommaNumber(aplngJitenKoutsuhiSum,0)) %></td>
    <td class="cell_field_layer_same cell_right" style="width:70px"><% cwStr(afFormatCommaNumber(aplngTatenKoutsuhiSum,0)) %></td>

</tr>
<% End Select 

End Function
%>
