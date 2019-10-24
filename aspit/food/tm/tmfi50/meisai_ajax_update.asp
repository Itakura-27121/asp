<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfi50/const.asp"-->
<!--#INCLUDE FILE="../tmfi50/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
    Dim apKijunNissu
    Dim apKijunUriageKingaku
    Dim apUpdatePhase
    Dim apTenpoCd               '店舗CD
	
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
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
    apKijunNissu                = apRequestDataMap.GetLng("idKijunNissu", 0)
    apKijunUriageKingaku        = apRequestDataMap.GetLng("idKijunUriageKingaku", 0)
    apUpdatePhase               = apRequestDataMap.GetLng("UpdatePhase", P_CON_UPDATE_PHASE_CHECK)
    apTenpoCd                   = apRequestDataMap.GetLng("idTenpoCd", 0)
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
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
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_MeisaiUpdate()
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
	If Not afUpdateWork_Input() Then
        apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If

    Select Case apUpdatePhase
    Case P_CON_UPDATE_PHASE_CHECK
	    If Not afSetHacchuryoCheckFlag() Then
            apintResultCode = G_CON_RESULT_CODE_NG
	    End If
	    
		Exit Sub
    Case P_CON_UPDATE_PHASE_UPDATE
        'トランザクション開始
	    objConn.BeginTrans
	
	    '--------------------------------------------------------
	    ' 他ユーザにより更新が行われていないかをチェック
	    '--------------------------------------------------------
'	    Select Case afValidate_Exist_UpdateOtherUser()
'	    Case SQL_NG
'		    apintResultCode = G_CON_RESULT_CODE_NG
'		    objConn.RollbackTrans
'		    Exit Sub
'	    Case SQL_DATA_NONE
'		    'OK
'	    Case Else
'		    '他ユーザによる更新あり
'		    apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
'		    objConn.RollbackTrans
'		    Exit Sub
'	    End Select
	
	    '--------------------------------------------------------
	    ' 実テーブルの更新・削除
	    '--------------------------------------------------------
	    'M_履歴_食材管理設定の登録
	    If Not afInsertTable_Rireki() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If	
	
	    'M_食材管理設定の削除
	    If Not afDeleteTable() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If

        'M_食材管理設定の登録
	    If Not afInsertTable() Then
            apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If

        'M_発注支援基本設定の更新
	    If Not afUpdateTable_Sien() Then
           apintResultCode = G_CON_RESULT_CODE_NG
		    objConn.RollbackTrans
		    Exit Sub
	    End If
		
        'コミット
	    objConn.CommitTrans
    End Select
	
End Sub


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_update.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
    Dim xstrShokuzaiCd
	Dim xlngTeiryo
    Dim xintKubun
   
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False
	
	xstrShokuzaiCd  = apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xintKubun		= apRequestDataMap.GetInt("intShienKubun_" & vIdx, 0)
	xlngTeiryo		= apRequestDataMap.GetLng("lngTeiryo_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"

	xSql = xSql & "[発注支援計算方法] = ?"
	Call xParameterList.AddNumeric(xintKubun, 1, 0)	            '発注支援計算方法, numeric(1, 0)
	xSql = xSql & ",[発注定量] = ?"
	Call xParameterList.AddNumeric(xlngTeiryo, 7, 0)	        '発注定量, numeric(7, 0)

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)		    '企業食材CD, varchar(13)

	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function

Function afSetKijunCheckFlag()
'************************************************************************
'*  関数名      : Function afSetKijunCheckFlag
'*  機能概要    : 基準チェックフラグを設定する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 定量(売上連動)の設定がある場合は要チェック
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afSetKijunCheckFlag = False
	
	Set xParameterList = New ParameterList
    '表示中のワークに定量(売上連動)が存在するかチェック

	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM "
    xSql = xSql & "    WM_食材管理設定2014 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 = 1 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
        apintResultCode = P_CON_RESULT_CODE_UPDATE_CHECK_NEED
'		apKijunCheckFlag = 1
	Case Else
		'SQL_DATA_NONE
	    xParameterList.Clear()

        '設定済みの食材の設定値の中に定量(売上連動)が存在するかチェック
        '表示中の食材は表示中の設定が優先

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      'X'  "
        xSql = xSql & "FROM "
        xSql = xSql & "    M_食材管理設定  "
        xSql = xSql & "    LEFT JOIN WM_食材管理設定2014  "
        xSql = xSql & "        ON WM_食材管理設定2014.企業CD = M_食材管理設定.企業CD  "
        xSql = xSql & "        AND WM_食材管理設定2014.店舗CD = M_食材管理設定.店舗CD  "
        xSql = xSql & "        AND WM_食材管理設定2014.企業食材CD = M_食材管理設定.企業食材CD  "
        xSql = xSql & "        AND WM_食材管理設定2014.SESSIONID = ? "
        xSql = xSql & "        AND WM_食材管理設定2014.作成日時 = ? "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M_食材管理設定.企業CD = ? "
        xSql = xSql & "    AND M_食材管理設定.店舗CD = ? "
        xSql = xSql & "    AND ISNULL(WM_食材管理設定2014.発注支援計算方法, M_食材管理設定.発注支援計算方法) = 1 "

	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD

	    Select Case cfIsExistData_Param(xSql, xParameterList, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Set xParameterList = Nothing
		    Exit Function
	    Case SQL_DATA_NONE
		    'apKijunCheckFlag = 0
	    Case Else
		    'SQL_SUCCESS
            apintResultCode = P_CON_RESULT_CODE_UPDATE_CHECK_NEED
		    'apKijunCheckFlag = 1
	    End Select
	End Select
	
	Set xParameterList = Nothing
	
	afSetKijunCheckFlag = True
	
End Function

Function afSetHacchuryoCheckFlag()
'************************************************************************
'*  関数名      : Function afSetHacchuryoCheckFlag
'*  機能概要    : 発注量チェックフラグを設定する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afSetHacchuryoCheckFlag = False
	
	Set xParameterList = New ParameterList
    '表示中のワークに定量(固定 or 売上連動)のデータの定量数でNULLが存在するかチェック

	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM "
    xSql = xSql & "    WM_食材管理設定2014 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
    xSql = xSql & "    AND WM_食材管理設定2014.発注定量 IS NULL "
    xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 in (" & P_CON_SHIEN_KUBUN_KOTEI & " ," & P_CON_SHIEN_KUBUN_RENDO & ")"
	
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
        apintResultCode = P_CON_RESULT_CODE_UPDATE_CHECK_NEED
	Case Else
		'SQL_DATA_NONE
		'対象外と使用量予測の発注定量に0を更新
		xParameterList.Clear()
		xSql = ""
	    xSql = xSql & "UPDATE [WM_食材管理設定2014] SET "
        xSql = xSql & "[発注定量] = 0 "
        xSql = xSql & "WHERE "
        xSql = xSql & "    WM_食材管理設定2014.SESSIONID = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.作成日時 = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.企業CD = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.店舗CD = ? "
        xSql = xSql & "    AND WM_食材管理設定2014.発注支援計算方法 in (" & P_CON_SHIEN_KUBUN_TAISHOGAI & " ," & P_CON_SHIEN_KUBUN_YOSOKU & ")"

	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD
	    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	        '店舗CD
	    
	    'UPDATE実行
	    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSetKijunCheckFlag(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Set xParameterList = Nothing
		    Exit Function
	    End If	
	End Select
	
	Set xParameterList = Nothing
	
	afSetHacchuryoCheckFlag = True
	
End Function
Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_食材管理設定]"
	xSql = xSql & " WHERE [更新日付] > ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付, varchar(19)
	
	afValidate_Exist_UpdateOtherUser = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afInsertTable_Rireki()
'************************************************************************
'*  関数名      : Function afInsertTable_Rireki
'*  機能概要    : M_履歴_食材管理設定への登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertTable_Rireki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO M_履歴_食材管理設定"
	xSql = xSql & " (変更日付"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",業態CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部門CD"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",発注支援計算方法"
	xSql = xSql & ",発注定量"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"	
	
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS 変更日付"
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)			'更新日付, varchar(19)
	xSql = xSql & ",M_食材管理設定.企業CD"
	xSql = xSql & ",M_食材管理設定.業態CD"
	xSql = xSql & ",M_食材管理設定.店舗CD"
	xSql = xSql & ",M_食材管理設定.部門CD"
	xSql = xSql & ",M_食材管理設定.企業食材CD"
	xSql = xSql & ",M_食材管理設定.発注支援計算方法"
	xSql = xSql & ",M_食材管理設定.発注定量"
	xSql = xSql & ",M_食材管理設定.ﾕｰｻﾞID"
	xSql = xSql & ",M_食材管理設定.更新日付"
	xSql = xSql & " FROM [M_食材管理設定]"
	xSql = xSql & " INNER JOIN WM_食材管理設定2014"
	xSql = xSql & " ON M_食材管理設定.企業CD = WM_食材管理設定2014.企業CD"
	xSql = xSql & " AND M_食材管理設定.店舗CD = WM_食材管理設定2014.店舗CD"
	xSql = xSql & " AND M_食材管理設定.業態CD = 0"
	xSql = xSql & " AND M_食材管理設定.部門CD = 0"
	xSql = xSql & " AND M_食材管理設定.企業食材CD = WM_食材管理設定2014.企業食材CD"
	
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable_Rireki(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afInsertTable_Rireki = True
	
End Function

Function afDeleteTable()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : [M_食材管理設定]の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteTable = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "DELETE M_食材管理設定"
	xSql = xSql & " FROM M_食材管理設定"
	xSql = xSql & " INNER JOIN WM_食材管理設定2014 WITH(NOLOCK)"
	xSql = xSql & " ON M_食材管理設定.企業CD = WM_食材管理設定2014.企業CD"
	xSql = xSql & " AND M_食材管理設定.店舗CD = WM_食材管理設定2014.店舗CD"
    xSql = xSql & " AND M_食材管理設定.企業食材CD = WM_食材管理設定2014.企業食材CD"
	xSql = xSql & " WHERE WM_食材管理設定2014.SESSIONID = ? "
	xSql = xSql & " AND WM_食材管理設定2014.作成日時 = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)

	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertTable = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_食材管理設定] "
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",0 AS 業態CD"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",0 AS 部門CD"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",? AS ﾕｰｻﾞID"
	xSql = xSql & ",? AS 更新日付"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)			'更新日付, varchar(19)
	xSql = xSql & " FROM [WM_食材管理設定2014]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [発注支援計算方法] <> 9 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertTable(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing

	afInsertTable = True
	
End Function

Function afUpdateTable_Sien()
'************************************************************************
'*  関数名      : Function afUpdateTable_Sien
'*  機能概要    : [M_発注支援基本設定]の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : MERGEを使用するにはおそらくSqlServer 2008 R2 NativeClient が必要。
'*              : APサーバーに未インストールなのでSelectしてinsert,updateを分岐させる方法に変更
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_Sien = False
	
	Set xParameterList = New ParameterList
	
	'selectしてあればUPDATE、なければINSERT
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X'  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_発注支援基本設定  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_発注支援基本設定.企業CD = ? "
    xSql = xSql & "    AND M_発注支援基本設定.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)             '店舗CD

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdateTable_Sien(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "INSERT INTO M_発注支援基本設定 (  "
        xSql = xSql & "    企業CD "
        xSql = xSql & "    , 店舗CD "
        xSql = xSql & "    , 基準日数 "
        xSql = xSql & "    , 基準売上金額 "
        xSql = xSql & "    , ﾕｰｻﾞID "
        xSql = xSql & "    , 更新日付 "
        xSql = xSql & ")  "
        xSql = xSql & "VALUES (  "
        xSql = xSql & "         ? " '企業CD
        xSql = xSql & "       , ? " '店舗CD
        xSql = xSql & "       , ? " '基準日数
        xSql = xSql & "       , ? " '基準売上金額
        xSql = xSql & "       , ? " 'ﾕｰｻﾞID
        xSql = xSql & "       , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) " '更新日付
        xSql = xSql & ")  "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        Call xParameterList.AddNumeric(apTenpoCd, 4, 0)             '店舗CD
        Call xParameterList.AddNumeric(apKijunNissu, 2, 0)          '基準日数
        Call xParameterList.AddNumeric(apKijunUriageKingaku, 8, 0)  '基準売上金額
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
	Case Else
        'SQL_SUCCESS
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE M_発注支援基本設定  "
        xSql = xSql & "SET "
        xSql = xSql & "      基準日数 = ? "
        xSql = xSql & "    , 基準売上金額 = ? "
        xSql = xSql & "    , ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(apKijunNissu, 2, 0)          '基準日数
        Call xParameterList.AddNumeric(apKijunUriageKingaku, 8, 0)  '基準売上金額
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
        xSql = xSql & "    , 更新日付 = CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) "
        xSql = xSql & "WHERE "
        xSql = xSql & "    企業CD = ? "
        xSql = xSql & "    AND 店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        Call xParameterList.AddNumeric(apTenpoCd, 4, 0)             '店舗CD
    End Select

'    xSql = ""
'    xSql = xSql & "MERGE INTO M_発注支援基本設定  "
'    xSql = xSql & "    USING (  "
'    xSql = xSql & "        SELECT "
'    xSql = xSql & "              ?                                                                          AS 企業CD "
'    xSql = xSql & "            , ?                                                                          AS 店舗CD "
'    xSql = xSql & "            , ?                                                                          AS 基準日数 "
'    xSql = xSql & "            , ?                                                                          AS 基準売上金額 "
'    xSql = xSql & "            , 0                                                                          AS 安全値 "
'    xSql = xSql & "            , 0                                                                          AS 安全区分 "
'    xSql = xSql & "            , ?                                                                          AS ﾕｰｻﾞID "
'    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
'    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)             '店舗CD
'    Call xParameterList.AddNumeric(apKijunNissu, 2, 0)          '基準日数
'    Call xParameterList.AddNumeric(apKijunUriageKingaku, 8, 0)  '基準売上金額
'    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID
'    xSql = xSql & "            , CONVERT(VARCHAR, GETDATE(), 111) + ' ' + CONVERT(CHAR (8), GETDATE(), 108) AS 更新日付 "
'    xSql = xSql & "    ) AS SOURCE  "
'    xSql = xSql & "        ON (  "
'    xSql = xSql & "            M_発注支援基本設定.企業CD = SOURCE.企業CD  "
'    xSql = xSql & "            AND M_発注支援基本設定.店舗CD = SOURCE.店舗CD "
'    xSql = xSql & "        ) "
'    xSql = xSql & "WHEN MATCHED THEN UPDATE  "
'    xSql = xSql & "    SET "
'    xSql = xSql & "        M_発注支援基本設定.基準日数 = SOURCE.基準日数 "
'    xSql = xSql & "        , M_発注支援基本設定.基準売上金額 = SOURCE.基準売上金額 "
'    xSql = xSql & "        , M_発注支援基本設定.ﾕｰｻﾞID = SOURCE.ﾕｰｻﾞID "
'    xSql = xSql & "        , M_発注支援基本設定.更新日付 = SOURCE.更新日付 "
'    xSql = xSql & "WHEN NOT MATCHED THEN  "
'    xSql = xSql & "    INSERT VALUES (  "
'    xSql = xSql & "        SOURCE.企業CD "
'    xSql = xSql & "        , SOURCE.店舗CD "
'    xSql = xSql & "        , SOURCE.基準日数 "
'    xSql = xSql & "        , SOURCE.基準売上金額 "
'    xSql = xSql & "        , SOURCE.安全値 "
'    xSql = xSql & "        , SOURCE.安全区分 "
'    xSql = xSql & "        , SOURCE.ﾕｰｻﾞID "
'    xSql = xSql & "        , SOURCE.更新日付 "
'    xSql = xSql & "    ); "
	
	'MERGE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_Sien(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateTable_Sien = True
	
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		'"更新が終了しました。"
		xMessage = MSG_INF003
	Case G_CON_RESULT_CODE_UPDATED_OTHER
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
    Case P_CON_RESULT_CODE_UPDATE_CHECK_NEED
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>
,"strResultMessage"  : "<% = xMessage %>"
,"intUpdatePhase"    : <% = apUpdatePhase %>
}
<%
End Sub
%>
