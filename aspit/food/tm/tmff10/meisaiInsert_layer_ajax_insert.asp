<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmff10/const.asp"-->
<!--#INCLUDE FILE="../tmff10/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmff10/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiInsert_layer_ajax_insert.asp
'*  機能概要    : 登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim apintOpenLayer '(0:新規、1:更新、2:複写)
	Dim apstrKaishiTime'開始時間
	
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
	apintSetteiTaniMethod			= apRequestDataMap.GetInt("intSetteiTaniMethod", 2)
	apintGyotaiSelector_Layer		= apRequestDataMap.GetInt("idGyotaiSelector_Layer", 0)
	apintTenpoSelector_Layer		= apRequestDataMap.GetInt("idTenpoSelector_Layer", 0)
	apstrPatternRyakuName			= apRequestDataMap.GetStr("idPatternRyakuName")
	apstrPatternName_Layer			= apRequestDataMap.GetStr("idPatternName")
	apstrShihutoTime_F				= apRequestDataMap.GetStr("strShihutoTime_F")
	apstrShihutoTime_T				= apRequestDataMap.GetStr("strShihutoTime_T")
	apstrShihutoRestTime1_F			= apRequestDataMap.GetStr("strShihutoRestTime1_F")
	apstrShihutoRestTime1_T			= apRequestDataMap.GetStr("strShihutoRestTime1_T")
	apstrShihutoRestTime2_F			= apRequestDataMap.GetStr("strShihutoRestTime2_F")
	apstrShihutoRestTime2_T			= apRequestDataMap.GetStr("strShihutoRestTime2_T")
	apstrShihutoRestTime3_F			= apRequestDataMap.GetStr("strShihutoRestTime3_F")
	apstrShihutoRestTime3_T			= apRequestDataMap.GetStr("strShihutoRestTime3_T")
	aplngHyojijun					= apRequestDataMap.GetLng("idHyojijun", 9999)
	apintHyojiSeigyo				= apRequestDataMap.GetInt("chkHyojiSeigyo", 0)
	apstrSourceId					= apRequestDataMap.GetStr("strSourceId")
	apintPatternCD					= apRequestDataMap.GetLng("hidPatternCD",0)
	apintOpenLayer					= apRequestDataMap.GetInt("intOpenLayer",0)
	apintFcMode                 	= apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
	apintResultCode 				= G_CON_RESULT_CODE_SUCCESSFUL

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_Insert()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apstrSourceId = "KaishiTimeCheck" Then
		Call asCreateJSON_KaishiTimeCheck()
	Else
		Call asCreateJSON_MeisaiUpdate()
	End If
	
Sub asMain_Insert()
'************************************************************************
'*  関数名      : Sub asMain_Insert()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	If apstrSourceId = "KaishiTimeCheck" Then
		'--------------------------------------------------------
		' シフトマスタ情報取得
		'--------------------------------------------------------
		If Not afGetKaishiTime() Then
			Exit Sub
		End If
	
	ElseIf apstrSourceId = "btnInsert" Then
		objConn.BeginTrans
		'--------------------------------------------------------
		' ﾊﾟﾀｰﾝCD最大数+1取得
		'--------------------------------------------------------
		If Not afGetMaxPatternCd() Then
			objConn.RollbackTrans
			Exit Sub
		End If
		
		
		'--------------------------------------------------------
		' 実テーブルへの登録
		'--------------------------------------------------------
		If Not afInsertTable() Then
			objConn.RollbackTrans
			Exit Sub
		End If
		objConn.CommitTrans
	Else
		'--------------------------------------------------------
		' 実テーブルへの更新
		'--------------------------------------------------------
		If Not afUpdateTable() Then
			Exit Sub
		End If
	End If
	
	
End Sub


Function afGetKaishiTime()
'************************************************************************
'*  関数名      : Function afGetKaishiTime
'*  機能概要    : シフト開始時間取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKaishiTime = False
	
	Set xParameterList = New ParameterList
	
	If apintSetteiTaniMethod = "0" Or apintSetteiTaniMethod = "1" Then
		xSql = xSql & ""
		xSql = xSql & " SELECT "
		xSql = xSql & "    開始時間 "
		xSql = xSql & " FROM  M_シフト基本 "
		xSql = xSql & " WHERE "
		xSql = xSql & "           企業CD = ? "
		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
		
	Else
		xSql = xSql & ""
		xSql = xSql & " SELECT "
		xSql = xSql & "    開始時間 "
		xSql = xSql & " FROM  VM_店舗別勤怠設定 "
		If apintWkComType <> CON_TENPO Then
			xSql = xSql & " INNER JOIN("
			xSql = xSql &  cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintTenpoSelector_Layer, xParameterList)
			xSql = xSql & " ) WK_選択店舗 "
			xSql = xSql & "     ON VM_店舗別勤怠設定.企業CD = WK_選択店舗.企業CD "
			xSql = xSql & "    AND VM_店舗別勤怠設定.店舗CD = WK_選択店舗.店舗CD "
		End If
		xSql = xSql & " WHERE "
		xSql = xSql & "        VM_店舗別勤怠設定.企業CD = ? "
		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
		If apintWkComType = CON_TENPO Then
			xSql = xSql & "   AND    VM_店舗別勤怠設定.店舗CD = ? "
			Call xParameterList.AddNumeric(aplngLogonTempoCd, 8, 0)	'ﾛｸﾞｲﾝ店舗CD,Numeric(4, 0)
		End If
	End If
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrRecordTbl, "afGetKaishiTime(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		apstrKaishiTime = ""
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		apstrKaishiTime = ""
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
		apstrKaishiTime = Left(aparrRecordTbl(0,0),2)
	End Select
	Set xParameterList = Nothing
	
	afGetKaishiTime = True
	
End Function

Function afGetMaxPatternCd()
'************************************************************************
'*  関数名      : Function afGetMaxPatternCd
'*  機能概要    : ﾊﾟﾀｰﾝCD最大数+1取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetMaxPatternCd = False
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     ISNULL(MAX(ﾊﾟﾀｰﾝCD),0) + 1 "
	xSql = xSql & " FROM  M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE "
	xSql = xSql & "           M_ｼﾌﾄﾊﾟﾀｰﾝ.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrRecordTbl, "afGetMaxPatternCd(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Erase aparrRecordTbl
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		If Clng(aparrRecordTbl(0,0)) > 99999 Then
			apintResultCode = P_CON_ERR_ORVERFLOW
			Set xParameterList = Nothing
			Exit Function
		End If
	End Select
	Set xParameterList = Nothing
	
	afGetMaxPatternCd = True
	
End Function




Function afUpdateTable()
'************************************************************************
'*  関数名      : Function afUpdateTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	If apintSetteiTaniMethod = 0 Then
	'企業共通
		apintGyotaiSelector_Layer = 0
		apintTenpoSelector_Layer = 0
	ElseIf apintSetteiTaniMethod = 1 Then
	'業態共通
		apintTenpoSelector_Layer = 0
	Else
	'店舗個別
		apintGyotaiSelector_Layer = 0
	End If
	
	afUpdateTable = False
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	xSql = xSql & " UPDATE M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & " SET "
	xSql = xSql & "     ﾊﾟﾀｰﾝ名称 = ? "
	xSql = xSql & "   , ﾊﾟﾀｰﾝ略称 = ? "
	xSql = xSql & "   , 開始時刻 = ? "
	xSql = xSql & "   , 終了時刻 = ? "
	xSql = xSql & "   , 休憩開始時刻1 = ? "
	xSql = xSql & "   , 休憩終了時刻1 = ? "
	xSql = xSql & "   , 休憩開始時刻2 = ? "
	xSql = xSql & "   , 休憩終了時刻2 = ? "
	xSql = xSql & "   , 休憩開始時刻3 = ? "
	xSql = xSql & "   , 休憩終了時刻3 = ? "
	xSql = xSql & "   , 表示順 = ? "
	xSql = xSql & "   , 表示制御区分 = ? "
	xSql = xSql & "   , ﾕｰｻﾞID = ? "
	xSql = xSql & "   , 更新日付 = ? "
	Call xParameterList.AddVarchar(apstrPatternName_Layer, 30)		'ﾊﾟﾀｰﾝ名称,varchar(30)
	Call xParameterList.AddVarchar(apstrPatternRyakuName, 2)		'ﾊﾟﾀｰﾝ略称,varchar(20)
	Call xParameterList.AddVarchar(apstrShihutoTime_F, 5)			'開始時刻,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoTime_T, 5)			'終了時刻,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime1_F, 5)		'休憩開始時刻1,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime1_T, 5)		'休憩終了時刻1,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime2_F, 5)		'休憩開始時刻2,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime2_T, 5)		'休憩終了時刻2,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime3_F, 5)		'休憩開始時刻3,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime3_T, 5)		'休憩終了時刻3,varchar(5)
	Call xParameterList.AddNumeric(aplngHyojijun, 4, 0)				'表示順,Numeric(4, 0)
	Call xParameterList.AddNumeric(apintHyojiSeigyo, 1, 0)			'表示制御区分,Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 20)			'ﾕｰｻﾞID,varchar(20)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)				'更新日付,varchar(19)
	xSql = xSql & " WHERE "
	xSql = xSql & "       企業CD = ? "
	xSql = xSql & "   AND ﾊﾟﾀｰﾝCD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD,Numeric(8, 0)
	Call xParameterList.AddNumeric(apintPatternCD, 5, 0)		'ﾊﾟﾀｰﾝCD,Numeric(5, 0)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'L_ログ登録
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)

	Set xParameterList = Nothing
		
	afUpdateTable = True
	
End Function



Function afInsertTable()
'************************************************************************
'*  関数名      : Function afInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	If apintSetteiTaniMethod = 0 Then
	'企業共通
		apintGyotaiSelector_Layer = 0
		apintTenpoSelector_Layer = 0
	ElseIf apintSetteiTaniMethod = 1 Then
	'業態共通
		apintTenpoSelector_Layer = 0
	Else
	'店舗個別
		If apintWkComType <> CON_TENPO Then
			apintTenpoSelector_Layer = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintTenpoSelector_Layer, apblnConst_DebugMode)
		End If
		apintGyotaiSelector_Layer = 0
	End If
	
	afInsertTable = False
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	xSql = xSql & " INSERT INTO M_ｼﾌﾄﾊﾟﾀｰﾝ "
	xSql = xSql & "    (企業CD "
	xSql = xSql & "   , ﾊﾟﾀｰﾝCD "
	xSql = xSql & "   , ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "   , ﾊﾟﾀｰﾝ略称 "
	xSql = xSql & "   , 業態CD "
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & "   , 開始時刻 "
	xSql = xSql & "   , 終了時刻 "
	xSql = xSql & "   , 休憩開始時刻1 "
	xSql = xSql & "   , 休憩終了時刻1 "
	xSql = xSql & "   , 休憩開始時刻2 "
	xSql = xSql & "   , 休憩終了時刻2 "
	xSql = xSql & "   , 休憩開始時刻3 "
	xSql = xSql & "   , 休憩終了時刻3 "
	xSql = xSql & "   , 表示順 "
	xSql = xSql & "   , 表示制御区分  "
	xSql = xSql & "   , ﾕｰｻﾞID "
	xSql = xSql & "   , 更新日付 ) "
	
	xSql = xSql & " VALUES( "
	xSql = xSql & "     ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "   , ? "
	xSql = xSql & "     )"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)		'企業CD,Numeric(8, 0)
	Call xParameterList.AddNumeric(aparrRecordTbl(0,0), 5, 0)		'ﾊﾟﾀｰﾝCD,Numeric(5, 0)
	Call xParameterList.AddVarchar(apstrPatternName_Layer, 30)		'ﾊﾟﾀｰﾝ名称,varchar(30)
	Call xParameterList.AddVarchar(apstrPatternRyakuName, 2)		'ﾊﾟﾀｰﾝ略称,varchar(20)
	Call xParameterList.AddNumeric(apintGyotaiSelector_Layer, 4, 0)	'業態CD,Numeric(4, 0)
	Call xParameterList.AddNumeric(apintTenpoSelector_Layer, 4, 0)	'店舗CD,Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrShihutoTime_F, 5)			'開始時刻,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoTime_T, 5)			'終了時刻,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime1_F, 5)		'休憩開始時刻1,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime1_T, 5)		'休憩終了時刻1,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime2_F, 5)		'休憩開始時刻2,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime2_T, 5)		'休憩終了時刻2,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime3_F, 5)		'休憩開始時刻3,varchar(5)
	Call xParameterList.AddVarchar(apstrShihutoRestTime3_T, 5)		'休憩終了時刻3,varchar(5)
	Call xParameterList.AddNumeric(aplngHyojijun, 4, 0)				'表示順,Numeric(4, 0)
	Call xParameterList.AddNumeric(apintHyojiSeigyo, 1, 0)			'表示制御区分,Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 20)			'ﾕｰｻﾞID,varchar(20)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)				'更新日付,varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'L_ログ登録
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	
	Set xParameterList = Nothing
		
	afInsertTable = True
	
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		If apstrSourceId = "btnInsert" Then
			'"登録が終了しました。"
			xMessage = MSG_INF001
		Else
			'"更新が終了しました。"
			xMessage = MSG_INF003
		End If
	Case P_CON_ERR_ORVERFLOW
		'"シフトパターンの登録可能件数99999件を超えたため、登録できません。
		xMessage = MSG_ERR_ORVERFLOW
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strResultMessage"  : "<% = xMessage %>",
"blnInsertFinished" : <% = cfIIf(apintResultCode = G_CON_RESULT_CODE_DUPLICATE, "false", "true") %>,
"intOpenLayer"      : <% = apintOpenLayer%>
}
<%
End Sub


Sub asCreateJSON_KaishiTimeCheck()
'************************************************************************
'*  関数名      : Sub asCreateJSON_KaishiTimeCheck()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_NO_DATA
		'"シフト基本マスタが存在しません。"
		xMessage = MSG_ERRM_SHIHUTO
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strResultMessage"  : "<% = xMessage %>",
"blnInsertFinished" : <% = cfIIf(apintResultCode = G_CON_RESULT_CODE_DUPLICATE, "false", "true") %>, 
"strKaishiTime"     : "<% = apstrKaishiTime%>"
}
<%
End Sub
%>
