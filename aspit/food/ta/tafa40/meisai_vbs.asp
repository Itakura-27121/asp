<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'--------------------------------------------------
	'	変数宣言
	'--------------------------------------------------
	'-- ◆アップロード処理用
	Dim apStrSyoriTime		'-- 実行日時
	Dim apIntSyoriId		'-- L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間  [処理ID]
	Dim apstrFileNm			'-- アップロードファイル名
	Dim apstrTempPath		'-- アップロード用ファイル格納フォルダパス
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'	前画面からの引継値を取得
	'--------------------------------------------------

	'--------------------------------------------------
	'	セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'-- アップロード処理用
	Session("UploadFlg") = 2
	
End Sub


Sub asInitialize_Upload()
'************************************************************************
'*  関数名      : Sub asInitialize_Upload()
'*  機能概要    : アップロード処理（送信ボタン押下）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************

	'--------------------------------------------------
	'	前画面からの引継値を取得
	'--------------------------------------------------
	
	apStrSyoriTime = cfSetDatetime()
	
	'-- ファイルアップロード処理
	call asUploadSyori
	
	'-- L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間
	if Not(afInsWorkingTimeULLog()) Then
		apintDefault_ErrCd = 99
		Exit Sub
	end if
				
End Sub


Function afInsWorkingTimeULLog()
'************************************************************************
'*  関数名      : function afInsWorkingTimeULLog()
'*  機能概要    : アップロード処理（送信ボタン押下）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xUser

	afInsWorkingTimeULLog = False

	on error resume next
	
	'-- ◆ﾛｸﾞFの登録
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " INSERT INTO L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間 ("
	xSql = xSql & "  実行日時 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,ﾕｰｻﾞID "
	xSql = xSql & " ,処理ｽﾃｰﾀｽ "
	xSql = xSql & " ,送信ﾌｧｲﾙ名 "
	xSql = xSql & " ) VALUES ( "
	xSql = xSql & "?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?)"

	Call xParameterList.AddVarchar(apStrSyoriTime, 19)				'実行日時
	Call xParameterList.AddNumeric(CStr(Session("wk_ComCD")), 8, 0)	'企業CD
	if Session("ComType") = 1 then
		xUser = "ASPIT"
	else
		xUser = CStr(Session("LogonID"))
	end if
	Call xParameterList.AddVarchar(xUser, 8)				'ﾕｰｻﾞID
	Call xParameterList.AddNumeric(0, 3, 0)					'処理ｽﾃｰﾀｽ
	Call xParameterList.AddVarchar(CStr(apstrFileNm), 200)	'送信ファイル名
	
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsWorkingTimeULLog(meisai_vbs.asp):insert", SESSION("PROCID"), apblnConst_DebugMode)) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	Set xParameterList = Nothing
	
	'-- ◆上記登録データの『処理ID』を取得
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT @@IDENTITY FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間 "
	
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, Nothing,apIntSyoriId,"afInsWorkingTimeULLog(meisai_vbs.asp):select", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afInsWorkingTimeULLog(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing
		Exit function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	
	afInsWorkingTimeULLog = true
	
End Function


%>
