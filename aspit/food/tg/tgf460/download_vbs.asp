<!-- download_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintPatternFlg				'ﾊﾟﾀｰﾝCD存在フラグ
	Dim apblnIsError				'エラー区分
Sub asInitialize_Download()
'************************************************************************
'*	関数名			: Sub asMainLogic_Download
'*	機能概要		: ダウンロード実行画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xDate
	Dim xExe
	Dim xWshShell
	Dim xParameterList
	apstrSessionId	= Session.SessionID
	apstrCreateDate	= Request("hidCreateDate")
	apblnIsError	= False
	'検索条件をワークテーブルに登録
	If Not(afInsertWorkPatternSearchData) Then
		apstrMessage = MSG_ERR001
		apblnIsError = True
		Exit Sub
	End If
	'検索条件の登録可否をチェック
	If Not(afExistsPatternInfo(apintPatternFlg)) Then
		apstrMessage = MSG_ERR001
		apblnIsError = True
		Exit Sub
	End If
	'○バッチ起動開始
	' 処理状況ワークを作成
	If Not(afInsertWTShoriJyokyo2()) Then
		apblnIsError = True
		Exit Sub
	End If
	

	
	' バッチ処理EXEを実行
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "BATCH\TGP470\TGP470.exe"
	xExe = xExe & " """ & "1" & """"
	xExe = xExe & " """ & Right("00000000000000000000" & apstrSessionId,20) & apstrCreateDate & cfGetServerName() & """"


	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		apblnIsError = True
		apstrMessage = MSG_ERR001
		Exit Sub
	End If
	
End Sub

Function afInsertWTShoriJyokyo2()
'************************************************************************
'*	関数名			: Function afInsertWTShoriJyokyo2
'*	機能概要		: 処理状況ワークを作成
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xRecCnt
	
	afInsertWTShoriJyokyo2 = False
	
	'SQL文
	xStr = "INSERT INTO [WT_処理状況2] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[処理率]"
	xStr = xStr & ",[ﾌｧｲﾙ名]"
	xStr = xStr & ",[保存先ﾊﾟｽ]"
	xStr = xStr & ")"
	xStr = xStr & " VALUES "
	xStr = xStr & "('" & apstrSessionId & "'"
	xStr = xStr & ",'" & apstrCreateDate & "'"
	xStr = xStr & ",0"
	xStr = xStr & ",NULL"
	xStr = xStr & ",NULL"
	xStr = xStr & ")"
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
	End If
	
	afInsertWTShoriJyokyo2 = True
	
End Function

Function afExistsPatternInfo(ByRef rPatternFlg)
'************************************************************************
'*	関数名			: Function afExistsPatternInfo
'*	機能概要		: パターン情報存在チェック
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************	
	Dim xParameterList
	Dim xPatternCd
	afExistsPatternInfo = False
	
	xPatternCd	= Cint(Request("selDownLoadPattern"))
	
	Set xParameterList = New ParameterList
	xStr = " SELECT"
	xStr = xStr & " COUNT(*)"
	xStr = xStr & " FROM [M_在庫DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE"
	xStr = xStr & "		[ﾊﾟﾀｰﾝCD] = ?"
	xStr = xStr & " AND	[企業CD] <> 0"
	xStr = xStr & " AND	[ﾕｰｻﾞID] = ?"
	Call xParameterList.AddNumeric(xPatternCd,5,0)		'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)	'ﾕｰｻﾞID
	
	Select Case cfGetSearchData_Param(xStr, xParameterList, rPatternFlg, "afExistsPatternInfo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rPatternFlg = 0
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afExistsPatternInfo = True	
End Function

%>