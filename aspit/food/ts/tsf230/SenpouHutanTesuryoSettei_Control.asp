<!-- SenpouHutanTesuryoSettei_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: SenpouHutanTesuryoSettei_Control.asp
'*	機能概要		: 会計連携ダウンロード：先方負担手数料設定のコントロール
'*	備考			: 
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************


Function afGetSenpouHutanTesuryoSetteiData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetSenpouHutanTesuryoSetteiData
'*	機能概要		: 会計連携変換区分データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	
	afGetSenpouHutanTesuryoSetteiData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [変換区分]"
	xStr = xStr & ",[変換区分名]"
	xStr = xStr & ",(SELECT COUNT(*) FROM [M_会計連携変換表]"
	xStr = xStr & " WHERE [M_会計連携変換表].[企業CD]=[M_会計連携変換区分表].[企業CD]"
	xStr = xStr & " AND [M_会計連携変換表].[変換区分]=[M_会計連携変換区分表].[変換区分]"
	xStr = xStr & ") AS 変換設定件数"
	xStr = xStr & " FROM [M_会計連携変換区分表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	Call asOutputDebugModeSqlLogTxt("afGetSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetSenpouHutanTesuryoSetteiData = True
	
End Function

Function afInsertSenpouHutanTesuryoSetteiData()
'************************************************************************
'*	関数名			: Function afInsertSenpouHutanTesuryoSetteiData
'*	機能概要		: 会計連携変換区分データの追加処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xSenpouHutanTesuryoSetteiKbn
Dim xSenpouHutanTesuryoSetteiKbnName
Dim xValue
Dim xRecCnt
Dim xIdx
	
	afInsertSenpouHutanTesuryoSetteiData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 0 To CLng(Request("hidAddCount")) - 1
		xSenpouHutanTesuryoSetteiKbn = CStr(Request("txtAddSenpouHutanTesuryoSetteiKbn_" & xIdx))
		xSenpouHutanTesuryoSetteiKbnName = CStr(Request("txtAddSenpouHutanTesuryoSetteiKbnName_" & xIdx))
		
		If xSenpouHutanTesuryoSetteiKbn <> "" And Not(IsNull(xSenpouHutanTesuryoSetteiKbn)) Then
			'存在チェック
			'SQL文
			xStr = "SELECT"
			xStr = xStr & " 'X'"
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM [M_会計連携変換区分表]"
			xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [変換区分] = '" & xSenpouHutanTesuryoSetteiKbn & "'"
			xStr = xStr & ")"
			Call asOutputDebugModeSqlLogTxt("afInsertSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
			
			Select Case cfGetSearchData(xStr, xValue, False)
			Case SQL_NG
				apstrMessage = MSG_ERR001
				apstrDetail = "afInsertSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
				Call asErrorLogTxt(apstrDetail)
				Exit Function
			Case SQL_DATA_NONE
				'SQL文
				xStr = "INSERT INTO [M_会計連携変換区分表]"
				xStr = xStr & "([企業CD]"
				xStr = xStr & ",[変換区分]"
				xStr = xStr & ",[変換区分名]"
				xStr = xStr & ",[ﾕｰｻﾞID]"
				xStr = xStr & ",[更新日付])"
				xStr = xStr & " VALUES "
				xStr = xStr & "(" & Session("WK_ComCd")
				xStr = xStr & ",'" & xSenpouHutanTesuryoSetteiKbn & "'"
				xStr = xStr & ",'" & xSenpouHutanTesuryoSetteiKbnName & "'"
				xStr = xStr & ",'" & SESSION("LogonID") & "'"
				xStr = xStr & ",'" & cfSetDateTime() & "')"
				Call asOutputDebugModeSqlLogTxt("afInsertSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
				
				'INSERT実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					Call csInsLog(1, xStr, 0, err.number, err.Description, False)
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				Else
					Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
				End If
			Case Else
				'変換区分「xSenpouHutanTesuryoSetteiKbn」は既に登録済みです
				apstrMessage = Replace(MSG_INF014, "{0}", xSenpouHutanTesuryoSetteiKbn)
				Call asOutputDebugModeLogMessage(apstrMessage)
				Exit Function
			End Select
		
		End If
	Next
	
	afInsertSenpouHutanTesuryoSetteiData = True
	
End Function

Function afUpdateSenpouHutanTesuryoSetteiData()
'************************************************************************
'*	関数名			: Function afUpdateSenpouHutanTesuryoSetteiData
'*	機能概要		: 会計連携変換区分データの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xSenpouHutanTesuryoSetteiKbn
Dim xSenpouHutanTesuryoSetteiKbnName
Dim xRecCnt
Dim xIdx

	
	afUpdateSenpouHutanTesuryoSetteiData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 0 To CLng(Request("hidSelectCount")) - 1
		xSenpouHutanTesuryoSetteiKbn = CStr(Request("hidSenpouHutanTesuryoSetteiKbn_" & xIdx))
		xSenpouHutanTesuryoSetteiKbnName = CStr(Request("txtSenpouHutanTesuryoSetteiKbnName_" & xIdx))
		
		If xSenpouHutanTesuryoSetteiKbn <> "" And Not(IsNull(xSenpouHutanTesuryoSetteiKbn)) Then
			'SQL文
			xStr = "DELETE FROM [M_会計連携変換区分表]"
			xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [変換区分] = '" & xSenpouHutanTesuryoSetteiKbn & "'"
			Call asOutputDebugModeSqlLogTxt("afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
			
			'DELETE実行
			objConn.execute xStr, xRecCnt
			
			If err<>0 Then
				'DBエラー発生時
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				apstrMessage = MSG_ERR001
				apstrDetail = "afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
				Call asErrorLogTxt(apstrDetail)
				Exit Function
			Else
				Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
			End If
			
			'SQL文
			xStr = "INSERT INTO [M_会計連携変換区分表]"
			xStr = xStr & "([企業CD]"
			xStr = xStr & ",[変換区分]"
			xStr = xStr & ",[変換区分名]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & " VALUES "
			xStr = xStr & "(" & Session("WK_ComCd")
			xStr = xStr & ",'" & xSenpouHutanTesuryoSetteiKbn & "'"
			xStr = xStr & ",'" & xSenpouHutanTesuryoSetteiKbnName & "'"
			xStr = xStr & ",'" & SESSION("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDateTime() & "')"
			Call asOutputDebugModeSqlLogTxt("afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
			
			'INSERT実行
			objConn.execute xStr, xRecCnt
			
			If err<>0 Then
				'DBエラー発生時
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				apstrMessage = MSG_ERR001
				apstrDetail = "afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
				Call asErrorLogTxt(apstrDetail)
				Exit Function
			Else
				Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
			End If
		End If
	Next
	
	afUpdateSenpouHutanTesuryoSetteiData = True
	
End Function

Function afDeleteSenpouHutanTesuryoSetteiData()
'************************************************************************
'*	関数名			: Function afDeleteSenpouHutanTesuryoSetteiData
'*	機能概要		: 会計連携変換区分データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteSenpouHutanTesuryoSetteiData = False
	
	If Request("chkDelete") = "" Then
		afDeleteSenpouHutanTesuryoSetteiData = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_会計連携変換区分表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] IN (" & Request("chkDelete") & ")"
	Call asOutputDebugModeSqlLogTxt("afDeleteSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	'SQL文
	xStr = "DELETE FROM [M_会計連携変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] IN (" & Request("chkDelete") & ")"
	Call asOutputDebugModeSqlLogTxt("afDeleteSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afDeleteSenpouHutanTesuryoSetteiData = True
	
End Function
%>
