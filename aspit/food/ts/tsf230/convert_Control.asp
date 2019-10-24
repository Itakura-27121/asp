<!-- convert_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_Control.asp
'*	機能概要		: 会計連携ダウンロード：会計連携変換表設定のコントロール
'*	備考			: 
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************


Function afGetConvertData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetConvertData
'*	機能概要		: 会計連携変換区分データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	
	afGetConvertData = False
	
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
	Call asOutputDebugModeSqlLogTxt("afGetConvertData(convert_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetConvertData(convert_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetConvertData = True
	
End Function

Function afInsertConvertData()
'************************************************************************
'*	関数名			: Function afInsertConvertData
'*	機能概要		: 会計連携変換区分データの追加処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xConvertKbn
Dim xConvertKbnName
Dim xValue
Dim xRecCnt
Dim xIdx
	
	afInsertConvertData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 0 To CLng(Request("hidAddCount")) - 1
		xConvertKbn = CStr(Request("txtAddConvertKbn_" & xIdx))
		xConvertKbnName = CStr(Request("txtAddConvertKbnName_" & xIdx))
		
		If xConvertKbn <> "" And Not(IsNull(xConvertKbn)) Then
			'存在チェック
			'SQL文
			xStr = "SELECT"
			xStr = xStr & " 'X'"
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM [M_会計連携変換区分表]"
			xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [変換区分] = '" & xConvertKbn & "'"
			xStr = xStr & ")"
			Call asOutputDebugModeSqlLogTxt("afInsertConvertData(convert_Control.asp)", xStr)
			
			Select Case cfGetSearchData(xStr, xValue, False)
			Case SQL_NG
				apstrMessage = MSG_ERR001
				apstrDetail = "afInsertConvertData(convert_Control.asp):" & err.Description & "【SQL】" & xStr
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
				xStr = xStr & ",'" & xConvertKbn & "'"
				xStr = xStr & ",'" & xConvertKbnName & "'"
				xStr = xStr & ",'" & SESSION("LogonID") & "'"
				xStr = xStr & ",'" & cfSetDateTime() & "')"
				Call asOutputDebugModeSqlLogTxt("afInsertConvertData(convert_Control.asp)", xStr)
				
				'INSERT実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					Call csInsLog(1, xStr, 0, err.number, err.Description, False)
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateConvertData(convert_Control.asp):" & err.Description & "【SQL】" & xStr
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				Else
					Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
				End If
			Case Else
				'変換区分「xConvertKbn」は既に登録済みです
				apstrMessage = Replace(MSG_INF014, "{0}", xConvertKbn)
				Call asOutputDebugModeLogMessage(apstrMessage)
				Exit Function
			End Select
		
		End If
	Next
	
	afInsertConvertData = True
	
End Function

Function afUpdateConvertData()
'************************************************************************
'*	関数名			: Function afUpdateConvertData
'*	機能概要		: 会計連携変換区分データの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xConvertKbn
Dim xConvertKbnName
Dim xRecCnt
Dim xIdx

	
	afUpdateConvertData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 0 To CLng(Request("hidSelectCount")) - 1
		xConvertKbn = CStr(Request("hidConvertKbn_" & xIdx))
		xConvertKbnName = CStr(Request("txtConvertKbnName_" & xIdx))
		
		If xConvertKbn <> "" And Not(IsNull(xConvertKbn)) Then
			'SQL文
			xStr = "DELETE FROM [M_会計連携変換区分表]"
			xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [変換区分] = '" & xConvertKbn & "'"
			Call asOutputDebugModeSqlLogTxt("afUpdateConvertData(convert_Control.asp)", xStr)
			
			'DELETE実行
			objConn.execute xStr, xRecCnt
			
			If err<>0 Then
				'DBエラー発生時
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				apstrMessage = MSG_ERR001
				apstrDetail = "afUpdateConvertData(convert_Control.asp):" & err.Description & "【SQL】" & xStr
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
			xStr = xStr & ",'" & xConvertKbn & "'"
			xStr = xStr & ",'" & xConvertKbnName & "'"
			xStr = xStr & ",'" & SESSION("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDateTime() & "')"
			Call asOutputDebugModeSqlLogTxt("afUpdateConvertData(convert_Control.asp)", xStr)
			
			'INSERT実行
			objConn.execute xStr, xRecCnt
			
			If err<>0 Then
				'DBエラー発生時
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				apstrMessage = MSG_ERR001
				apstrDetail = "afUpdateConvertData(convert_Control.asp):" & err.Description & "【SQL】" & xStr
				Call asErrorLogTxt(apstrDetail)
				Exit Function
			Else
				Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
			End If
		End If
	Next
	
	afUpdateConvertData = True
	
End Function

Function afDeleteConvertData()
'************************************************************************
'*	関数名			: Function afDeleteConvertData
'*	機能概要		: 会計連携変換区分データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteConvertData = False
	
	If Request("chkDelete") = "" Then
		afDeleteConvertData = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_会計連携変換区分表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] IN (" & Request("chkDelete") & ")"
	Call asOutputDebugModeSqlLogTxt("afDeleteConvertData(convert_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteConvertData(convert_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	'SQL文
	xStr = "DELETE FROM [M_会計連携変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] IN (" & Request("chkDelete") & ")"
	Call asOutputDebugModeSqlLogTxt("afDeleteConvertData(convert_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteConvertData(convert_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afDeleteConvertData = True
	
End Function
%>
