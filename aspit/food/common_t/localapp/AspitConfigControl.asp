<!-- AspitConfigControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: AspitConfigControl.asp
'*	機能概要		: ローカルアプリケーション通信用：AspitConfigからの要求を処理
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'*                  : Rev 17.9.13   コードレビューで見つかったバグの修正 by 吉村
'************************************************************************

Sub cfAspitConfigControl()
'************************************************************************
'*	関数名			: Sub cfAspitConfigControl
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim objBASP
Dim xPostKigyoCode			'企業CD
Dim xPostTenpoCode			'店舗CD
Dim xPostAuthenticationId	'識別ID
Dim xPostUserId				'ユーザID
Dim xPostPassword			'パスワード

Dim xAuthenticationId
Dim xLastUpdateDate
Dim xDataTbl()
Dim xDataCnt

Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	
	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'自動ログイン
		
		'POSTされた値を取得
		Set objBASP = Server.CreateObject("BASP21")
		xPostKigyoCode        = CLng(Trim(Cstr(Request("KigyoCode"))))
		xPostTenpoCode        = CLng(Trim(Cstr(Request("TenpoCode"))))
		xPostAuthenticationId = objBASP.Base64(Trim(Cstr(Request("AuthenticationId"))), 5)
		Set objBASP = Nothing

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfAspitConfigControl(AspitConfigControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'認証IDの取得
		If Not(cfGetAuthenticationId(xPostKigyoCode, xPostTenpoCode, xAuthenticationId)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfGetAuthenticationId(AspitConfigControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		Select Case CStr(xAuthenticationId)
		Case ""
			Call csCreateResultXml(2, "ログインしていません")
		Case xPostAuthenticationId
			'ログイン成功・最終更新日の取得
			If Not(cfGetLastUpdateDate(xPostKigyoCode, xPostTenpoCode, xLastUpdateDate)) Then
				xErrorMessage = Server.HTMLEncode(MSG_ERR001)
				xErrorDetail = "cfGetLastUpdateDate(AspitConfigControl.asp):" & err.Description & "【SQL】" & xStr
				Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
				Call cfCloseDatabase
				Call csCreateResultXml(99, xErrorMessage)
				Exit Sub
			End If
			Call csCreateResultXml(0, xLastUpdateDate)
		Case Else
			Call csCreateResultXml(1, "識別IDが不正です")
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Case 1
		'ユーザログオン
		
		'POSTされた値を取得
		xPostKigyoCode = CLng(Trim(Cstr(Request("KigyoCode"))))
		xPostUserId    = Trim(Cstr(Request("UserId")))
		xPostPassword  = Trim(Cstr(Request("Password")))
		
		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfAspitConfigControl(AspitConfigControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'ユーザ認証（企業・店舗情報取得）
		If Not(cfSelectUserTbl(xPostKigyoCode, xPostUserId, xPostPassword, xDataTbl, xDataCnt)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectUserTbl(AspitConfigControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		If xDataCnt = 0 Then
			'ログイン失敗
			Call csCreateResultXml(1, "企業コード・会員様コード・パスワードのいずれかが間違っている為、ログオンに失敗しました。")
			Exit Sub
		End If
		
		If IsNull(xDataTbl(2, 0)) Then
			'識別ID生成・登録
			xAuthenticationId = cfCreateAuthenticationId(xDataTbl(0, 0), xDataTbl(1, 0), xDataTbl(3, 0), xDataTbl(4, 0))
			If Not(cfInsertAuthenticationId(xDataTbl(0, 0), xDataTbl(1, 0), xAuthenticationId, xPostUserId)) Then
				xErrorMessage = Server.HTMLEncode(MSG_ERR001)
				xErrorDetail = "cfInsertAuthenticationId(AspitConfigControl.asp):" & err.Description & "【SQL】" & xStr
				Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
				Call cfCloseDatabase
				Call csCreateResultXml(99, xErrorMessage)
				Exit Sub
			End If
		Else
			xAuthenticationId = xDataTbl(2, 0)
		End If
		
		'XML作成
		Call csCreateAspitConfigXml(0, "ログイン成功", xPostKigyoCode, xDataTbl(1, 0), xAuthenticationId, xPostUserId)
		
		'DB接続解除
		Call cfCloseDatabase

	End Select
	
End Sub

Function cfGetAuthenticationId(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Sub cfGetAuthenticationId
'*	機能概要		: MNT_ﾛｰｶﾙ認証.認証IDの取得
'*	引数			: ByVal vKigyoCd:企業CD(IN)
'*					: ByVal vTenpoCd:店舗CD(IN)
'*					: ByRef rValue:認証ID(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
	
	cfGetAuthenticationId = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [認証ID]"
	xStr = xStr & " FROM [MNT_ﾛｰｶﾙ認証]"
	xStr = xStr & " WHERE [企業CD]=" & vKigyoCd
	xStr = xStr & " AND [店舗CD]=" & vTenpoCd
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	cfGetAuthenticationId = True
	
End Function

Function cfGetLastUpdateDate(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Sub cfGetLastUpdateDate
'*	機能概要		: 最終更新日の取得
'*	引数			: ByVal vKigyoCd:企業CD(IN)
'*					: ByVal vTenpoCd:店舗CD(IN)
'*					: ByRef rValue:最終更新日(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*                  : Rev 17.9.13   コードレビューで見つかったバグの修正 by 吉村
'************************************************************************
Dim xBefore7
Dim xAfter7
Dim xstrBefore7
Dim xstrAfter7
	
	xBefore7 = DateAdd("d", -7, Now)
	xAfter7 = DateAdd("d", -7, Now)
	xstrBefore7 = cfFormatDate(Datepart("yyyy",xBefore7), Datepart("m",xBefore7), Datepart("d",xBefore7))
	xstrAfter7 = cfFormatDate(Datepart("yyyy",xAfter7), Datepart("m",xAfter7), Datepart("d",xAfter7))
	
	cfGetLastUpdateDate = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " MAX(更新日付) AS 最終更新日時"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & " SELECT 更新日付 FROM M_企業 WHERE 企業CD=" & vKigyoCd
	xStr = xStr & " UNION ALL"
	xStr = xStr & " SELECT 更新日付 FROM M_店舗 WHERE 企業CD=" & vKigyoCd & " AND 店舗CD=" & vTenpoCd
	xStr = xStr & " UNION ALL"
	xStr = xStr & " SELECT 更新日付 AS 更新日付 FROM M_社員"
	xStr = xStr & " WHERE 企業CD=" & vKigyoCd
	xStr = xStr & " AND (入社年月日 <= '" & xstrAfter7 & "')"
	xStr = xStr & " AND (退社年月日 >= '" & xstrBefore7 & "' OR 退社年月日 = '')"
	xStr = xStr & " AND ((新店舗開始日 > '" & xstrBefore7 & "' AND 店舗CD=" & vTenpoCd & ")"
	xStr = xStr & "  OR (新店舗開始日 <= '" & xstrAfter7 & "' AND 新店舗CD=" & vTenpoCd & ")"
	xStr = xStr & "  OR 応援区分 = 1"
	xStr = xStr & " )"
	xStr = xStr & " UNION ALL"
	xStr = xStr & " SELECT 更新日付 FROM M_勤怠基本 WHERE 企業CD=" & vKigyoCd
	xStr = xStr & " ) AS TMP"
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	cfGetLastUpdateDate = True
	
End Function

Function cfSelectUserTbl(ByVal vKigyoCd, ByVal vUserId, ByVal vPassword, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function cfSelectUserTbl
'*	機能概要		: ユーザ認証（企業・店舗情報取得）
'*	引数			: ByVal vKigyoCd:企業CD(IN)
'*					: ByVal vUserId:ユーザID(IN)
'*					: ByVal vPassword:パスワード(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
	
	cfSelectUserTbl = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_ユーザ].[企業CD]"
	xStr = xStr & ",[M_ユーザ].[店舗CD]"
	xStr = xStr & ",[MNT_ﾛｰｶﾙ認証].[認証ID]"
	xStr = xStr & ",[M_企業].[企業名称]"
	xStr = xStr & ",[M_店舗].[店舗名称]"
	xStr = xStr & "  FROM [M_ユーザ]"
	xStr = xStr & "  LEFT JOIN [MNT_ﾛｰｶﾙ認証]"
	xStr = xStr & "    ON [MNT_ﾛｰｶﾙ認証].[企業CD] = [M_ユーザ].[企業CD]"
	xStr = xStr & "   AND [MNT_ﾛｰｶﾙ認証].[店舗CD] = [M_ユーザ].[店舗CD]"
	xStr = xStr & "  LEFT JOIN [M_企業]"
	xStr = xStr & "    ON [M_企業].[企業CD] = [M_ユーザ].[企業CD]"
	xStr = xStr & "  LEFT JOIN [M_店舗]"
	xStr = xStr & "    ON [M_店舗].[企業CD] = [M_ユーザ].[企業CD]"
	xStr = xStr & "   AND [M_店舗].[店舗CD] = [M_ユーザ].[店舗CD]"
	xStr = xStr & " WHERE [M_ユーザ].[企業CD] = " & vKigyoCd
	xStr = xStr & "   AND [M_ユーザ].[ﾕｰｻﾞID] = '" & vUserId & "'"
	xStr = xStr & "   AND [M_ユーザ].[ﾊﾟｽﾜｰﾄﾞ] = '" & vPassword & "'"
	xStr = xStr & "   AND [M_ユーザ].[利用者区分] <> 1 "
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	cfSelectUserTbl = True
	
End Function

Function cfCreateAuthenticationId(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vKigyoNm, ByVal vTenpoNm)
'************************************************************************
'*	関数名			: Function cfCreateAuthenticationId
'*	機能概要		: 認証IDの生成
'*	引数			: ByVal vKigyoCd:企業CD(IN)
'*					: ByVal vTenpoCd:店舗CD(IN)
'*					: ByVal vKigyoNm:企業名称(IN)
'*					: ByVal vTenpoNm:店舗名称(IN)
'*	戻り値			: 認証ID
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
Dim objBASP
Dim xTmp
Dim xTmpTime
	
	xTmpTime = Replace(Replace(Replace(cfSetDateTime(), "/", ""), " ", ""), ":", "")
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'(現在時刻+企業CD)、(現在時刻+店舗名称)、(現在時刻+店舗CD)、(現在時刻+企業名称)のMD5ハッシュを結合
	xTmp = ""
	xTmp = xTmp & objBASP.MD5(xTmpTime & vKigyoCd)	'32文字
	xTmp = xTmp & objBASP.MD5(xTmpTime & vTenpoNm)	'64文字
	xTmp = xTmp & objBASP.MD5(xTmpTime & vTenpoCd)	'96文字
	xTmp = xTmp & objBASP.MD5(xTmpTime & vKigyoNm)	'128文字
	
	Set objBASP = Nothing
	
	cfCreateAuthenticationId = xTmp
	
End Function

Function cfInsertAuthenticationId(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vAuthenticationId, ByVal vUserId)
'************************************************************************
'*	関数名			: Sub cfInsertAuthenticationId
'*	機能概要		: MNT_ﾛｰｶﾙ認証.認証IDの登録
'*	引数			: ByVal vKigyoCd:企業CD(IN)
'*					: ByVal vTenpoCd:店舗CD(IN)
'*					: ByVal vAuthenticationId:認証ID(IN)
'*					: ByVal vUserId:ユーザID(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	cfInsertAuthenticationId = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [MNT_ﾛｰｶﾙ認証]"
	xStr = xStr & " WHERE [企業CD]=" & vKigyoCd
	xStr = xStr & " AND [店舗CD]=" & vTenpoCd
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		Exit Function
	End If
	
	'SQL文
	xStr = "INSERT INTO [MNT_ﾛｰｶﾙ認証]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[認証ID]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & "VALUES"
	xStr = xStr & "(" & vKigyoCd					'<企業CD, numeric(8,0),>
	xStr = xStr & "," & vTenpoCd					'<店舗CD, numeric(4,0),>
	xStr = xStr & ",'" & vAuthenticationId & "'"	'<認証ID, varchar(128),>
	xStr = xStr & ",'" & vUserId & "'"				'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDateTime() & "')"		'<更新日付, varchar(19),>
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	cfInsertAuthenticationId = True
	
End Function

Sub csCreateAspitConfigXml(ByVal vResultCd, ByVal vDetail, ByVal vKigyoCd, ByVal vTenpoCd, ByVal vAuthenticationId, ByVal vUserId)
'************************************************************************
'*	関数名			: Sub csCreateAspitConfigXml
'*	機能概要		: 返却XML作成処理
'*	引数			: ByVal vResultCd:結果コード(IN)
'*					: ByVal vDetail:結果詳細(IN)
'*					: ByVal vKigyoCd:企業CD(IN)
'*					: ByVal vTenpoCd:店舗CD(IN)
'*					: ByVal vAuthenticationId:認証ID(IN)
'*					: ByVal vUserId:ユーザID(IN)
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<AspitConfig>")
		'企業CD
		Response.Write("<KigyoCode>" & Cstr(vKigyoCd) & "</KigyoCode>")
		'店舗CD
		Response.Write("<TenpoCode>" & Cstr(vTenpoCd) & "</TenpoCode>")
		'認証ID
		Response.Write("<AuthenticationId>")
		If vAuthenticationId <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText vAuthenticationId
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</AuthenticationId>")
		'ユーザID
		Response.Write("<UserID>")
		If Cstr(vUserId) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText Cstr(vUserId)
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</UserID>")
		Response.Write("<LastGetDate></LastGetDate>")
		Response.Write("</AspitConfig>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
