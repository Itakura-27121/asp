<!-- SaveMJomonControl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: SaveMJomonControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：SaveMJomonからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'*  更新履歴　　: Rev 12.11.29 静紋パスワードを店舗ごとにサーバーに保持 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub afSaveMJomonControl()
'************************************************************************
'*  関数名　　　: Sub afSaveMJomonControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode		'企業CD
Dim xPostJugyouinCode	'従業員CD
Dim xPostKeyCode		'KeyCode
Dim xPostJomonCode		'静紋CD
Dim xPostUserID			'ユーザID
Dim xPostInsertFlag		'登録フラグ

Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	

	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'データ要求処理
		
		'POSTされた値を取得
		xPostKigyoCode    = CLng(Trim(Cstr(Request("KigyoCode"))))
		xPostJugyouinCode = CLng(Trim(CStr(Request("JugyouinCode"))))
		xPostKeyCode      = CLng(Trim(CStr(Request("KeyCode"))))
		xPostJomonCode    = CStr(Trim(CStr(Request("JomonCode"))))
		xPostUserID       = CStr(Trim(CStr(Request("UserID"))))
		xPostInsertFlag   = CBool(Trim(CStr(Request("InsertFlag"))))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "afSaveMJomonControl(SaveMJomonControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'静紋データの登録処理
		If Not(afInsertJomonData(xPostKigyoCode, xPostJugyouinCode, xPostKeyCode, xPostJomonCode, xPostUserID, xPostInsertFlag)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "afSaveMJomonControl(SaveMJomonControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'XMLの書き出し
		Call asCreateSaveMJomonXml()
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function afInsertJomonData(ByVal vKigyoCode, ByVal vJugyouinCode, ByVal vKeyCode, ByVal vJomonCode, ByVal vUserID, ByVal vInsertFlag)
'************************************************************************
'*  関数名　　: Function afInsertJomonData()
'*  機能概要　: 静紋データの登録処理
'*  引数　　　: vKigyoCode    : 企業CD
'*  　　　　　: vJugyouinCode : 従業員CD
'*  　　　　　: vKeyCode      : KeyCD
'*  　　　　　: vJomonCode    : 静紋CD
'*  　　　　　: vUserID       : ユーザID
'*  　　　　　: vInsertFlag   : 登録フラグ[True:登録・更新処理 / False:削除処理]
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
Dim xServerTime
Dim xTenpoCode

On Error Resume Next

	afInsertJomonData = False

	'サーバー日時を取得
	If Not csGetServerDate(xServerTime) Then
		Exit Function
	End If

	'静紋ﾊﾟｽﾜｰﾄﾞ用
	If CStr(vJugyouinCode) = "0" Then
		'従業員CD=0の場合、店舗CDを取得
		xStr = ""
		xStr = xStr & "SELECT [M_ユーザ].[店舗CD]"
		xStr = xStr & "  FROM [M_ユーザ]"
		xStr = xStr & " WHERE [M_ユーザ].[企業CD] = " & vKigyoCode
		xStr = xStr & "   AND [M_ユーザ].[ﾕｰｻﾞID] = '" & vUserID & "'"
		xStr = xStr & "   AND [M_ユーザ].[利用者区分] <> 1 "
		Select Case cfGetSearchData(xStr, xTenpoCode, False)
			Case SQL_NG, SQL_DATA_NONE
				Exit Function
			Case Else
				'SQL_SUCCESS
		End Select
	End If


	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	'①-1.削除処理
	xStr = ""
	xStr = xStr & " DELETE FROM M_静紋 "
	xStr = xStr & "  WHERE 企業CD = " & vKigyoCode
	xStr = xStr & "    AND 社員CD = " & vJugyouinCode
	xStr = xStr & "    AND KeyCD = " & vKeyCode
	objConn.execute xStr
	If err <> 0 Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Exit Function
	End If
	
	If CStr(vJugyouinCode) = "0" Then
		'①-1-1.自店舗のﾊﾟｽﾜｰﾄﾞを削除
		xStr = ""
		xStr = xStr & " DELETE FROM M_静紋ﾊﾟｽﾜｰﾄﾞ "
		xStr = xStr & "  WHERE 企業CD = " & vKigyoCode
		xStr = xStr & "    AND 店舗CD = " & xTenpoCode
		objConn.execute xStr
		If err <> 0 Then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			Exit Function
		End If
	End If

	If vInsertFlag = True Then
		If CStr(vJugyouinCode) = "0" Then
			'①-2.自店舗のﾊﾟｽﾜｰﾄﾞを登録
			xStr = ""
			xStr = xStr & " INSERT INTO M_静紋ﾊﾟｽﾜｰﾄﾞ ( "
			xStr = xStr & "   企業CD "
			xStr = xStr & " , 店舗CD "
			xStr = xStr & " , ﾊﾟｽﾜｰﾄﾞ "
			xStr = xStr & " , ﾕｰｻﾞID "
			xStr = xStr & " , 更新日付 "
			xStr = xStr & " ) VALUES ( "
			xStr = xStr &          vKigyoCode
			xStr = xStr & " , "  & xTenpoCode
			xStr = xStr & " , '" & vJomonCode & "'"
			xStr = xStr & " , '" & vUserID & "'"
			xStr = xStr & " , '" & xServerTime & "'"
			xStr = xStr & " ) "
			objConn.execute xStr
			If err <> 0 Then
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				Exit Function
			End If

		Else
			'①-2.登録処理
			xStr = ""
			xStr = xStr & " INSERT INTO M_静紋 ( "
			xStr = xStr & "   企業CD "
			xStr = xStr & " , 社員CD "
			xStr = xStr & " , KeyCD "
			xStr = xStr & " , 静紋CD "
			xStr = xStr & " , 更新日付 "
			xStr = xStr & " ) VALUES ( "
			xStr = xStr &          vKigyoCode
			xStr = xStr & " , "  & vJugyouinCode
			xStr = xStr & " , "  & vKeyCode
			xStr = xStr & " , '" & vJomonCode & "'"
			xStr = xStr & " , '" & xServerTime & "'"
			xStr = xStr & " ) "
			objConn.execute xStr
			If err <> 0 Then
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				Exit Function
			End If

			'①-3.更新日付は従業員単位で更新
			xStr = ""
			xStr = xStr & " UPDATE M_静紋 "
			xStr = xStr & "    SET 更新日付 = '" & xServerTime & "'"
			xStr = xStr & "  WHERE 企業CD = " & vKigyoCode
			xStr = xStr & "    AND 社員CD = " & vJugyouinCode
			objConn.execute xStr
			If err <> 0 Then
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				Exit Function
			End If
		End If
	End If

	'②Z_従業員情報更新管理の更新処理
	If Not cfUpdateZJugyouinKoushinKanri(vKigyoCode, vJugyouinCode, xServerTime, vUserID) Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Exit Function
	End If


	objConn.CommitTrans	'ｺﾐｯﾄ

	afInsertJomonData = True

End Function
%>

<%
Sub asCreateSaveMJomonXml()
'************************************************************************
'*  関数名　　: Sub asCreateSaveMJomonXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(0, "SUCCESSFUL")
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<SaveMJomon>")
		
		'結果フラグ
		Response.Write("<ResultFlag>" & Cstr(1) & "</ResultFlag>")

		Response.Write("</SaveMJomon>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
