<!-- vbs_gps.asp -->
<%
'************************************************************************
'*	ファイル名　: vbs_gps.asp
'*  機能概要　　: GPS関連関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Function cfInsertGPSRangeSet(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vLatitude, ByVal vLongitude, _
                             ByVal vRange, ByVal vPassWord, ByVal vUserId)
'************************************************************************
'*  関数名　　: Function cfInsertGPSRangeSet()
'*  機能概要　: GPSマスタ登録処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCode : 店舗CD
'*  　　　　　: vLatitude  : 緯度
'*  　　　　　: vLongitude : 経度
'*  　　　　　: vRange     : 許可範囲
'*  　　　　　: vPassWord  : パスワード
'*  　　　　　: vUserId    : ﾕｰｻﾞID
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql

On Error Resume Next


	cfInsertGPSRangeSet = False

	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	xSql = xSql & "   FROM M_GPS範囲設定 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 店舗CD = " & vTenpoCode
	Select Case cfGetSearchData(xSql, apintValidTime, False)
		Case SQL_NG
		'DBエラー
			Call csOutputLogTxt(err.number, "cfInsertGPSRangeSet(vbs_gps.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
			Exit Function

		Case SQL_DATA_NONE
		'データ無し
			'新規登録処理
			xSql = ""
			xSql = xSql & " INSERT INTO M_GPS範囲設定 "
			xSql = xSql & "      ( 企業CD "
			xSql = xSql & "      , 店舗CD "
			xSql = xSql & "      , 緯度 "
			xSql = xSql & "      , 経度 "
			xSql = xSql & "      , 使用許可範囲 "
			xSql = xSql & "      , ﾊﾟｽﾜｰﾄﾞ "
			xSql = xSql & "      , ﾕｰｻﾞID "
			xSql = xSql & "      , 更新日付 "
			xSql = xSql & " )VALUES( "
			xSql = xSql & "        " & vKigyoCode
			xSql = xSql & "      , " & vTenpoCode
			xSql = xSql & "      , " & vLatitude	'緯度
			xSql = xSql & "      , " & vLongitude	'経度
			xSql = xSql & "      , " & vRange		'使用許可範囲
			xSql = xSql & "      , '" & vPassWord & "'"
			xSql = xSql & "      , '" & vUserId & "'"
			xSql = xSql & "      , CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8) "
			xSql = xSql & " ) "

		Case SQL_SUCCESS
		'データ有り
			'更新処理(※ﾊﾟｽﾜｰﾄﾞは変更しない→ﾊﾟｽﾜｰﾄﾞ変更画面にて変更する)
			xSql = ""
			xSql = xSql & " UPDATE M_GPS範囲設定 "
			xSql = xSql & "    SET 緯度 = " & vLatitude
			xSql = xSql & "      , 経度 = " & vLongitude
			xSql = xSql & "      , 使用許可範囲 = " & vRange
			xSql = xSql & "      , ﾕｰｻﾞID = '" & vUserId & "'"
			xSql = xSql & "      , 更新日付 = CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8) "
			xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
			xSql = xSql & "    AND 店舗CD = " & vTenpoCode
			
	End Select

	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	'処理実行
	objConn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "cfInsertGPSRangeSet(vbs_gps.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
		Exit Function
	End If

	objConn.CommitTrans	'ｺﾐｯﾄ

	cfInsertGPSRangeSet = True

End Function
%>

<%
Function cfDeleteGPSRangeSet(ByVal vKigyoCode, ByVal vTenpoCode)
'************************************************************************
'*  関数名　　: Function cfDeleteGPSRangeSet()
'*  機能概要　: GPSマスタ削除処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCode : 店舗CD
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql

On Error Resume Next


	cfDeleteGPSRangeSet = False

	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	xSql = ""
	xSql = xSql & " DELETE FROM M_GPS範囲設定 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 店舗CD = " & vTenpoCode
	'処理実行
	objConn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "cfDeleteGPSRangeSet(vbs_gps.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
		Exit Function
	End If

	objConn.CommitTrans	'ｺﾐｯﾄ

	cfDeleteGPSRangeSet = True

End Function
%>

<%
Function afCheckGPSPassWord(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vPassWord)
'************************************************************************
'*  関数名　　: Function afCheckGPSPassWord()
'*  機能概要　: パスワードチェック処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCode : 店舗CD
'*  　　　　　: vPassWord  : パスワード
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無(パスワードが合っていない) / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT TOP(1)ﾊﾟｽﾜｰﾄﾞ "
	xSql = xSql & "   FROM M_GPS範囲設定 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 店舗CD = " & vTenpoCode
	xResult = cfGetSearchData(xSql, xTemp, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afCheckGPSPassWord(vbs_gps.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			'未だ登録されていないので、チェックOKとしておく
			xResult = SQL_SUCCESS

		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			'パスワードが合っているかチェック
			If CStr(xTemp) = CStr(vPassWord) Then
				'一致
				xResult = SQL_SUCCESS
			Else
				'不一致
				xResult = SQL_DATA_NONE
			End If
	End Select


	afCheckGPSPassWord = xResult

End Function
%>

<%
Function cfUpdateGPSPassWord(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vPassWord, ByVal vUserId)
'************************************************************************
'*  関数名　　: Function cfUpdateGPSPassWord()
'*  機能概要　: パスワード更新処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCode : 店舗CD
'*  　　　　　: vPassWord  : パスワード
'*  　　　　　: vUserId    : ユーザーID
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql

On Error Resume Next

	cfUpdateGPSPassWord = False

	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	xSql = ""
	xSql = xSql & " UPDATE M_GPS範囲設定 "
	xSql = xSql & "    SET ﾊﾟｽﾜｰﾄﾞ = '" & vPassWord & "'"
	xSql = xSql & "      , ﾕｰｻﾞID = '" & vUserId & "'"
	xSql = xSql & "      , 更新日付 = CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8) "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 店舗CD = " & vTenpoCode
	objConn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "cfUpdateGPSPassWord(vbs_gps.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
		Exit Function
	End If

	objConn.CommitTrans	'ｺﾐｯﾄ

	cfUpdateGPSPassWord = True

End Function
%>
