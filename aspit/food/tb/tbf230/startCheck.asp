<!-- startCheck.asp -->
<%
'************************************************************************
'*	ファイル名　: startCheck.asp
'*  機能概要　　: 起動時チェック処理
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Function afStartCheck()
'************************************************************************
'*  関数名　　: Function afStartCheck()
'*  機能概要　: 起動時チェック処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xLoginInfoTbl_ExistFlg	'B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報が存在するか

'とりあえず
Dim xIdo
Dim xKeido
xIdo = 0
xKeido = 0

On Error Resume Next

	afStartCheck = False


	'●Ⅰ．クッキー情報取得●●●
	apstrCookieId = CStr(Request("CookieTimeRecorderId"))

	'★クッキー情報判断★★★
	If apstrCookieId <> "" Then
	'↓クッキー情報有り↓↓↓

		'★メニューから起動かどうか★★★
		If CStr(Request("hidStartMode")) <> "" Then
		'↓メニューから起動時↓↓↓

			'●Ⅱ-1．企業CD = SESSION情報, 店舗CD = SESSION情報 を取得●●●
			aplngKigyoCd = Session("wk_ComCD")
			aplngTenpoCd = Session("wk_BrcCD")
			apstrUserId  = Session("LOGONID")
			'●Ⅱ-2．保持情報取得●●●
			xSql = ""
			xSql = xSql & " SELECT * "
			xSql = xSql & "   FROM B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
			xSql = xSql & "  WHERE 認証ID = '" & apstrCookieId & "'"
			xSql = xSql & "    AND 企業CD = " & aplngKigyoCd
			xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd
			Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
				Case SQL_NG
				'DBエラー
					Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
					aplngErrorCd = P_CON_ERR_DB_ERROR
					Exit Function

				Case SQL_DATA_NONE
				'データ無し→IDを振り直す
					'●Ⅱ-3．IDを振る●●●
					apstrCookieId = Session.SessionID & apstrServerDate
					'存在フラグをセット
					xLoginInfoTbl_ExistFlg = False

				Case SQL_SUCCESS
				'データ有り→そのまま
					'存在フラグをセット
					xLoginInfoTbl_ExistFlg = True
			End Select

		Else
		'↓直接起動時↓↓↓

			'認証IDから企業CD,店舗CD,ﾕｰｻﾞIDを取得
			'●Ⅱ-1．保持情報取得●●●
			xSql = ""
			xSql = xSql & " SELECT 企業CD "
			xSql = xSql & "      , 店舗CD "
			xSql = xSql & "      , ﾕｰｻﾞID "
			xSql = xSql & "   FROM B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
			xSql = xSql & "  WHERE 認証ID = '" & apstrCookieId & "'"
			Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
				Case SQL_NG
				'DBエラー
					Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
					aplngErrorCd = P_CON_ERR_DB_ERROR
					Exit Function

				Case SQL_DATA_NONE
				'データ無し→エラー画面へ
					aplngErrorCd = P_CON_ERR_START_LOGINDATA_NONE
					Exit Function
			End Select
			
			'存在フラグをセット
			xLoginInfoTbl_ExistFlg = True

			'●Ⅱ-2．企業CD,店舗CD,ﾕｰｻﾞIDを取得●●●
			aplngKigyoCd = xData(0, 0)
			aplngTenpoCd = xData(1, 0)
			apstrUserId  = xData(2, 0)
		End If

	Else
	'↓クッキー情報無し↓↓↓

		'★SESSION情報があるか★★★
		If CStr(Session("wk_ComCD")) = "" Then
			'SESSION情報無し→エラー画面
			aplngErrorCd = P_CON_ERR_START_SESSION_NONE
			Exit Function
		End If

		'存在フラグをセット
		xLoginInfoTbl_ExistFlg = False
		'●Ⅱ-1．企業CD,店舗CD,ﾕｰｻﾞIDをセット●●●
		aplngKigyoCd = Session("wk_ComCD")
		aplngTenpoCd = Session("wk_BrcCD")
		apstrUserId  = Session("LOGONID")
		'●Ⅱ-2．IDを振る●●●
		apstrCookieId = Session.SessionID & apstrServerDate
		
	End If



	'●Ⅲ-1．勤怠マスタ取得用企業CDを取得●●●
	If Not cfSetFcKigyoCode(aplngKigyoCd, aplngTenpoCd, apintFcKubun, aplngFcKigyoCd) Then
		'DBｴﾗｰ
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'●Ⅲ-2．○時間以上経過したログイン情報は無視する○時間を取得●●●
	xSql = ""
	xSql = xSql & " SELECT CASE WHEN DATEDIFF(hour, 開始時間 , 終了時間 ) > 0 THEN DATEDIFF(hour, 開始時間 , 終了時間 ) "
	xSql = xSql & "             ELSE 24 + DATEDIFF(hour, 開始時間 , 終了時間 ) "
	xSql = xSql & "             END AS 時間差 "
	xSql = xSql & "   FROM M_ｼﾌﾄ基本 "
	xSql = xSql & "  WHERE 企業CD = " & aplngFcKigyoCd
	Select Case cfGetSearchData(xSql, apintValidTime, False)
		Case SQL_NG
		'DBエラー
			Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function

		Case SQL_DATA_NONE
		'データ無し
			aplngErrorCd = P_CON_ERR_KINTAI_MASTER_NON
			Exit Function

		Case SQL_SUCCESS
		'データ有り

	End Select

	'●Ⅲ-3．他ログイン情報取得●●●
	xSql = ""
	xSql = xSql & " SELECT TOP(1)* "
	xSql = xSql & "   FROM B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 店舗CD = " & aplngTenpoCd
	xSql = xSql & "    AND 認証ID <> '" & apstrCookieId & "'"
	xSql = xSql & "    AND 開始日時 > CONVERT(varchar, DateAdd(hour, -1*" & apintValidTime & ", GETDATE()), 111) "
	xSql = xSql & "                   + ' ' + CONVERT(varchar, DateAdd(hour, -1*" & apintValidTime & ", GETDATE()), 8) "
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'DBエラー
			Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function

		Case SQL_DATA_NONE
		'データ無し→そのまま

		Case SQL_SUCCESS
		'データ有り→二重ログイン その後の処理は続行させる
''			aplngErrorCd = P_CON_ERR_START_DOUBLE_LOGIN
			apstrErrorMsg = asGetMessage_Error(P_CON_ERR_START_DOUBLE_LOGIN)

	End Select



	'●Ⅳ．GPS範囲設定情報取得　※タブレットPCのみ ※チェックはしない●●●
	aplngGPSMasterCnt = 0
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		xSql = ""
		xSql = xSql & " SELECT 緯度 "
		xSql = xSql & "      , 経度 "
		xSql = xSql & "      , 使用許可範囲 "
		xSql = xSql & "   FROM M_GPS範囲設定 "
		xSql = xSql & "  WHERE 企業CD =  " & aplngKigyoCd
		xSql = xSql & "    AND 店舗CD =  " & aplngTenpoCd
		Select Case cfMkArraySearchData(xSql, aplngGPSMasterCnt, apstrGPSMasterData, False)
			Case SQL_NG
			'DBエラー
				Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
				aplngErrorCd = P_CON_ERR_DB_ERROR
				Exit Function

			Case SQL_DATA_NONE
			'データ無し
				apdblMasterLatitude  = ""	'マスタの緯度
				apdblMasterLongitude = ""	'マスタの経度
				aplngMasterRange     = ""	'マスタの許可範囲(半径○m)

			Case SQL_SUCCESS
			'データ有り
				apdblMasterLatitude  = apstrGPSMasterData(0, 0)	'マスタの緯度
				apdblMasterLongitude = apstrGPSMasterData(1, 0)	'マスタの経度
				aplngMasterRange     = apstrGPSMasterData(2, 0)	'マスタの許可範囲(半径○m)
		End Select
	End If


	'★B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報が存在するか★★★
	If xLoginInfoTbl_ExistFlg = True Then
	'↓存在する場合↓↓↓
		'●Ⅴ-1．履歴に移す●●●
		xSql = ""
		xSql = xSql & " INSERT INTO B_履歴_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
		xSql = xSql & " ( 変更日付 "
		xSql = xSql & " , 認証ID "
		xSql = xSql & " , 企業CD "
		xSql = xSql & " , 店舗CD "
		xSql = xSql & " , 開始日時 "
		xSql = xSql & " , 終了日時 "
		xSql = xSql & " , ﾕｰｻﾞID "
		xSql = xSql & " , 緯度 "
		xSql = xSql & " , 経度 "
		xSql = xSql & " , GrobalIP ) "
		xSql = xSql & " SELECT CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8) AS 変更日時 "
		xSql = xSql & "      , 認証ID "
		xSql = xSql & "      , 企業CD "
		xSql = xSql & "      , 店舗CD "
		xSql = xSql & "      , 開始日時 "
		xSql = xSql & "      , '' AS 終了日時 "
		xSql = xSql & "      , ﾕｰｻﾞID "
		xSql = xSql & "      , 緯度 "
		xSql = xSql & "      , 経度 "
		xSql = xSql & "      , GrobalIP "
		xSql = xSql & "   FROM B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
		xSql = xSql & "  WHERE 認証ID = '" & apstrCookieId & "'"
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		End If

		'●Ⅴ-2．データ削除●●●
		xSql = ""
		xSql = xSql & " DELETE FROM B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
		xSql = xSql & "  WHERE 認証ID = '" & apstrCookieId & "'"
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		End If
	End If

	'●Ⅴ-3．データ登録●●●
	xSql = ""
	xSql = xSql & " INSERT INTO B_WEBﾀｲﾑﾚｺｰﾀﾞｰﾛｸﾞｲﾝ情報 "
	xSql = xSql & " ( 認証ID "
	xSql = xSql & " , 企業CD "
	xSql = xSql & " , 店舗CD "
	xSql = xSql & " , 開始日時 "
	xSql = xSql & " , ﾕｰｻﾞID "
	xSql = xSql & " , 緯度 "
	xSql = xSql & " , 経度 "
	xSql = xSql & " , GrobalIP "
	xSql = xSql & " ) VALUES ( "
	xSql = xSql & "   '" & apstrCookieId & "'"	'認証ID
	xSql = xSql & " , "  & aplngKigyoCd			'企業CD
	xSql = xSql & " , "  & aplngTenpoCd			'店舗CD
	xSql = xSql & " , CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8)"	'開始日時
	xSql = xSql & " , '" & apstrUserId & "'"	'ﾕｰｻﾞID
	xSql = xSql & " , "  & xIdo					'緯度
	xSql = xSql & " , "  & xKeido				'経度
	xSql = xSql & " , '" & Request.ServerVariables("REMOTE_ADDR") & "'"'GroballIP
	xSql = xSql & " ) "
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afStartCheck(startCheck.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_PROCID)
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	afStartCheck = True

End Function
%>
