<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 入荷予定・実績ダウンロード：DBアクセス等の関数群
'*	備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************



'************************************************************************
'*----- ダウンロード画面固有
'************************************************************************


Function afGetTenpoInfo(ByRef rTenpoName, ByRef rChikuName, ByRef rGyotaiName)
'************************************************************************
'*	関数名			: Function afGetTenpoInfo
'*	機能概要		: 自店舗情報の取得処理
'*	引数			: ByRef rTenpoName  : 店舗名称(OUT)
'*					: ByRef rChikuName  : 地区名称(OUT)
'*					: ByRef rGyotaiName : 業態名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
Dim xFlg
Const MIN_PATTERN_NO = 11
	
	
	afGetTenpoInfo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_店舗].[店舗名称]"
	xStr = xStr & ",[M_地区].[地区名称]"
	xStr = xStr & ",[M_業態].[業態名称]"
	xStr = xStr & " FROM [M_店舗]"
	xStr = xStr & " LEFT JOIN [M_地区]"
	xStr = xStr & "  ON [M_地区].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_地区].[地区CD] = [M_店舗].[地区CD]"
	xStr = xStr & " LEFT JOIN [M_業態]"
	xStr = xStr & "  ON [M_業態].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_業態].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " WHERE [M_店舗].[企業CD] = " & apstrLogonKigyoCd
	xStr = xStr & " AND [M_店舗].[店舗CD] = " & apstrLogonTenpoCd
	Call asOutputDebugModeSqlLogTxt("afGetTenpoInfo(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTenpoInfo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTenpoInfo(default_Control.asp):NO DATA【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rTenpoName = CStr(xListTbl(0, 0))
		rChikuName = CStr(xListTbl(1, 0))
		rGyotaiName = CStr(xListTbl(2, 0))
	End Select
	
	afGetTenpoInfo = True
	
End Function

Function afIsExistHacchuControl(ByRef rblnExistHacchuControl)
'************************************************************************
'*	関数名			: Function afIsExistHacchuControl
'*	機能概要		: [M_発注ｺﾝﾄﾛｰﾙ]存在フラグの取得処理
'*	引数			: ByRef rblnExistHacchuControl：[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ(OUT)
'*					: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			: M_発注ｺﾝﾄﾛｰﾙにデータがあれば配送ﾊﾟﾀｰﾝセレクトを表示する
'*	更新履歴		: Rev 14.2.13 複数便対応 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afIsExistHacchuControl = False
    
    Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistHacchuControl(default_Control.asp)", apstrLogName, apblnDebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rblnExistHacchuControl = False
		afIsExistHacchuControl = True
	Case Else
		'SQL_SUCCESS
		rblnExistHacchuControl = True
		afIsExistHacchuControl = True
	End Select
	Set xParameterList = Nothing

End Function

Function afGetDLPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetDLPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
	
	afGetDLPatternList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",DLﾌｧｲﾙ名"
	xStr = xStr & " FROM M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE (企業CD = 0"
	xStr = xStr & " OR (企業CD = " & apstrLogonKigyoCd
	If apstrComType <> CON_ASPIT Then
		xStr = xStr & " AND (DL対象 = 0 OR (DL対象 = 1 AND 店舗CD =  " & apstrLogonTenpoCd & ") OR (DL対象 = 2 AND ﾕｰｻﾞID = '" & apstrLogonUserId & "'))"
	End If
	If apstrLogonComType = CON_TENPO Then
		'店舗ログインの場合は本部単価項目を含むパターンを表示しない
		xStr = xStr & " AND NOT EXISTS ( "
		xStr = xStr & "        SELECT * "
		xStr = xStr & "        FROM M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細 AS ﾊﾟﾀｰﾝ詳細 "
		xStr = xStr & "        WHERE ﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD = M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
		xStr = xStr & "          AND ﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ = 1 "
		xStr = xStr & "     ) "
	End If
	xStr = xStr & ")"
	xStr = xStr & ")"
	xStr = xStr & " AND EXISTS "
	xStr = xStr & "(SELECT * FROM M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細"
	xStr = xStr & " WHERE M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD = M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " 企業CD DESC"
	xStr = xStr & ",DL対象 DESC"
	xStr = xStr & ",表示順"
	xStr = xStr & ",ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",ﾊﾟﾀｰﾝCD"
	Call asOutputDebugModeSqlLogTxt("afGetDLPatternList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetDLPatternList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetDLPatternList = True
	
End Function


Function afDeleteInsertWorkData_ChoiceTenpo(ByVal vstrKigyo, ByVal vstrTenpo)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceTenpo
'*	機能概要		: WS_仕入実績_未検品伝票DL選択店舗へのDELETE-INSERT
'*	引数			: ByVal vstrKigyo : 企業(IN)
'*					: ByVal vstrTenpo : 店舗(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 店舗リスト表示時には閉店店舗を出さないが、選択無し時には含める。
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteInsertWorkData_ChoiceTenpo = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択店舗]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceTenpo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択店舗]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ")"
	xStr = xStr & " "
	If apblnIsTenpo Then
		xStr = xStr & "VALUES"
		xStr = xStr & " "
		xStr = xStr & "('" & apstrSessionId & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & apstrLogonKigyoCd & "'"
		xStr = xStr & ",'" & apstrLogonTenpoCd & "'"
		xStr = xStr & ",'" & apstrLogonKigyoCd & "'"
		xStr = xStr & ",'" & apstrLogonTenpoCd & "'"
		xStr = xStr & ")"
	Else
		xStr = xStr & "SELECT"
		xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
		xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"
		xStr = xStr & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
		xStr = xStr & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
		xStr = xStr & ",TMP_店舗.企業CD AS 選択企業CD"
		xStr = xStr & ",TMP_店舗.店舗CD AS 選択店舗CD"
		xStr = xStr & " FROM ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") AS TMP_店舗"
		'店舗リスト表示時には閉店店舗を出さないが、選択無し時には含めるためこの処理では条件から外す
		'xStr = xStr & " WHERE TMP_店舗.表示切替日 >= '" & vstrKitenDay & "'"
		If vstrTenpo <> "0" And Left(vstrTenpo,2) <> "0," Then
			xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpo & ")"
		Else
			If vstrKigyo <> "0" Then
				xStr = xStr & " WHERE TMP_店舗.企業CD = " & vstrKigyo
			End If
		End If
	End If
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_ChoiceTenpo(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceTenpo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceTenpo = True
	
End Function


Function afDeleteInsertWorkData_ChoiceChiku(ByVal vstrChiku)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceChiku
'*	機能概要		: WS_仕入実績_未検品伝票DL選択地区へのDELETE-INSERT
'*	引数			: ByVal vstrChiku : 地区(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
Dim xValues
Dim xIdx
	
	If vstrChiku = "0" Or Left(vstrChiku, 2) = "0," Then
		'選択無しを含む
		Call asOutputDebugModeLogMessage("afDeleteInsertWorkData_ChoiceChiku(default_Control.asp):【vstrChiku】" & vstrChiku)
		afDeleteInsertWorkData_ChoiceChiku = True
		Exit Function
	End If
	xValues = Split(vstrChiku, ",")
	
	afDeleteInsertWorkData_ChoiceChiku = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択地区]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceChiku(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択地区]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択地区CD]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"
	xStr = xStr & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
	xStr = xStr & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
	xStr = xStr & ",[企業CD] AS 選択企業CD"
	xStr = xStr & ",[地区CD] AS 選択地区CD"
	xStr = xStr & " FROM [M_地区] "
	For xIdx = 0 To UBound(xValues)
		If xIdx = 0 Then
			xStr = xStr & " WHERE "
		Else
			xStr = xStr & " OR "
		End If
		xStr = xStr & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8)) & " AND [地区CD] = " & CInt(Right(Trim(xValues(xIdx)),4)) & ")"
	Next
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_ChoiceChiku(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceChiku(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceChiku = True
	
End Function


Function afDeleteInsertWorkData_ChoiceGyotai(ByVal vstrGyotai)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceGyotai
'*	機能概要		: WS_仕入実績_未検品伝票DL選択業態へのDELETE-INSERT
'*	引数			: ByVal vstrGyotai : 業態(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
Dim xValues
Dim xIdx
	
	If vstrGyotai = "0" Or Left(vstrGyotai, 2) = "0," Then
		'選択無しを含む
		Call asOutputDebugModeLogMessage("afDeleteInsertWorkData_ChoiceGyotai(default_Control.asp):【vstrGyotai】" & vstrGyotai)
		afDeleteInsertWorkData_ChoiceGyotai = True
		Exit Function
	End If
	xValues = Split(vstrGyotai, ",")
	
	afDeleteInsertWorkData_ChoiceGyotai = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択業態]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceGyotai(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択業態]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"
	xStr = xStr & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
	xStr = xStr & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
	xStr = xStr & ",[企業CD] AS 選択企業CD"
	xStr = xStr & ",[業態CD] AS 選択業態CD"
	xStr = xStr & " FROM [M_業態] "
	For xIdx = 0 To UBound(xValues)
		If xIdx = 0 Then
			xStr = xStr & " WHERE "
		Else
			xStr = xStr & " OR "
		End If
		xStr = xStr & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8)) & " AND [業態CD] = " & CInt(Right(Trim(xValues(xIdx)),4)) & ")"
	Next
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_ChoiceGyotai(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceGyotai(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceGyotai = True
	
End Function


Function afDeleteInsertWorkData_ChoiceBumon(ByVal vstrBumon)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceBumon
'*	機能概要		: WS_仕入実績_未検品伝票DL選択部門へのDELETE-INSERT
'*	引数			: ByVal vstrBumon : 部門(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
Dim xValues
Dim xIdx
	
	If vstrBumon = "0" Or Left(vstrBumon, 2) = "0," Then
		'選択無しを含む
		Call asOutputDebugModeLogMessage("afDeleteInsertWorkData_ChoiceBumon(default_Control.asp):【vstrBumon】" & vstrBumon)
		afDeleteInsertWorkData_ChoiceBumon = True
		Exit Function
	End If
	xValues = Split(vstrBumon, ",")
	
	afDeleteInsertWorkData_ChoiceBumon = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択部門]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceBumon(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択部門]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択部門CD]"
	xStr = xStr & ",[選択部門名称]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT DISTINCT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"
	xStr = xStr & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
	xStr = xStr & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
	xStr = xStr & ",[部門CD] AS 選択部門CD"
	xStr = xStr & ",[部門名称] AS 選択部門名称"
	xStr = xStr & " FROM [M_部門] "
	For xIdx = 0 To UBound(xValues)
		If xIdx = 0 Then
			xStr = xStr & " WHERE "
		Else
			xStr = xStr & " OR "
		End If
		xStr = xStr & "([部門CD] = " & CInt(Left(Trim(xValues(xIdx)),4)) & " AND [部門名称] = '" & Mid(Trim(xValues(xIdx)),5) & "')"
	Next
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_ChoiceBumon(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceBumon(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceBumon = True
	
End Function


Function afDeleteInsertWorkData_ChoiceShiiresaki(ByVal vstrShiiresaki)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceShiiresaki
'*	機能概要		: WS_仕入実績_未検品伝票DL選択仕入先へのDELETE-INSERT
'*	引数			: ByVal vstrShiiresaki : 仕入先(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	If vstrShiiresaki = "0" Or Left(vstrShiiresaki, 2) = "0," Then
		'選択無しを含む
		Call asOutputDebugModeLogMessage("afDeleteInsertWorkData_ChoiceShiiresaki(default_Control.asp):【vstrShiiresaki】" & vstrShiiresaki)
		afDeleteInsertWorkData_ChoiceShiiresaki = True
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceShiiresaki = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択仕入先]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceShiiresaki(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択仕入先]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"
	xStr = xStr & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
	xStr = xStr & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
	xStr = xStr & ",[仕入先CD] AS 選択仕入先CD"
	xStr = xStr & " FROM [M_仕入先] "
	xStr = xStr & " WHERE [仕入先CD] IN (" + vstrShiiresaki + ")"
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_ChoiceShiiresaki(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceShiiresaki(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceShiiresaki = True
	
End Function


Function afDeleteInsertWorkData_ChoiceKamoku(ByVal vstrKamoku)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceKamoku
'*	機能概要		: WS_仕入実績_未検品伝票DL選択科目へのDELETE-INSERT
'*	引数			: ByVal vstrKamoku : 科目(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
Dim xValues
Dim xIdx
	
	If vstrKamoku = "0" Or Left(vstrKamoku, 2) = "0," Then
		'選択無しを含む
		Call asOutputDebugModeLogMessage("afDeleteInsertWorkData_ChoiceKamoku(default_Control.asp):【vstrKamoku】" & vstrKamoku)
		afDeleteInsertWorkData_ChoiceKamoku = True
		Exit Function
	End If
	xValues = Split(vstrKamoku, ",")
	
	afDeleteInsertWorkData_ChoiceKamoku = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択科目]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceKamoku(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択科目]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択科目CD]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"
	xStr = xStr & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
	xStr = xStr & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
	xStr = xStr & ",[企業CD] AS 選択企業CD"
	xStr = xStr & ",[科目CD] AS 選択科目CD"
	xStr = xStr & " FROM [M_科目] "
	For xIdx = 0 To UBound(xValues)
		If xIdx = 0 Then
			xStr = xStr & " WHERE "
		Else
			xStr = xStr & " OR "
		End If
		xStr = xStr & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8)) & " AND [科目CD] = " & CInt(Right(Trim(xValues(xIdx)),4)) & ")"
	Next
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_ChoiceKamoku(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceKamoku(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceKamoku = True
	
End Function


Function afDeleteInsertWorkData_ChoiceDaiChuBunrui(ByVal vstrDaiChuBunrui)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceDaiChuBunrui
'*	機能概要		: WS_仕入実績_未検品伝票DL選択食材分類へのDELETE-INSERT
'*	引数			: ByVal vstrDaiChuBunrui : 食材分類(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
Dim xValues
Dim xIdx
Dim xSqlDaiBunrui
Dim xSqlChuBunrui
Dim xFlgDaiBunrui
Dim xFlgChuBunrui
	
	If vstrDaiChuBunrui = "0" Or Left(vstrDaiChuBunrui, 2) = "0," Then
		'選択無しを含む
		Call asOutputDebugModeLogMessage("afDeleteInsertWorkData_ChoiceDaiChuBunrui(default_Control.asp):【vstrDaiChuBunrui】" & vstrDaiChuBunrui)
		afDeleteInsertWorkData_ChoiceDaiChuBunrui = True
		Exit Function
	End If
	xValues = Split(vstrDaiChuBunrui, ",")
	
	afDeleteInsertWorkData_ChoiceDaiChuBunrui = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択食材分類]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceDaiChuBunrui(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択食材分類]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"
	xStr = xStr & ",[選択中分類CD]"
	xStr = xStr & ")"
	xStr = xStr & " "
	
	
	xSqlDaiBunrui = "SELECT"
	xSqlDaiBunrui = xSqlDaiBunrui & " '" & apstrSessionId & "' AS SESSIONID"
	xSqlDaiBunrui = xSqlDaiBunrui & ",'" & apstrCreateDate & "' AS 作成日時"
	xSqlDaiBunrui = xSqlDaiBunrui & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
	xSqlDaiBunrui = xSqlDaiBunrui & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
	xSqlDaiBunrui = xSqlDaiBunrui & ",[企業CD] AS 選択企業CD"
	xSqlDaiBunrui = xSqlDaiBunrui & ",[大分類CD] AS 選択大分類CD"
	xSqlDaiBunrui = xSqlDaiBunrui & ",0 AS 選択中分類CD"
	xSqlDaiBunrui = xSqlDaiBunrui & " FROM [M_大分類] "
	xFlgDaiBunrui = True
	For xIdx = 0 To UBound(xValues)
		If CInt(Right(Trim(xValues(xIdx)),4)) = 0 Then
			If xFlgDaiBunrui Then
				xSqlDaiBunrui = xSqlDaiBunrui & " WHERE "
				xFlgDaiBunrui = False
			Else
				xSqlDaiBunrui = xSqlDaiBunrui & " OR "
			End If
			xSqlDaiBunrui = xSqlDaiBunrui & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8))
			xSqlDaiBunrui = xSqlDaiBunrui & " AND [大分類CD] = " & CInt(Mid(Trim(xValues(xIdx)),9, 4))
			xSqlDaiBunrui = xSqlDaiBunrui & ")"
		End If
	Next
	xSqlChuBunrui = xSqlChuBunrui & "SELECT"
	xSqlChuBunrui = xSqlChuBunrui & " '" & apstrSessionId & "' AS SESSIONID"
	xSqlChuBunrui = xSqlChuBunrui & ",'" & apstrCreateDate & "' AS 作成日時"
	xSqlChuBunrui = xSqlChuBunrui & ",'" & apstrLogonKigyoCd & "' AS 企業CD"
	xSqlChuBunrui = xSqlChuBunrui & ",'" & apstrLogonTenpoCd & "' AS 店舗CD"
	xSqlChuBunrui = xSqlChuBunrui & ",[企業CD] AS 選択企業CD"
	xSqlChuBunrui = xSqlChuBunrui & ",[大分類CD] AS 選択大分類CD"
	xSqlChuBunrui = xSqlChuBunrui & ",[中分類CD] AS 選択中分類CD"
	xSqlChuBunrui = xSqlChuBunrui & " FROM [M_中分類] "
	xFlgChuBunrui = True
	For xIdx = 0 To UBound(xValues)
		If CInt(Right(Trim(xValues(xIdx)),4)) > 0 Then
			If xFlgChuBunrui Then
				xSqlChuBunrui = xSqlChuBunrui & " WHERE "
				xFlgChuBunrui = False
			Else
				xSqlChuBunrui = xSqlChuBunrui & " OR "
			End If
			xSqlChuBunrui = xSqlChuBunrui & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8))
			xSqlChuBunrui = xSqlChuBunrui & " AND [大分類CD] = " & CInt(Mid(Trim(xValues(xIdx)),9, 4))
			xSqlChuBunrui = xSqlChuBunrui & " AND [中分類CD] = " & CInt(Right(Trim(xValues(xIdx)),4))
			xSqlChuBunrui = xSqlChuBunrui & ")"
		End If
	Next
	If Not(xFlgDaiBunrui) Then
		xStr = xStr & xSqlDaiBunrui
		If Not(xFlgChuBunrui) Then
			xStr = xStr & " "
			xStr = xStr & "UNION"
			xStr = xStr & " "
			xStr = xStr & xSqlChuBunrui
		End If
	Else
		If Not(xFlgChuBunrui) Then
			xStr = xStr & xSqlChuBunrui
		End If
	End If
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_ChoiceDaiChuBunrui(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_ChoiceDaiChuBunrui(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_ChoiceDaiChuBunrui = True
	
End Function

Function afDeleteInsertWorkData_ChoiceHaisouPattern(ByVal vstrHaisouPattern)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_ChoiceHaisouPattern
'*	機能概要		: WS_仕入実績_未検品伝票DL選択配送ﾊﾟﾀｰﾝへのDELETE-INSERT
'*	引数			: ByVal vstrHaisouPattern : 配送ﾊﾟﾀｰﾝ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.2.13 複数便対応 by 森川
'************************************************************************
Dim xRecCnt
Dim xValues
Dim xIdx
Dim xStr
Dim xParameterList

Dim xblnKihonHaisouFlg
	
	If vstrHaisouPattern = "-999" Or Left(vstrHaisouPattern, 5) = "-999," Then
		'選択無しを含む
		Call asOutputDebugModeLogMessage("afDeleteInsertWorkData_ChoiceHaisouPattern(default_Control.asp):【vstrHaisouPattern】" & vstrHaisouPattern)
		afDeleteInsertWorkData_ChoiceHaisouPattern = True
		Exit Function
	End If
	xValues = Split(vstrHaisouPattern, ",")
	
	xblnKihonHaisouFlg = False
	If vstrHaisouPattern = "0" Or Left(vstrHaisouPattern, 2) = "0," Then
	    '基本配送を含む
	    xblnKihonHaisouFlg = True
	End If
	
	
	afDeleteInsertWorkData_ChoiceHaisouPattern = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL選択配送ﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE [SESSIONID] = ? "
	xStr = xStr & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時…Varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xStr,xParameterList,xRecCnt,"afDeleteInsertWorkData_ChoiceHaisouPattern(default_Control.asp)",apstrLogName,apblnDebugMode) Then 
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	Set xParameterList = Nothing
	Set xParameterList = New ParameterList
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL選択配送ﾊﾟﾀｰﾝ]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ",[選択配送ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " ? AS SESSIONID"
	xStr = xStr & ",? AS 作成日時"
	xStr = xStr & ",? AS 企業CD"
	xStr = xStr & ",? AS 店舗CD"
	Call xParameterList.AddVarchar(apstrSessionId,20)	    'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrCreateDate,19)	    '作成日時…Varchar(19)
	Call xParameterList.AddNumeric(apstrLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	Call xParameterList.AddNumeric(apstrLogonTenpoCd,4,0)	'店舗CD…Numeric(4,0) 
	xStr = xStr & ",[企業CD] AS 選択企業CD"
	xStr = xStr & ",[仕入先CD] AS 選択仕入先CD"
	xStr = xStr & ",[配送ﾊﾟﾀｰﾝCD] AS 選択配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] "
	For xIdx = 0 To UBound(xValues)
		If xIdx = 0 Then
			xStr = xStr & " WHERE "
		Else
			xStr = xStr & " OR "
		End If
		xStr = xStr & "([企業CD] = ? AND [仕入先CD] = ? AND [配送ﾊﾟﾀｰﾝCD] = ? )"
		Call xParameterList.AddNumeric(cfTryCLng(Left(Trim(xValues(xIdx)),8),0),8,0)	'企業CD…Numeric(8,0)
		Call xParameterList.AddNumeric(cfTryCLng(Mid(Trim(xValues(xIdx)),9,8),0), 8,0)	'仕入先CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(cfTryCInt(Right(Trim(xValues(xIdx)),4),0),4,0)	'配送ﾊﾟﾀｰﾝCD…Numeric(4,0)
	Next
	If xblnKihonHaisouFlg Then
	    '基本配送の登録
	    xStr = xStr & " UNION ( "
	    xStr = xStr & "SELECT"
	    xStr = xStr & " ? AS SESSIONID"
	    xStr = xStr & ",? AS 作成日時"
	    xStr = xStr & ",? AS 企業CD"
	    xStr = xStr & ",? AS 店舗CD"
	    xStr = xStr & ",? AS 選択企業CD"
	    xStr = xStr & ",? AS 選択仕入先CD"
	    xStr = xStr & ",0 AS 選択配送ﾊﾟﾀｰﾝCD )"
	    Call xParameterList.AddVarchar(apstrSessionId,20)	                    'SESSIONID…Varchar(20)
	    Call xParameterList.AddVarchar(apstrCreateDate,19)	                    '作成日時…Varchar(19)
	    Call xParameterList.AddNumeric(apstrLogonKigyoCd,8,0)	                '企業CD…Numeric(8,0)
	    Call xParameterList.AddNumeric(apstrLogonTenpoCd,4,0)	                '店舗CD…Numeric(4,0)
	    Call xParameterList.AddNumeric(apstrLogonKigyoCd,8,0)	                '企業CD…Numeric(8,0)
	    Call xParameterList.AddNumeric(cfTryCLng(apstrShiiresaki,0),8,0)	    '仕入先CD…Numeric(8,0)
	End If
	
	If Not cfExecSql_Param(xStr,xParameterList,xRecCnt,"afDeleteInsertWorkData_ChoiceHaisouPattern(default_Control.asp)",apstrLogName,apblnDebugMode) Then 
		'DBエラー発生時
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afDeleteInsertWorkData_ChoiceHaisouPattern = True
	
End Function

Function afDeleteInsertWorkData_Jyoken(vstrDLPattern, vstrDLFileName, vintArchiveType, _
			vintDateType, vstrKikanF, vstrKikanT, _
			vintKenpin, vintShukkaKakutei, vintDenpyo, vstrCodeFrom, vstrCodeTo, vstrName)
'************************************************************************
'*	関数名			: Function afDeleteInsertWorkData_Jyoken
'*	機能概要		: WS_仕入実績_未検品伝票DL抽出条件へのDELETE-INSERT
'*	引数			: vstrDLPattern     : DLパターン
'*					: vstrDLFileName    : DLファイル名
'*					: vintArchiveType   : 圧縮形式
'*					: vintDateType      : 対象日付
'*					: vstrKikanF        : 対象期間(開始)
'*					: vstrKikanT        : 対象期間(終了)
'*					: vintKenpin        : 検品
'*					: vintShukkaKakutei : 出荷確定
'*					: vintDenpyo        : 伝票
'*					: vstrCodeFrom      : 食材コード(開始)
'*					: vstrCodeTo        : 食材コード(終了)
'*					: vstrName          : 食材名
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
Dim xRecCnt
	
	afDeleteInsertWorkData_Jyoken = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WS_仕入実績_未検品伝票DL抽出条件]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_Jyoken(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WS_仕入実績_未検品伝票DL抽出条件] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[対象日付]"
	xStr = xStr & ",[対象期間From]"
	xStr = xStr & ",[対象期間To]"
	xStr = xStr & ",[検品]"
	xStr = xStr & ",[出荷確定]"
	xStr = xStr & ",[伝票]"
	xStr = xStr & ",[食材CDFrom]"
	xStr = xStr & ",[食材CDTo]"
	xStr = xStr & ",[食材名]"
	xStr = xStr & ",[DLﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[圧縮形式]"
	xStr = xStr & ",[WkComType]"
	xStr = xStr & ")"
	xStr = xStr & " VALUES "
	xStr = xStr & "('" & apstrSessionId & "'"
	xStr = xStr & ",'" & apstrCreateDate & "'"
	xStr = xStr & ",'" & apstrLogonKigyoCd & "'"
	xStr = xStr & ",'" & apstrLogonTenpoCd & "'"
	xStr = xStr & "," & vintDateType
	xStr = xStr & ",'" & vstrKikanF & "'"
	xStr = xStr & ",'" & vstrKikanT & "'"
	xStr = xStr & "," & vintKenpin
	xStr = xStr & "," & vintShukkaKakutei
	xStr = xStr & "," & vintDenpyo
	xStr = xStr & ",'" & vstrCodeFrom & "'"
	xStr = xStr & ",'" & vstrCodeTo & "'"
	xStr = xStr & ",'" & vstrName & "'"
	xStr = xStr & "," & vstrDLPattern
	xStr = xStr & ",'" & vstrDLFileName & "'"
	xStr = xStr & "," & vintArchiveType
	xStr = xStr & "," & apstrLogonComType
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afDeleteInsertWorkData_Jyoken(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteInsertWorkData_Jyoken(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteInsertWorkData_Jyoken = True
	
End Function


Function afInsertWTShoriJyokyo2()
'************************************************************************
'*	関数名			: Function afInsertWTShoriJyokyo2
'*	機能概要		: 処理状況ワークを作成
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
Dim xRecCnt
	
	afInsertWTShoriJyokyo2 = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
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
	Call asOutputDebugModeSqlLogTxt("afInsertWTShoriJyokyo2(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWTShoriJyokyo2(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWTShoriJyokyo2 = True
	
End Function

'************************************************************************
'*----- 表示用名称関連
'************************************************************************
Function afGetDispDLPatternName(ByVal vstrDLPattern)
'************************************************************************
'*	関数名			: Function afGetDispDLPatternName
'*	機能概要		: パターン名の取得
'*	引数			: ByVal vstrDLPattern :パターンCD(IN)
'*	戻り値			: パターン名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xText
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ﾊﾟﾀｰﾝ名称"
	xStr = xStr & " FROM M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE ﾊﾟﾀｰﾝCD = " & vstrDLPattern
	Call asOutputDebugModeSqlLogTxt("afGetDispDLPatternName(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_SUCCESS
		xText = "(" & vstrDLPattern & ")" & Trim(CStr(xListTbl(0, 0)))
	End Select
	
	afGetDispDLPatternName = xText
	
End Function

Function afGetDispChikuName(ByVal vstrChiku)
'************************************************************************
'*	関数名			: Function afGetDispChikuName
'*	機能概要		: 地区名の取得
'*	引数			: ByVal vstrChiku : 地区(IN)
'*	戻り値			: 地区名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xValues
Dim xIdx
Dim xText
	
	If vstrChiku = "0" Or Left(vstrChiku, 2) = "0," Then
		xText = "選択無し"
	Else
		xValues = Split(vstrChiku, ",")
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " 地区名称"
		xStr = xStr & " FROM M_地区"
		For xIdx = 0 To UBound(xValues)
			If xIdx = 0 Then
				xStr = xStr & " WHERE "
			Else
				xStr = xStr & " OR "
			End If
			xStr = xStr & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8)) & " AND [地区CD] = " & CInt(Mid(Trim(xValues(xIdx)),9)) & ")"
		Next
		Call asOutputDebugModeSqlLogTxt("afGetDispChikuName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "地区"
			End If
		End Select
	End If
	
	afGetDispChikuName = xText
	
End Function

Function afGetDispGyotaiName(ByVal vstrGyotai)
'************************************************************************
'*	関数名			: Function afGetDispGyotaiName
'*	機能概要		: 業態名の取得
'*	引数			: ByVal vstrGyotai : 業態(IN)
'*	戻り値			: 業態名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xValues
Dim xIdx
Dim xText
	
	If vstrGyotai = "0" Or Left(vstrGyotai, 2) = "0," Then
		xText = "選択無し"
	Else
		xValues = Split(vstrGyotai, ",")
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " 業態名称"
		xStr = xStr & " FROM M_業態"
		For xIdx = 0 To UBound(xValues)
			If xIdx = 0 Then
				xStr = xStr & " WHERE "
			Else
				xStr = xStr & " OR "
			End If
			xStr = xStr & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8)) & " AND [業態CD] = " & CInt(Mid(Trim(xValues(xIdx)),9)) & ")"
		Next
		Call asOutputDebugModeSqlLogTxt("afGetDispGyotaiName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "業態"
			End If
		End Select
	End If
	
	afGetDispGyotaiName = xText
	
End Function

Function afGetDispKigyoName(ByVal vstrKigyo)
'************************************************************************
'*	関数名			: Function afGetDispKigyoName
'*	機能概要		: 企業名の取得
'*	引数			: ByVal vstrKigyo :企業CD(IN)
'*	戻り値			: 企業名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xText
	
	If vstrKigyo = "0" Then
		xText = "選択無し"
	ElseIf vstrKigyo = apstrLogonKigyoCd Then
		xText = "(自企業)"
	Else
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " 企業名称"
		xStr = xStr & " FROM M_企業"
		xStr = xStr & " WHERE 企業CD = " & vstrKigyo
		Call asOutputDebugModeSqlLogTxt("afGetDispKigyoName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
		End Select
	End If
	
	afGetDispKigyoName = xText
	
End Function

Function afGetDispTenpoName(ByVal vstrTenpo)
'************************************************************************
'*	関数名			: Function afGetDispTenpoName
'*	機能概要		: 店舗名の取得
'*	引数			: ByVal vstrTenpo : 店舗(IN)
'*	戻り値			: 店舗名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xText
	
	If vstrTenpo = "0" Or Left(vstrTenpo, 2) = "0," Or apblnIsTenpo Then
		xText = "選択無し"
	Else
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " M_店舗.店舗名称"
		xStr = xStr & " FROM ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") AS TMP_店舗"
		xStr = xStr & " LEFT JOIN M_店舗"
		xStr = xStr & " ON M_店舗.企業CD = TMP_店舗.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD = TMP_店舗.店舗CD"
		xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpo & ")"
		Call asOutputDebugModeSqlLogTxt("afGetDispTenpoName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "店舗"
			End If
		End Select
	End If
	
	afGetDispTenpoName = xText
	
End Function

Function afGetDispBumonName(ByVal vstrBumon)
'************************************************************************
'*	関数名			: Function afGetDispBumonName
'*	機能概要		: 部門名の取得
'*	引数			: ByVal vstrBumon : 部門(IN)
'*	戻り値			: 部門名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xValues
Dim xIdx
Dim xText
	
	If vstrBumon = "0" Or Left(vstrBumon, 2) = "0," Then
		xText = "選択無し"
	Else
		xValues = Split(vstrBumon, ",")
		'SQL文
		xStr = "SELECT DISTINCT"
		xStr = xStr & " '(' + CAST(部門CD AS VARCHAR) + ')' + 部門名称"
		xStr = xStr & " FROM M_部門"
		For xIdx = 0 To UBound(xValues)
			If xIdx = 0 Then
				xStr = xStr & " WHERE "
			Else
				xStr = xStr & " OR "
			End If
			xStr = xStr & "([部門CD] = " & CInt(Left(Trim(xValues(xIdx)),4)) & " AND [部門名称] = '" & Mid(Trim(xValues(xIdx)),5) & "')"
		Next
		Call asOutputDebugModeSqlLogTxt("afGetDispBumonName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "部門"
			End If
		End Select
	End If
	
	afGetDispBumonName = xText
	
End Function

Function afGetDispShiiresakiName(ByVal vstrShiiresaki)
'************************************************************************
'*	関数名			: Function afGetDispShiiresakiName
'*	機能概要		: 仕入先名の取得
'*	引数			: ByVal vstrShiiresaki : 仕入先(IN)
'*	戻り値			: 仕入先名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xText
	
	If vstrShiiresaki = "0" Or Left(vstrShiiresaki, 2) = "0," Then
		xText = "選択無し"
	Else
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " 仕入先名称"
		xStr = xStr & " FROM M_仕入先"
		xStr = xStr & " WHERE [仕入先CD] IN (" + vstrShiiresaki + ")"
		Call asOutputDebugModeSqlLogTxt("afGetDispShiiresakiName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "仕入先"
			End If
		End Select
	End If
	
	afGetDispShiiresakiName = xText
	
End Function

Function afGetDispKamokuName(ByVal vstrKamoku)
'************************************************************************
'*	関数名			: Function afGetDispKamokuName
'*	機能概要		: 科目名の取得
'*	引数			: ByVal vstrKamoku : 科目(IN)
'*	戻り値			: 科目名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xValues
Dim xIdx
Dim xText
	
	If vstrKamoku = "0" Or Left(vstrKamoku, 2) = "0," Then
		xText = "選択無し"
	Else
		xValues = Split(vstrKamoku, ",")
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " 科目名称"
		xStr = xStr & " FROM M_科目"
		For xIdx = 0 To UBound(xValues)
			If xIdx = 0 Then
				xStr = xStr & " WHERE "
			Else
				xStr = xStr & " OR "
			End If
			xStr = xStr & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8)) & " AND [科目CD] = " & CInt(Right(Trim(xValues(xIdx)),4)) & ")"
		Next
		Call asOutputDebugModeSqlLogTxt("afGetDispKamokuName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "科目"
			End If
		End Select
	End If
	
	afGetDispKamokuName = xText
	
End Function

Function afGetDispDaiChuBunruiName(ByVal vstrDaiChuBunrui)
'************************************************************************
'*	関数名			: Function afGetDispDaiChuBunruiName
'*	機能概要		: 食材分類【】中分類名の取得
'*	引数			: ByVal vstrDaiChuBunrui : 食材分類(IN)
'*	戻り値			: 食材分類【】中分類名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xValues
Dim xIdx
Dim xSqlDaiBunrui
Dim xSqlChuBunrui
Dim xFlgDaiBunrui
Dim xFlgChuBunrui
Dim xText
	
	If vstrDaiChuBunrui = "0" Or Left(vstrDaiChuBunrui, 2) = "0," Then
		xText = "選択無し"
	Else
		xValues = Split(vstrDaiChuBunrui, ",")
		'SQL文
		xSqlDaiBunrui = "SELECT"
		xSqlDaiBunrui = xSqlDaiBunrui & " M_大分類.大分類名称 AS 食材分類名称"
		xSqlDaiBunrui = xSqlDaiBunrui & " FROM M_大分類"
		xFlgDaiBunrui = True
		For xIdx = 0 To UBound(xValues)
			If CInt(Right(Trim(xValues(xIdx)),4)) = 0 Then
				If xFlgDaiBunrui Then
					xSqlDaiBunrui = xSqlDaiBunrui & " WHERE "
					xFlgDaiBunrui = False
				Else
					xSqlDaiBunrui = xSqlDaiBunrui & " OR "
				End If
				xSqlDaiBunrui = xSqlDaiBunrui & "([企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8))
				xSqlDaiBunrui = xSqlDaiBunrui & " AND [大分類CD] = " & CInt(Mid(Trim(xValues(xIdx)),9, 4))
				xSqlDaiBunrui = xSqlDaiBunrui & ")"
			End If
		Next
		xSqlChuBunrui = "SELECT"
		xSqlChuBunrui = xSqlChuBunrui & " M_大分類.大分類名称 + '　【' + M_中分類.中分類名称 + '】' AS 食材分類名称"
		xSqlChuBunrui = xSqlChuBunrui & " FROM M_中分類"
		xSqlChuBunrui = xSqlChuBunrui & " INNER JOIN M_大分類"
		xSqlChuBunrui = xSqlChuBunrui & " ON M_大分類.企業CD = M_中分類.企業CD"
		xSqlChuBunrui = xSqlChuBunrui & " AND M_大分類.大分類CD = M_中分類.大分類CD"
		xFlgChuBunrui = True
		For xIdx = 0 To UBound(xValues)
			If CInt(Right(Trim(xValues(xIdx)),4)) > 0 Then
				If xFlgChuBunrui Then
					xSqlChuBunrui = xSqlChuBunrui & " WHERE "
					xFlgChuBunrui = False
				Else
					xSqlChuBunrui = xSqlChuBunrui & " OR "
				End If
				xSqlChuBunrui = xSqlChuBunrui & "(M_中分類.[企業CD] = " & CLng(Left(Trim(xValues(xIdx)),8))
				xSqlChuBunrui = xSqlChuBunrui & " AND M_中分類.[大分類CD] = " & CInt(Mid(Trim(xValues(xIdx)),9, 4))
				xSqlChuBunrui = xSqlChuBunrui & " AND M_中分類.[中分類CD] = " & CInt(Right(Trim(xValues(xIdx)),4))
				xSqlChuBunrui = xSqlChuBunrui & ")"
			End If
		Next
		If Not(xFlgDaiBunrui) Then
			xStr = xSqlDaiBunrui
			If Not(xFlgChuBunrui) Then
				xStr = xStr & " "
				xStr = xStr & "UNION"
				xStr = xStr & " "
				xStr = xStr & xSqlChuBunrui
			End If
		Else
			If Not(xFlgChuBunrui) Then
				xStr = xSqlChuBunrui
			End If
		End If
		
		Call asOutputDebugModeSqlLogTxt("afGetDispDaiChuBunruiName(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "食材分類"
			End If
		End Select
	End If
	
	afGetDispDaiChuBunruiName = xText
	
End Function

Function afGetDispHaisouPatternName(ByVal vstrHaisouPattern)
'************************************************************************
'*	関数名			: Function afGetDispHaisouPatternName
'*	機能概要		: 配送ﾊﾟﾀｰﾝ名の取得
'*	引数			: ByVal vstrHaisouPattern : 配送ﾊﾟﾀｰﾝ(IN)
'*	戻り値			: 配送ﾊﾟﾀｰﾝ名
'*	備考			:
'*	更新履歴		: Rev 14.2.13  複数便対応 by 森川　
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xValues
Dim xIdx
Dim xText
Dim xStr
Dim xParameterList
	
	If vstrHaisouPattern = "-999" Or Left(vstrHaisouPattern, 5) = "-999," Then
		xText = "選択無し"
	ElseIf vstrHaisouPattern = "0" Or Left(vstrHaisouPattern, 2) = "0," Then
	    xText = "基本配送"
	    xValues = Split(vstrHaisouPattern, ",")
	    If UBound(xValues) > 0 Then
	        xText = xText & "　他" & UBound(xValues) & "配送パターン"
	    End If
	Else
	    Set xParameterList = New ParameterList
		xValues = Split(vstrHaisouPattern, ",")
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " 配送ﾊﾟﾀｰﾝ名称"
		xStr = xStr & " FROM M_仕入先配送ﾊﾟﾀｰﾝ"
		For xIdx = 0 To UBound(xValues)
			If xIdx = 0 Then
				xStr = xStr & " WHERE "
			Else
				xStr = xStr & " OR "
			End If
			xStr = xStr & "([企業CD] = ? AND [仕入先CD] = ? AND [配送ﾊﾟﾀｰﾝCD] = ?)"
			Call xParameterList.AddNumeric(cfTryCLng(Left(Trim(xValues(xIdx)),8),0), 8, 0)			'企業CD:Numeric(8, 0)
			Call xParameterList.AddNumeric(cfTryCLng(Mid(Trim(xValues(xIdx)),9,8),0), 8, 0)		'仕入先CD:Numeric(8, 0)
			Call xParameterList.AddNumeric(cfTryCInt(Right(Trim(xValues(xIdx)),4),0), 4, 0)		'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
			
		Next
		
		Select Case cfMkArraySearchData_Param(xStr, xParameterList, xListCnt, xListTbl, "afGetDispHaisouPatternName(default_Control.asp)", apstrLogName, apblnDebugMode)
		Case SQL_SUCCESS
			xText = Trim(CStr(xListTbl(0, 0)))
			If xListCnt > 1 Then
				xText = xText & "　他" & (xListCnt - 1) & "配送パターン"
			End If
		End Select
	End If
	
	afGetDispHaisouPatternName = xText
	
End Function


'************************************************************************
'*----- パターン設定画面固有
'************************************************************************

Function afGetPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
	
	afGetPatternList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " CASE WHEN 特定ﾕｰｻﾞID = '" & apstrLogonUserId & "' THEN 1 ELSE 0 END AS 編集可否区分"
	xStr = xStr & ",M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & ",M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xStr = xStr & " FROM"
	xStr = xStr & " M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE"
	xStr = xStr & "    (M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.企業CD = 0)"
	xStr = xStr & " OR (M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.企業CD = " & apstrLogonKigyoCd
	If apstrLogonComType = CON_TENPO Then
		'店舗ログインの場合は本部単価項目を含むパターンを表示しない
		xStr = xStr & " AND NOT EXISTS ( "
		xStr = xStr & "        SELECT * "
		xStr = xStr & "        FROM M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細 AS ﾊﾟﾀｰﾝ詳細 "
		xStr = xStr & "        WHERE ﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD = M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD "
		xStr = xStr & "          AND ﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ = 1 "
		xStr = xStr & "     ) "
	End If	
	If apstrComType <> CON_ASPIT Then
		xStr = xStr & " AND ("
		xStr = xStr &    " (M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.DL対象 = 0)"
		xStr = xStr & " OR (M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.DL対象 = 1 AND M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.店舗CD = " & apstrLogonTenpoCd & ")"
		xStr = xStr & " OR (M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.DL対象 = 2 AND M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.特定ﾕｰｻﾞID = '" & apstrLogonUserId & "')"
		xStr = xStr & ")"
	End If
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.企業CD DESC"
	xStr = xStr & ",M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.DL対象 DESC"
	xStr = xStr & ",M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.表示順"
	xStr = xStr & ",M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	Call asOutputDebugModeSqlLogTxt("afGetPatternList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetPatternList = True
	
End Function

Function afGetPatternInfoData(ByRef rListTbl(), ByRef rListCnt, ByRef rViewName)
'************************************************************************
'*	関数名			: Function afGetPatternInfoData
'*	機能概要		: パターン情報の取得処理
'*	引数			: ByRef rListTbl：パターン情報データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByRef rViewName：対象Viewﾃｰﾌﾞﾙ名(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	
	afGetPatternInfoData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & Request("hidKigyoCd")
	xStr = xStr & "   AND ﾊﾟﾀｰﾝCD = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afGetPatternInfoData(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternInfoData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
		rViewName = rListTbl(5, 0)
	End Select
	
	afGetPatternInfoData = True
	
End Function

Function afGetColumnMotoList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*	関数名			: Function afGetColumnMotoList
'*	機能概要		: 選択元項目リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vViewName：ビュー名(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ※本部単価項目リスト：[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]の全データを対象として「本部単価項目ﾌﾗｸﾞ = 1」の項目リストを取得する
'*                  :  ([M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[本部単価項目ﾌﾗｸﾞ] 参照)
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
	
	afGetColumnMotoList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP.固定値区分"
	xStr = xStr & ",TMP.項目名"
	xStr = xStr & ",TMP.項目型"
	xStr = xStr & ",TMP.column_id"
	xStr = xStr & ",TMP.ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",TMP.本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT"
	xStr = xStr & " 4 AS 固定値区分"
	xStr = xStr & ",'ダミー項目' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",1 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & " 0 AS 固定値区分"
	xStr = xStr & ",sys.columns.name AS 項目名"
	xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
	xStr = xStr & ",sys.columns.column_id"
	xStr = xStr & ",M_DL項目設定.項目型 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",CASE WHEN ISNULL(本部単価項目リスト.対象View項目名,'') <> '' THEN 1 ELSE 0 END AS 本部単価項目ﾌﾗｸﾞ "
	xStr = xStr & " FROM sys.columns"
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON sys.objects.object_id = sys.columns.object_id"
	xStr = xStr & " LEFT JOIN M_DL項目設定"
	xStr = xStr & " ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & " AND M_DL項目設定.項目名 = sys.columns.name"
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "   SELECT DISTINCT "
	xStr = xStr & "     対象View項目名 "
	xStr = xStr & "   FROM M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細 WITH (NOLOCK) "
	xStr = xStr & "   WHERE 本部単価項目ﾌﾗｸﾞ = 1 "
	xStr = xStr & " ) 本部単価項目リスト "
	xStr = xStr & " ON 本部単価項目リスト.対象View項目名 = sys.columns.name "
	xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "'"
	xStr = xStr & " AND sys.columns.name <> 'SESSIONID'"
	xStr = xStr & " AND sys.columns.name <> '作成日時'"
	xStr = xStr & " AND sys.columns.name <> 'ﾕｰｻﾞID'"
	'xStr = xStr & " AND sys.columns.name <> '更新日付'"
	If vViewName = "VTB_給与連携DL_従業員情報" Then
		xStr = xStr & " AND sys.columns.name <> 'ID'"
		xStr = xStr & " AND sys.columns.name <> '変更日付'"
	End If
	If apstrLogonComType = CON_TENPO Then	
		'店舗ログインの場合は本部単価項目を表示しない
		xStr = xStr & " AND ISNULL(本部単価項目リスト.対象View項目名,'') = '' "
	End If
	xStr = xStr & " ORDER BY 固定値区分 DESC, column_id"
	Call asOutputDebugModeSqlLogTxt("afGetColumnMotoList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetColumnMotoList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetColumnMotoList = True
	
End Function


Function afMakeWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afMakeWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの作成処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
Dim xPatternKbn
Dim xPatternKbnName
Dim xValue
Dim xRecCnt
	
	afMakeWorkPatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ])"
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "'"
	xStr = xStr & ",'" & apstrCreateDate & "'"
	xStr = xStr & ",[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[M_DL項目設定].[項目型] AS [ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
	xStr = xStr & " FROM [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " LEFT JOIN [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " ON [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " LEFT JOIN [M_DL項目設定]"
	xStr = xStr & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " AND [M_DL項目設定].[項目名] = [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
	xStr = xStr & " WHERE [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	If apstrLogonComType = CON_TENPO Then
		xStr = xStr & " AND [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[本部単価項目ﾌﾗｸﾞ] = 0 "
	End If
	Call asOutputDebugModeSqlLogTxt("afMakeWorkPatternDetailList(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afMakeWorkPatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afMakeWorkPatternDetailList = True
	
End Function

Function afGetWorkPatternDetailList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
	
	afGetWorkPatternDetailList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afGetWorkPatternDetailList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkPatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetWorkPatternDetailList = True
	
End Function


Function afGetPatternCd(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetPatternCd
'*	機能概要		: パターンCDの取得処理
'*	引数			: ByRef rValue：：ﾊﾟﾀｰﾝCD(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
Dim xFlg
Const MIN_PATTERN_NO = 11
	
	afGetPatternCd = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] >= " & MIN_PATTERN_NO
	xStr = xStr & " ORDER BY [ﾊﾟﾀｰﾝCD]"
	Call asOutputDebugModeSqlLogTxt("afGetPatternCd(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternCd(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = MIN_PATTERN_NO
	Case Else
		'SQL_SUCCESS
		rValue = MIN_PATTERN_NO
		For xIdx = 0 To UBound(xListTbl, 2)
			'Call asOutputDebugModeLogMessage("rValue=" & rValue & ", xListTbl(0, xIdx)=" & xListTbl(0, xIdx))
			If CInt(rValue) < CInt(xListTbl(0, xIdx)) Then
				Exit For
			Else
				rValue = CInt(xListTbl(0, xIdx)) + 1
			End If
		Next
		'Call asOutputDebugModeLogMessage("rValue=" & rValue)
	End Select
	
	afGetPatternCd = True
	
End Function

Function afGetFormatTextList(ByRef rListTbl(), ByRef rListCnt, ByVal vFormatTarget)
'************************************************************************
'*	関数名			: Function afGetFormatTextList
'*	機能概要		: フォーマット形式リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vFormatTarget：フォーマット対象(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	
	afGetFormatTextList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [形式CD]"
	xStr = xStr & ",[形式名]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & " FROM"
	xStr = xStr & " [MT_ﾌｫｰﾏｯﾄ形式]"
	xStr = xStr & " WHERE [形式区分] = " & vFormatTarget
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [表示順]"
	xStr = xStr & ",[形式CD]"
	Call asOutputDebugModeSqlLogTxt("afGetFormatTextList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetFormatTextList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetFormatTextList = True
	
End Function

Function afUpdateWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColFixType
Dim xColFixValue
Dim xColFormatTarget
Dim xColHonbuTankaFlg
Dim xRecCnt
Dim xIdx
	
	afUpdateWorkPatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	If CLng(Request("hidPatternDetailListCnt")) > 0 Then
		For xIdx = 0 To CLng(Request("hidPatternDetailListCnt")) - 1
			
			If Request("hidMeisaiDeleted_" & xIdx) = "1" Then
				'削除する
				
				'SQL文
				xStr = "DELETE FROM [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
				xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
				xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
				Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(default_Control.asp)", xStr)
				
				'DELETE実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateWorkPatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				End If
			Else
				'更新する
				If IsNumeric(Request("txtOrder_" & xIdx)) Then
					xSortOrder = Request("txtOrder_" & xIdx)
				Else
					xSortOrder = 9999.99
				End If
				xHeadColName = cfCheckNullToDefault(Request("txtHeadColName_" & xIdx), "'" & Request("txtHeadColName_" & xIdx) & "'", "NULL")
				xColType = cfNullToZero(Request("selColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0, "NULL", "'" & Request("txtColFixValue_" & xIdx) & "'")
				'SQL文
				xStr = "UPDATE [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細] SET"
				xStr = xStr & " [wk項目順] = " & xSortOrder
				xStr = xStr & ",[ﾍｯﾀﾞ項目名] = " & xHeadColName
				xStr = xStr & ",[項目型] = " & xColType
				xStr = xStr & ",[固定出力区分] = " & xColFixType
				xStr = xStr & ",[固定出力内容] = " & xColFixValue
				xStr = xStr & ",[出力桁数] = " & cfNullToZero(Request("txtColLength_" & xIdx))
				xStr = xStr & ",[出力小数点桁数] = " & cfNullToZero(Request("txtColScale_" & xIdx))
				xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = " & cfNullToZero(Request("selColFormat_" & xIdx))
				xStr = xStr & ",[集計対象] = " & cfNullToDefault(Request("chkIsSummary_" & xIdx), 0)
				xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
				xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
				xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
				Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(default_Control.asp)", xStr)
				
				'UPDATE実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateWorkPatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				End If
			End If
		Next
	End If
	
	If CLng(Request("hidAddCount")) > 0 Then
		For xIdx = 0 To CLng(Request("hidAddCount")) - 1
			xViewColName = Request("hidAddViewColName_" & xIdx)
			If Not(IsEmpty(xViewColName)) And Not(IsNull(xViewColName)) Then
				xColType = cfNullToZero(Request("hidAddColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidAddColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0, "NULL", "''")
				xColFormatTarget = cfNullToZero(Request("hidAddFormatTarget_" & xIdx))
				xColHonbuTankaFlg = cfNullToZero(Request("hidAddHonbuTankaFlg_" & xIdx))
				If IsNumeric(Request("txtAddOrder_" & xIdx)) Then
					xSortOrder = Request("txtAddOrder_" & xIdx)
				Else
					xSortOrder = 999
				End If
				
				'SQL文
				xStr = "INSERT INTO [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & "([SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
				xStr = xStr & ",[項目CD]"
				xStr = xStr & ",[wk項目順]"
				xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
				xStr = xStr & ",[対象View項目名]"
				xStr = xStr & ",[項目型]"
				xStr = xStr & ",[固定出力区分]"
				xStr = xStr & ",[固定出力内容]"
				xStr = xStr & ",[出力桁数]"
				xStr = xStr & ",[出力小数点桁数]"
				xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
				xStr = xStr & ",[集計対象]"
				xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
				xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ])"
				xStr = xStr & "VALUES"
				xStr = xStr & "('" & apstrSessionId & "'"	'<SESSIONID, varchar(20),>
				xStr = xStr & ",'" & apstrCreateDate & "'"	'<作成日時, varchar(19),>
				xStr = xStr & "," & Request("hidPatternCd")	'<ﾊﾟﾀｰﾝCD, numeric(4,0),>
				xStr = xStr & "," & (-1 - xIdx)				'<項目CD, numeric(3,0),>
				xStr = xStr & "," & xSortOrder				'<wk項目順, numeric(6,2),>
				xStr = xStr & ",NULL"						'<ﾍｯﾀﾞ項目名, varchar(30),>
				xStr = xStr & ",'" & xViewColName & "'"		'<対象View項目名, varchar(30),>
				xStr = xStr & "," & xColType				'<項目型, numeric(1,0),>
				xStr = xStr & "," & xColFixType				'<固定出力区分, numeric(2,0),>
				xStr = xStr & "," & xColFixValue			'<固定出力内容, varchar(30),>
				xStr = xStr & ",0"							'<出力桁数, numeric(4,0),>
				xStr = xStr & ",0"							'<出力小数点桁数, numeric(1,0),>
				xStr = xStr & ",0"							'<出力ﾌｫｰﾏｯﾄ, numeric(2,0),>
				xStr = xStr & ",0"							'<集計対象, numeric(1,0),>
				xStr = xStr & "," & xColFormatTarget		'<ﾌｫｰﾏｯﾄ対象, numeric(1,0),>
				xStr = xStr & "," & xColHonbuTankaFlg & ")"	'<本部単価項目ﾌﾗｸﾞ, numeric(1,0),>
				Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(default_Control.asp)", xStr)
				
				'INSERT実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateWorkPatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				End If
			End If
		Next
	End If
	
	'ソートする
	'SQL文
	xStr = "UPDATE [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細] SET"
	xStr = xStr & " [項目CD] = TMP.項目順"
	xStr = xStr & ",[wk項目順] = TMP.項目順"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & "SELECT"
	xStr = xStr & " RANK() OVER (ORDER BY [wk項目順],[対象View項目名],[項目CD]) 項目順"
	xStr = xStr & ",[SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & " FROM [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & " AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
	xStr = xStr & " AND [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
	xStr = xStr & " AND [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = TMP.[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " AND [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
	xStr = xStr & " AND [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkPatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkPatternDetailList = True
	
End Function

Function afInsertPatternData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternData
'*	機能概要		: M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝデータの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertPatternData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[特定ﾕｰｻﾞID]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " VALUES "
	xStr = xStr & "(" & vPatternCd									'<ﾊﾟﾀｰﾝCD, numeric(4,0),>
	xStr = xStr & ",'" & Request("txtDLPatternName") & "'"			'<ﾊﾟﾀｰﾝ名称, varchar(30),>
	xStr = xStr & "," & apstrLogonKigyoCd							'<企業CD, numeric(8,0),>
	xStr = xStr & "," & apstrLogonTenpoCd							'<店舗CD, numeric(4,0),>
	xStr = xStr & ",'" & apstrLogonUserId & "'"						'<特定ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & "," & Request("rdoOutputType")					'<出力形式, numeric(1,0),>
	xStr = xStr & "," & cfNullToZero(Request("chkOutputHeader"))	'<ﾍｯﾀﾞ出力有無, numeric(1,0),>
	xStr = xStr & ",0"												'<表示順, numeric(4,0),>
	xStr = xStr & "," & Request("rdoDLTarget")						'<DL対象, numeric(1,0),>
	xStr = xStr & ",'" & Request("txtDLFileName") & "'"				'<DLﾌｧｲﾙ名, varchar(30),>
	xStr = xStr & ",'" & Request("hidViewName") & "'"				'<対象Viewﾃｰﾌﾞﾙ名, varchar(30),>
	xStr = xStr & ",'" & apstrLogonUserId & "'"						'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDateTime() & "')"						'<更新日付, varchar(19),>
	Call asOutputDebugModeSqlLogTxt("afInsertPatternData(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertPatternData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afInsertPatternData = True
	
End Function

Function afInsertPatternDetailList(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternDetailList
'*	機能概要		: M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細データの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xRecCnt
	
	afInsertPatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " " & vPatternCd
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afInsertPatternDetailList(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertPatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afInsertPatternDetailList = True
	
End Function

Function afUpdatePatternData()
'************************************************************************
'*	関数名			: Function afUpdatePatternData
'*	機能概要		: M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝデータの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdatePatternData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ] SET"
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称] = '" & Request("txtDLPatternName") & "'"
	xStr = xStr & ",[出力形式] = " & Request("rdoOutputType")
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無] = " & cfNullToZero(Request("chkOutputHeader"))
	xStr = xStr & ",[DL対象] = " & Request("rdoDLTarget")
	xStr = xStr & ",[DLﾌｧｲﾙ名] = '" & Request("txtDLFileName") & "'"
	xStr = xStr & ",[ﾕｰｻﾞID] = '" & apstrLogonUserId & "'"
	xStr = xStr & ",[更新日付] = '" & cfSetDateTime() & "'"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afUpdatePatternData(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdatePatternData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afUpdatePatternData = True
	
End Function

Function afDeletePatternData()
'************************************************************************
'*	関数名			: Function afDeletePatternData
'*	機能概要		: M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝデータの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeletePatternData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afDeletePatternData(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeletePatternData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afDeletePatternData = True
	
End Function

Function afDeletePatternDetailList()
'************************************************************************
'*	関数名			: Function afDeletePatternDetailList
'*	機能概要		: M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeletePatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_仕入実績_未検品伝票DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afDeletePatternDetailList(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeletePatternDetailList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afDeletePatternDetailList = True
	
End Function



'************************************************************************
'*----- 以下は無条件で用意した汎用関数(default_Common.asp変数にのみ依存)
'************************************************************************

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*	関数名			: Function afGetKessanDayGatsudoFlg
'*	機能概要		: 決算日と月度ﾌﾗｸﾞを取得
'*	引数			: ByRef rintKessanDay  : 決算日(OUT)
'*					: ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_企業].[決算日]"
	xStr = xStr & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xStr = xStr & " FROM [M_企業]"
	xStr = xStr & " WHERE [M_企業].[企業CD] = " & apstrLogonKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKessanDayGatsudoFlg(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKessanDayGatsudoFlg(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
	End Select
	
	afGetKessanDayGatsudoFlg = True
	
End Function

Sub asCheckNoSelect(ByRef rstrList)
'************************************************************************
'*	関数名			: Sub asCheckNoSelect
'*	機能概要		: カンマ区切りリスト文字列が"0"を含む時、"0"にする。
'*	引数			: ByRef rstrList :カンマ区切りリスト文字列(INOUT)
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
Dim xTmpArr
Dim xTmp
	xTmpArr = Split(rstrList, ",")
	For Each xTmp In xTmpArr
		If Trim(xTmp) = "0" Then
			rstrList = "0"
			Exit For
		End If
	Next
End Sub

Function afFormatListToString(ByVal vListTbl(), ByVal vstrSeparator, ByVal vintMaxCount)
'************************************************************************
'*	関数名			: Function asFormatListToString
'*	機能概要		: リストのフォーマット処理
'*	引数			: ByVal vListTbl      :リストデータ(IN)
'*					: ByVal vstrSeparator :セパレータ文字列(IN)
'*					: ByVal vintMaxCount  :最大数（0は無制限）(IN)
'*	戻り値			: フォーマット済文字列
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
Dim xResult
Dim xCnt
Dim xExtCnt
Dim xTmp
	xResult = ""
	xCnt = 0
	xExtCnt = 0
	For Each xTmp In vListTbl
		If Not(IsNull(xTmp)) And xTmp <> "" Then
			If vintMaxCount = 0 Or xCnt < vintMaxCount Then
				xResult = xResult & vstrSeparator & xTmp
				xCnt = xCnt + 1
			Else
				xExtCnt = xExtCnt + 1
			End If
		End If
	Next
	If xExtCnt > 0 Then
		xResult = xResult & vstrSeparator & "その他" & xExtCnt & "項目"
	End If
	If xResult = "" Then
		afFormatListToString = ""
	Else
		afFormatListToString = Mid(xResult, Len(vstrSeparator)+1)
	End If
End Function

Function afFormatNengappiName(ByVal vstrYear, ByVal vstrMonth, ByVal vstrDay)
'************************************************************************
'*	関数名			: Function afFormatNengappiName
'*	機能概要		: 年月日の曜日取得とフォーマット処理
'*	引数			: ByVal vstrYear     :年(IN)
'*					: ByVal vstrMonth    :月(IN)
'*					: ByVal vstrDay      :日(IN)
'*	戻り値			: フォーマット済年月日
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
On Error Resume Next
	
	afFormatNengappiName = vstrYear & "年" & vstrMonth & "月" & vstrDay & "日"
	afFormatNengappiName = afFormatNengappiName & "(" & WeekDayName(Weekday(DateSerial(CInt(vstrYear), CInt(vstrMonth), CInt(vstrDay))), True) & ")"
	
End Function

Function afFormatKingaku(ByVal vKingaku, ByVal vintKeta)
'************************************************************************
'*	関数名			: Function afFormatKingaku
'*	機能概要		: 金額用のフォーマット処理（カンマ区切りで小数点以下は0なら消す）
'*	引数			: ByVal vKingaku     :フォーマット対象金額値(IN)
'*					: ByVal vintKeta     :小数点以下桁数(IN)
'*	戻り値			: フォーマット済文字列
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
Dim xTmp
Dim xIdx
On Error Resume Next
	vintKeta = cfTryCInt(vintKeta, 0)
	
	xTmp = FormatNumber(vKingaku, vintKeta, -1, 0, -1)
	If vintKeta > 0 Then
		For xIdx = 0 To vintKeta
			If xIdx = vintKeta Then
				If Right(xTmp, 1) = "." Then
					xTmp = Left(xTmp, Len(xTmp) - 1)
				End If
			Else
				If Right(xTmp, 1) = "0" Then
					xTmp = Left(xTmp, Len(xTmp) - 1)
				Else
					Exit For
				End If
			End If
		Next
	End If
	afFormatKingaku = xTmp
	
End Function
%>
