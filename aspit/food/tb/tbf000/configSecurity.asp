<!-- configSecurity.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configSecurity.asp
'*  機能概要	: 勤怠ポータル（環境設定（セキュリティ））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'************************************************************************

'■変数宣言
'テーブル『M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ』の項目
Dim apstrSecurity_PW		'-- ﾊﾟｽﾜｰﾄﾞ

'テーブル『機能一覧』の配列（選択データ）
'  列0 : ﾀｲﾄﾙ
'  列1 : 機能登録の有無（登録あり：ﾁｪｯｸON）
'  列2 : ﾒﾆｭｰ番号
'  列3 : ﾒﾆｭｰ名
'  列4 : ｻﾌﾞﾒﾆｭｰID
'  列5 : LinkURL
Dim apintSecurity_FunctionListCnt
Dim aparrSecurity_FunctionListTbl()
	
'テーブル『機能一覧』の配列（店舗共通データ）
'  列0 : ﾀｲﾄﾙ
'  列1 : 機能登録の有無（登録あり：ﾁｪｯｸON）
'  列2 : ﾒﾆｭｰ番号
'  列3 : ﾒﾆｭｰ名
'  列4 : ｻﾌﾞﾒﾆｭｰID
'  列5 : LinkURL
Dim apintSecurity_Common_FunctionListCnt
Dim aparrSecurity_Common_FunctionListTbl()
	
Dim apintFncConfigFlg		'-- 機能設定ﾌﾗｸﾞ（店舗CD　0：店舗共通、0以外：個別設定）
Dim apstrKigyoCD_Sec		'-- 引継ぎ企業CD
Dim apstrTenpoCD_Sec		'-- 引継ぎ企業CD
Dim apintTenpoNoDataFlg		'-- 店舗個別データなしﾌﾗｸﾞ
	

%>

<%
Function afGetSecuritySettingData()
'************************************************************************
'*  関数名　　: Function afGetSecuritySettingData() 
'*  機能概要　: セキュリティ設定データを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xIdx
Dim xSql
Dim xWKSql
Dim xTempCnt
Dim xTempTbl()

	
	afGetSecuritySettingData = False

	'■引継ぎ情報
	apstrKigyoCD_Sec	= clng(Trim(CStr(Request("hidKigyoCd"))))
	apstrTenpoCD_Sec	= Cint(Trim(CStr(Request("hidTenpoCd"))))
	apintTenpoNoDataFlg = Cint(Trim(CStr(Request("hidConfigFlg"))))
	
	apintFncConfigFlg	= apstrTenpoCD_Sec
	
	'--------------------------------------------------------
	' 『M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ』を取得（選択データ）
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 	ﾊﾟｽﾜｰﾄﾞ"
	xSql = xSql & " FROM"
	xSql = xSql & "		M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ"
	xSql = xSql & " WHERE"
	xSql = xSql & " 		利用者区分 = 4"
	xSql = xSql & "		AND 企業CD = " & apstrKigyoCD_Sec
	xSql = xSql & "		AND 店舗CD = " & apstrTenpoCD_Sec
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSecuritySettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apstrSecurity_PW = ""
	Case SQL_SUCCESS
		apstrSecurity_PW = Trim(CStr(cfIIf(isnull(xTempTbl(0, 0)),"",xTempTbl(0, 0))))
	End Select


	'--------------------------------------------------------
	' 『機能一覧』データを取得（選択データ）
	'--------------------------------------------------------
	xSql	= ""
	xSql = xSql & "		SELECT"
	xSql = xSql & "			M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
	xSql = xSql & "			,CASE WHEN ISNULL(M_ﾒﾆｭｰ使用権限管理.企業CD, 0) = 0 THEN 0 ELSE 1 END 設定"
	xSql = xSql & "			,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号"
	xSql = xSql & "			,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名"
	xSql = xSql & "			,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "			,M_ﾒﾆｭｰ定義.LinkURL"
	xSql = xSql & "		FROM"
	xSql = xSql & "     ("
	xSql = xSql & "         SELECT"
	xSql = xSql & "             *"
	xSql = xSql & "         FROM"
	xSql = xSql & "             M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
	xSql = xSql & "         WHERE"
	xSql = xSql & "                 (ｼｽﾃﾑID = " & SYS_PORTAL_ID_KINTAI
	xSql = xSql & "						OR ｼｽﾃﾑID = " & SYS_PORTAL_ID_SHIFT & ")"
	xSql = xSql & "     ) M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
	xSql = xSql & "     INNER JOIN"
	xSql = xSql & "			M_ﾒﾆｭｰ定義"
	xSql = xSql & "			ON"
	xSql = xSql & "				M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & "			AND M_ﾒﾆｭｰ定義.GPID = 4"
	xSql = xSql & "     INNER JOIN"
	xSql = xSql & "			M_ﾒﾆｭｰ管理"
	xSql = xSql & "			ON"
	xSql = xSql & "				M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号"
	xSql = xSql & "			AND M_ﾒﾆｭｰ管理.企業CD = " & apstrKigyoCD_Sec

	if apstrTenpoCD_Sec <> 0 then
		'-- 店舗個別ﾃﾞｰﾀの場合
		xSql = xSql & "     INNER JOIN"
		xSql = xSql & "			M_ﾕｰｻﾞ"
		xSql = xSql & "			ON"
		xSql = xSql & "				M_ﾒﾆｭｰ管理.企業CD = M_ﾕｰｻﾞ.企業CD"
		xSql = xSql & "			AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = M_ﾕｰｻﾞ.ﾕｰｻﾞID"
		xSql = xSql & "			AND M_ﾕｰｻﾞ.企業CD = " & apstrKigyoCD_Sec
		xSql = xSql & "			AND M_ﾕｰｻﾞ.店舗CD = " & apstrTenpoCD_Sec
	end if
	
	xSql = xSql & "     LEFT JOIN"
	xSql = xSql & "			M_ﾒﾆｭｰ使用権限管理"
	xSql = xSql & "			ON"
	xSql = xSql & "				M_ﾒﾆｭｰ使用権限管理.GPID = M_ﾒﾆｭｰ定義.GPID"
	xSql = xSql & "			AND M_ﾒﾆｭｰ使用権限管理.ﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & "			AND M_ﾒﾆｭｰ使用権限管理.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "			AND M_ﾒﾆｭｰ使用権限管理.LinkURL = M_ﾒﾆｭｰ定義.LinkURL"
	xSql = xSql & "			AND M_ﾒﾆｭｰ使用権限管理.企業CD = M_ﾒﾆｭｰ管理.企業CD"
	xSql = xSql & "			AND M_ﾒﾆｭｰ使用権限管理.利用者区分 = 4"
	xSql = xSql & "			AND M_ﾒﾆｭｰ使用権限管理.店舗CD = " & apstrTenpoCD_Sec
	xSql = xSql & "		GROUP BY"
	xSql = xSql & "			M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
	xSql = xSql & "			,M_ﾒﾆｭｰ定義.LinkURL"
	xSql = xSql & "			,CASE WHEN ISNULL(M_ﾒﾆｭｰ使用権限管理.企業CD, 0) = 0 THEN 0 ELSE 1 END"
	xSql = xSql & "			,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号"
	xSql = xSql & "			,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名"
	xSql = xSql & "			,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "			,M_ﾒﾆｭｰ定義.LinkURL"
	xSql = xSql & "		ORDER BY"
	xSql = xSql & "			MIN(M_ﾒﾆｭｰ定義.ﾒﾆｭｰID)"
	xSql = xSql & "			,MIN(M_ﾒﾆｭｰ定義.ｼｽﾃﾑID)"
	xSql = xSql & "			,MIN(M_ﾒﾆｭｰ定義.ｼｽﾃﾑﾒﾆｭｰID)"
	xSql = xSql & "			,MIN(M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID)"
	xSql = xSql & "			,MIN(M_ﾒﾆｭｰ定義.表示順位)"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintSecurity_FunctionListCnt, aparrSecurity_FunctionListTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSecuritySettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		
		apintPortal_ErrorCd = 11
		Exit Function
		
	End Select

	'--------------------------------------------------------
	' 『機能一覧』データを取得（店舗共通データ）
	'--------------------------------------------------------
	xWKSql =""
	xWKSql = Replace(xSql,"M_ﾒﾆｭｰ使用権限管理.店舗CD = " & apstrTenpoCD_Sec, "M_ﾒﾆｭｰ使用権限管理.店舗CD = 0")
	'SQL実行
	Select Case cfMkArraySearchData(xWKSql, apintSecurity_Common_FunctionListCnt, aparrSecurity_Common_FunctionListTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSecuritySettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apintPortal_ErrorCd = 11
		Exit Function
	End Select


	'正常終了
	afGetSecuritySettingData = True
	
End Function
%>


<%
Function afRegistSettingSecurityData()
'************************************************************************
'*  関数名　　: Function afRegistSettingSecurityData() 
'*  機能概要　: 環境設定を登録する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xIdx
Dim xSql
Dim xCnt
Dim xKigyoCD
Dim xTenpoCD
Dim xDate
Dim xarrItems
Dim xConfig
	
On Error Resume Next
	
	afRegistSettingSecurityData = False
	
	xKigyoCD	= clng(Trim(CStr(Request("hidKigyoCd_Sec"))))
	xTenpoCD	= Cint(Trim(CStr(Request("hidTenpoCd_Sec"))))
	xDate		= cfSetDatetime()
	
	'トランザクション開始
	objConn.begintrans
	
	'--------------------------------------------------------
	' 『M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ』の登録
	'--------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ"
	xSql = xSql & " WHERE"
	xSql = xSql & "			利用者区分 = 4"
	xSql = xSql & "		AND 企業CD = " & xKigyoCD
	xSql = xSql & "		AND 店舗CD = " & xTenpoCD

	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingSecurityData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	
	if Trim(CStr(Request("txtPassword"))) <> "" _
			Or (Trim(CStr(Request("rdoFncConfig"))) = "1" and Trim(CStr(Request("hidChkCount"))) > "0") then
		'**** INSERT ****
		xSql = ""
		xSql = xSql & "INSERT INTO M_ﾒﾆｭｰ使用権限ﾊﾟｽﾜｰﾄﾞ"
		xSql = xSql & "     ( 利用者区分"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , ﾊﾟｽﾜｰﾄﾞ"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       4"
		xSql = xSql & "     , " & xKigyoCD
		xSql = xSql & "     , " & xTenpoCD
		xSql = xSql & "     , '" & Trim(CStr(Request("txtPassword"))) & "'"
		xSql = xSql & "     , '" & apstrPortal_UserID & "'"
		xSql = xSql & "     , '" & xDate & "'"
		xSql = xSql & ")"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
		    Call csOutputLogTxt(err.number, "afRegistSettingSecurityData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		    apintPortal_ErrorCd = 99
		    'ロールバック
			objConn.RollBackTrans
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
			Exit Function
		Else
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
		End If
	end if


	'---------------------------------------------------------
	' 『M_ﾒﾆｭｰ使用権限管理』の登録
	'---------------------------------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_ﾒﾆｭｰ使用権限管理"
	xSql = xSql & " WHERE"
	xSql = xSql & "			利用者区分 = 4"
	xSql = xSql & "		AND 企業CD = " & xKigyoCD
	xSql = xSql & "		AND 店舗CD = " & xTenpoCD
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingSecurityData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If

	'**** INSERT ****
	If Trim(CStr(Request("hidDefaultFncConfig"))) = "0" Then
		'-- 店舗共通の登録（検索にて店舗共通選択）
		xConfig = 0
	elseif Trim(CStr(Request("rdoFncConfig"))) = "1" then
		'-- 個別設定の登録
		xConfig = 1
	else
		'-- 設定が店舗共通となるためデータ登録なし
		xConfig = 9
	end if

	if xConfig = 0 or xConfig = 1 then

		'-- 機能設定チェックなしの場合
		if Trim(CStr(Request("hidChkCount"))) > "0" then
			
			For xIdx = 0 To cint(Trim(CStr(Request("hidArrayMaxCnt"))))
				
				'-- 設定ﾁｪｯｸ済みを登録
				If Trim(CStr(Request("hidchkConfig" & xConfig & "_" & xIdx))) = "1" Then
				
					'-- 登録用データを取得
					'--	**	0：ﾒﾆｭｰID
					'--	**	1：ｻﾌﾞﾒﾆｭｰID
					'--	**	2：LinkURL
					xarrItems = Split(Trim(CStr(Request("hidSetting_forUpdate" & xConfig & "_" & xIdx))), ",")
				
					xSql = ""
					xSql = xSql & "INSERT INTO M_ﾒﾆｭｰ使用権限管理"
					xSql = xSql & "     ( 利用者区分"
					xSql = xSql & "     , 企業CD"
					xSql = xSql & "     , 店舗CD"
					xSql = xSql & "     , GPID"
					xSql = xSql & "     , ﾒﾆｭｰID"
					xSql = xSql & "     , ｻﾌﾞﾒﾆｭｰID"
					xSql = xSql & "     , LinkURL"
					xSql = xSql & "     , ﾕｰｻﾞID"	
					xSql = xSql & "     , 更新日付"
					xSql = xSql & ") VALUES ("
					xSql = xSql & "       4"
					xSql = xSql & "     , " & xKigyoCD
					xSql = xSql & "     , " & xTenpoCD
					xSql = xSql & "     , 4"
					xSql = xSql & "     , " & Trim(CStr(xarrItems(0)))
					xSql = xSql & "     , " & Trim(CStr(xarrItems(1)))
					xSql = xSql & "     , '" & Trim(CStr(xarrItems(2))) & "'"
					xSql = xSql & "     , '" & apstrPortal_UserID & "'"
					xSql = xSql & "     , '" & xDate & "'"
					xSql = xSql & ")"
					'SQL実行
					objConn.execute xSql
					If err <> 0 Then
					    Call csOutputLogTxt(err.number, "afRegistSettingSecurityData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
					    apintPortal_ErrorCd = 99
					    'ロールバック
						objConn.RollBackTrans
						Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
						Exit Function
					Else
						Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
					End If
				End If
			Next
		End If
	End If
	
	
	'コミット
	objConn.committrans
	
	'正常終了
	afRegistSettingSecurityData = True
	
End Function
%>

