<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 売上詳細分析：DBアクセス等の関数群
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************


Function afGetKigyoInfo(ByRef rintKessanDay, ByRef rintGatsudoFlg, ByRef rUriageInitFlg)
'************************************************************************
'*	関数名			: Function afGetKigyoInfo
'*	機能概要		: 企業マスタの情報を取得
'*	引数			: ByRef rintKessanDay  : 決算日(OUT)
'*					: ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*					: ByRef rUriageInitFlg : 売上初期日付(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
	
	afGetKigyoInfo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_企業].[決算日]"
	xStr = xStr & ",[M_企業].[月度ﾌﾗｸﾞ]"
	If apblnIsTenpo Then
		xStr = xStr & ",[M_企業修正].[店舗売上初期日付]"
	Else
		xStr = xStr & ",[M_企業修正].[売上初期日付]"
	End If
	xStr = xStr & " FROM [M_企業]"
	xStr = xStr & " INNER JOIN [M_企業修正]"
	xStr = xStr & " ON [M_企業修正].[企業CD] = [M_企業].[企業CD]"
	xStr = xStr & " WHERE [M_企業].[企業CD] = " & apstrLogonKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoInfo(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoInfo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		rUriageInitFlg = CInt(xTempTbl(2,0))
	End Select
	
	afGetKigyoInfo = True
	
End Function

Function afGetKessanDayGatsudoFlg(ByVal vstrTenpoList, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKessanDayGatsudoFlg
'*	機能概要		: 決算日と月度の情報のみを取得
'*	引数			: ByVal vstrTenpoList : 店舗INDEXリスト(IN)
'*					: ByRef rListTbl : リストデータ(OUT)
'*					: ByRef rListCnt : 検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	
	afGetKessanDayGatsudoFlg = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " [M_企業].[決算日]"
	xStr = xStr & ",CASE WHEN [M_企業].[決算日] = 99 THEN 0 ELSE [M_企業].[月度ﾌﾗｸﾞ] END AS 月度ﾌﾗｸﾞ"
	xStr = xStr & " FROM [M_企業]"
	If apblnIsTenpo Then
		xStr = xStr & " WHERE [M_企業].[企業CD] = " & apstrLogonKigyoCd
	Else
		xStr = xStr & " INNER JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " ON TMP_店舗.[企業CD] = [M_企業].[企業CD]"
		If vstrTenpoList <> "0" And Left(vstrTenpoList,2) <> "0," Then
			xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
		End If
	End If
	Call asOutputDebugModeSqlLogTxt("afGetKessanDayGatsudoFlg(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKessanDayGatsudoFlg(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKessanDayGatsudoFlg = True
	
End Function


Function afGetKigyoInfoTbl(ByVal vstrTenpoList, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKigyoInfoTbl
'*	機能概要		: 企業マスタの情報を取得
'*	引数			: ByVal vstrTenpoList : 店舗INDEXリスト(IN)
'*					: ByRef rListTbl : リストデータ(OUT)
'*					: ByRef rListCnt : 検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	
	afGetKigyoInfoTbl = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " [M_企業].[決算日]"
	xStr = xStr & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xStr = xStr & ",[M_企業].[企業CD]"
	xStr = xStr & " FROM [M_企業]"
	If apblnIsTenpo Then
		xStr = xStr & " WHERE [M_企業].[企業CD] = " & apstrLogonKigyoCd
	Else
		xStr = xStr & " INNER JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " ON TMP_店舗.[企業CD] = [M_企業].[企業CD]"
		If vstrTenpoList <> "0" And Left(vstrTenpoList,2) <> "0," Then
			xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
		End If
	End If
	Call asOutputDebugModeSqlLogTxt("afGetKigyoInfoTbl(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoInfoTbl(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoInfoTbl = True
	
End Function

Function afInsertDayInfoTbl(ByVal vstrExWkCreateDate, ByVal vlngKigyoCd, ByVal vintTouZenKbn, ByVal vstrNengappiF, ByVal vstrNengappiT, ByVal vintUriage, ByVal vstrTenpoList)
'************************************************************************
'*	関数名			: Function afInsertDayInfoTbl
'*	機能概要		: 売上除外日選択画面用の日付情報リストを対象日ワークに登録
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(IN)
'*					: ByVal vintTouZenKbn      : 当年前年区分(IN)
'*					: ByVal vstrNengappiF      : 年月日FROM(IN)
'*					: ByVal vstrNengappiT      : 年月日TO(IN)
'*					: ByVal vintUriage         : 表示条件(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertDayInfoTbl = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WTA_売上詳細分析_対象日] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[当年前年区分]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[休日区分]"
	xStr = xStr & ",[曜日区分]"
	xStr = xStr & ",[天候]"
	xStr = xStr & ",[売上金額]"
	xStr = xStr & ",[対象日区分]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & vstrExWkCreateDate & "' AS 作成日時"
	xStr = xStr & "," & vlngKigyoCd & " AS 企業CD"
	xStr = xStr & "," & vintTouZenKbn & " AS 当年前年区分"
	xStr = xStr & ",Z_年月日.年月日"
	xStr = xStr & ",CASE WHEN M_祝祭日.年月日 IS NULL"
	xStr = xStr & " THEN (CASE DATEPART(w, Z_年月日.年月日) WHEN 1 THEN 2 WHEN 7 THEN 1 ELSE 0 END)"
	xStr = xStr & " ELSE 2"
	xStr = xStr & " END AS 休日区分"
	xStr = xStr & ",DATEPART(w, Z_年月日.年月日) AS 曜日区分"
	If apblnIsTenpo Then
		xStr = xStr & ",MAX(天候) AS 天候"
	Else
		xStr = xStr & ",CASE WHEN COUNT(TMP_店舗.店舗CD) = 1 THEN MAX(天候) ELSE NULL END AS 天候"
	End If
	Select Case vintUriage
	Case 0
		xStr = xStr & ",SUM(総売上 + 消費税) AS 売上金額"
	Case 1
		xStr = xStr & ",SUM(総売上) AS 売上金額"
	Case 2
		xStr = xStr & ",SUM(純売上 + 消費税) AS 売上金額"
	Case 3
		xStr = xStr & ",SUM(純売上) AS 売上金額"
	End Select
	xStr = xStr & ",1 AS 対象日区分"
	xStr = xStr & " FROM Z_年月日"
	xStr = xStr & " LEFT JOIN M_祝祭日"
	xStr = xStr & " ON M_祝祭日.年月日 = Z_年月日.年月日"
	If apblnIsTenpo Then
		xStr = xStr & " LEFT JOIN " & cfGetJissekiDataSubQuery("A_日別売上F",vstrNengappiF,vstrNengappiT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
		xStr = xStr & " ON A_日別売上F.企業CD = " & apstrLogonKigyoCd
		xStr = xStr & " AND A_日別売上F.店舗CD = " & apstrLogonTenpoCd
		xStr = xStr & " AND A_日別売上F.売上日 = Z_年月日.年月日"
	Else
		xStr = xStr & " CROSS JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " LEFT JOIN " & cfGetJissekiDataSubQuery("A_日別売上F",vstrNengappiF,vstrNengappiT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
		xStr = xStr & " ON A_日別売上F.企業CD = TMP_店舗.企業CD"
		xStr = xStr & " AND A_日別売上F.店舗CD = TMP_店舗.店舗CD"
		xStr = xStr & " AND A_日別売上F.売上日 = Z_年月日.年月日"
	End If
	xStr = xStr & " WHERE Z_年月日.年月日 BETWEEN '" & vstrNengappiF & "' AND '" & vstrNengappiT & "'"
	If vstrTenpoList <> "0" And Left(vstrTenpoList,2) <> "0," Then
		xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
	End If
	xStr = xStr & " GROUP BY Z_年月日.年月日,M_祝祭日.年月日"
	Call asOutputDebugModeSqlLogTxt("afInsertDayInfoTbl(default_Control.asp):INSERT:", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertDayInfoTbl(default_Control.asp):INSERT:" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'データなし
		apstrMessage = "対象月度の範囲が不正です。"
		apstrDetail = "afInsertDayInfoTbl(default_Control.asp):INSERT:NODATA【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertDayInfoTbl = True
	
End Function

Function afGetDayInfoTbl(ByVal vstrExWkCreateDate, ByVal vlngKigyoCd, ByVal vintTouZenKbn, ByVal vstrNengappiF, ByVal vstrNengappiT, ByVal vintUriage, ByVal vstrTenpoList, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetDayInfoTbl
'*	機能概要		: 売上除外日選択画面用の日付情報リストを取得
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(IN)
'*					: ByVal vintTouZenKbn      : 当年前年区分(IN)
'*					: ByVal vstrNengappiF      : 年月日FROM(IN)
'*					: ByVal vstrNengappiT      : 年月日TO(IN)
'*					: ByVal vintUriage         : 表示条件(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByRef rListTbl : リストデータ(OUT)
'*					: ByRef rListCnt : 検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afGetDayInfoTbl = False
	
	'まずINSERT
	If Not(afInsertDayInfoTbl(vstrExWkCreateDate, vlngKigyoCd, vintTouZenKbn, vstrNengappiF, vstrNengappiT, vintUriage, vstrTenpoList)) Then
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [年月日]"
	xStr = xStr & ",[休日区分]"
	xStr = xStr & ",CASE [曜日区分] WHEN 1 THEN '日' WHEN 2 THEN '月' WHEN 3 THEN '火' WHEN 4 THEN '水' WHEN 5 THEN '木' WHEN 6 THEN '金' WHEN 7 THEN '土' END AS 曜日"
	xStr = xStr & ",CASE WHEN [休日区分] = 2 THEN 'colorHoliday' ELSE 'colorWeekday' + CAST([曜日区分] AS VARCHAR) END CLASS"
	xStr = xStr & ",CASE [天候] WHEN 0 THEN '未入力' WHEN 1 THEN '晴' WHEN 2 THEN '曇' WHEN 3 THEN '雨' WHEN 4 THEN '雪' WHEN 5 THEN 'その他' END AS 天候"
	xStr = xStr & ",[売上金額]"
	xStr = xStr & ",[対象日区分]"
	xStr = xStr & " FROM [WTA_売上詳細分析_対象日]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND [企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND [当年前年区分] = " & vintTouZenKbn
	Call asOutputDebugModeSqlLogTxt("afGetDayInfoTbl(default_Control.asp):SELECT:", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetDayInfoTbl(default_Control.asp):SELECT:" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetDayInfoTbl = True
	
End Function

Function afUpdateZeroDayInfoTbl(ByVal vstrExWkCreateDate, ByVal vlngKigyoCd, ByVal vintTouZenKbn, ByVal vstrUpdateDayList)
'************************************************************************
'*	関数名			: Function afUpdateZeroDayInfoTbl
'*	機能概要		: 日付情報リストの対象日区分を0に更新
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(IN)
'*					: ByVal vintTouZenKbn      : 当年前年区分(IN)
'*					: ByVal vstrUpdateDayList  : 更新対象日リスト(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateZeroDayInfoTbl = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [WTA_売上詳細分析_対象日] SET"
	xStr = xStr & " [対象日区分] = 1"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND [企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND [当年前年区分] = " & vintTouZenKbn
	Call asOutputDebugModeSqlLogTxt("afUpdateZeroDayInfoTbl(default_Control.asp):INSERT:", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateZeroDayInfoTbl(default_Control.asp):INSERT:" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'SQL文
	xStr = "UPDATE [WTA_売上詳細分析_対象日] SET"
	xStr = xStr & " [対象日区分] = 0"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND [企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND [当年前年区分] = " & vintTouZenKbn
	xStr = xStr & " AND [年月日] IN (" & vstrUpdateDayList & ")"
	Call asOutputDebugModeSqlLogTxt("afUpdateZeroDayInfoTbl(default_Control.asp):INSERT:", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateZeroDayInfoTbl(default_Control.asp):INSERT:" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateZeroDayInfoTbl = True
	
End Function

Function afGetUriageName(ByVal vintUriage)
'************************************************************************
'*	関数名			: Function afGetUriageName
'*	機能概要		: 表示条件リストを元に表示条件名称を作成
'*	引数			: ByVal vintUriage  : 表示条件（0:総売上(税込)、1:総売上(税抜)、2:純売上(税込)、3:純売上(税抜)）(IN)
'*	戻り値			: 表示条件名称
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	
	afGetUriageName = ""
	Select Case vintUriage
	Case 0
		afGetUriageName = "総売上（税込）"
	Case 1
		afGetUriageName = "総売上（税抜）"
	Case 2
		afGetUriageName = "純売上（税込）"
	Case 3
		afGetUriageName = "純売上（税抜）"
	End Select
	
End Function

Function afGetExcludeName(ByVal vstrDayList, ByVal vintLimit)
'************************************************************************
'*	関数名			: Function afGetExcludeName
'*	機能概要		: 除外日リストを元に除外日名称を作成
'*	引数			: ByVal vstrDayList  : 除外日リスト(IN)
'*					: ByVal vintLimit    : 表示する上限日数(10or99を想定)(IN)
'*	戻り値			: 除外日名称
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTmpArray
Dim xTmpDay
Dim xCnt
	
	afGetExcludeName = ""
	If vstrDayList <> "" Then
		xTmpArray = Split(vstrDayList, ",")
		xCnt = 1
		For Each xTmpDay in xTmpArray
			If afGetExcludeName <> "" Then
				afGetExcludeName = afGetExcludeName & ","
			End If
			If xCnt > vintLimit Then
				afGetExcludeName = afGetExcludeName & "その他" & (UBound(xTmpArray) + 1 - vintLimit) & "件"
				Exit For
			End If
			xTmpDay = Mid(xTmpDay, 2, 10)
			afGetExcludeName = afGetExcludeName & Right(xTmpDay, 5) & "(" & WeekDayName(Weekday(CDate(xTmpDay)), True) & ")"
			xCnt = xCnt + 1
		Next
	End If
	If afGetExcludeName = "" Then
		afGetExcludeName = "なし"
	End If
	
End Function


Function afGetPrintableTotalRecord(ByVal vstrTenpoList, ByRef rintShuturyoku)
'************************************************************************
'*	関数名			: Function afGetPrintableTotalRecord
'*	機能概要		: 総合計出力可否判定用の値を取得
'*	引数			: ByVal vstrTenpoList  : 店舗INDEXリスト(IN)
'*					: ByRef rintShuturyoku : 出力内容(IN/OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xValue
	
	afGetPrintableTotalRecord = False
	
	'SQL文
	xStr = "SELECT COUNT(時間帯別売上_名称1) AS 売上基本マスタ設定COUNT"
	xStr = xStr & " FROM"
	xStr = xStr & "(SELECT DISTINCT"
	xStr = xStr & " CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯1.[出力順] IS NULL THEN NULL ELSE 時間帯1.[時間帯名称] END) ELSE (CASE WHEN 時間帯業態1.[出力順] IS NULL THEN NULL ELSE 時間帯業態1.[時間帯名称] END) END AS [時間帯別売上_名称1]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯2.[出力順] IS NULL THEN NULL ELSE 時間帯2.[時間帯名称] END) ELSE (CASE WHEN 時間帯業態2.[出力順] IS NULL THEN NULL ELSE 時間帯業態2.[時間帯名称] END) END AS [時間帯別売上_名称2]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯3.[出力順] IS NULL THEN NULL ELSE 時間帯3.[時間帯名称] END) ELSE (CASE WHEN 時間帯業態3.[出力順] IS NULL THEN NULL ELSE 時間帯業態3.[時間帯名称] END) END AS [時間帯別売上_名称3]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯1.[出力順] IS NULL THEN NULL ELSE 時間帯1.[開始時間] * 60 + 時間帯1.[開始分] END) ELSE (CASE WHEN 時間帯業態1.[出力順] IS NULL THEN NULL ELSE 時間帯業態1.[開始時間] * 60 + 時間帯業態1.[開始分] END) END AS [時間帯別売上_時間開始1]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯2.[出力順] IS NULL THEN NULL ELSE 時間帯2.[開始時間] * 60 + 時間帯2.[開始分] END) ELSE (CASE WHEN 時間帯業態2.[出力順] IS NULL THEN NULL ELSE 時間帯業態2.[開始時間] * 60 + 時間帯業態2.[開始分] END) END AS [時間帯別売上_時間開始2]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯3.[出力順] IS NULL THEN NULL ELSE 時間帯3.[開始時間] * 60 + 時間帯3.[開始分] END) ELSE (CASE WHEN 時間帯業態3.[出力順] IS NULL THEN NULL ELSE 時間帯業態3.[開始時間] * 60 + 時間帯業態3.[開始分] END) END AS [時間帯別売上_時間開始3]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯1.[出力順] IS NULL THEN NULL ELSE 時間帯1.[終了時間] * 60 + 時間帯1.[終了分] END) ELSE (CASE WHEN 時間帯業態1.[出力順] IS NULL THEN NULL ELSE 時間帯業態1.[終了時間] * 60 + 時間帯業態1.[終了分] END) END AS [時間帯別売上_時間終了1]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯2.[出力順] IS NULL THEN NULL ELSE 時間帯2.[終了時間] * 60 + 時間帯2.[終了分] END) ELSE (CASE WHEN 時間帯業態2.[出力順] IS NULL THEN NULL ELSE 時間帯業態2.[終了時間] * 60 + 時間帯業態2.[終了分] END) END AS [時間帯別売上_時間終了2]"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL THEN (CASE WHEN 時間帯3.[出力順] IS NULL THEN NULL ELSE 時間帯3.[終了時間] * 60 + 時間帯3.[終了分] END) ELSE (CASE WHEN 時間帯業態3.[出力順] IS NULL THEN NULL ELSE 時間帯業態3.[終了時間] * 60 + 時間帯業態3.[終了分] END) END AS [時間帯別売上_時間終了3]"
	xStr = xStr & ",ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0)) AS 出力時間区分"
	xStr = xStr & " FROM"
	xStr = xStr & "("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "  ON [M_店舗].[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.店舗CD"
	xStr = xStr & " LEFT JOIN [M_時間帯] AS 時間帯1"
	xStr = xStr & "  ON 時間帯1.[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND 時間帯1.[出力順] = 1"
	xStr = xStr & " LEFT JOIN [M_時間帯] AS 時間帯2"
	xStr = xStr & "  ON 時間帯2.[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND 時間帯2.[出力順] = 2"
	xStr = xStr & " LEFT JOIN [M_時間帯] AS 時間帯3"
	xStr = xStr & "  ON 時間帯3.[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND 時間帯3.[出力順] = 3"
	xStr = xStr & " LEFT JOIN [M_時間帯業態] AS 時間帯業態1"
	xStr = xStr & "  ON 時間帯業態1.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯業態1.[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " AND 時間帯業態1.[出力順] = 1"
	xStr = xStr & " LEFT JOIN [M_時間帯業態] AS 時間帯業態2"
	xStr = xStr & "  ON 時間帯業態2.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯業態2.[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " AND 時間帯業態2.[出力順] = 2"
	xStr = xStr & " LEFT JOIN [M_時間帯業態] AS 時間帯業態3"
	xStr = xStr & "  ON 時間帯業態3.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯業態3.[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " AND 時間帯業態3.[出力順] = 3"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	If vstrTenpoList <> "0" And Left(vstrTenpoList,2) <> "0," Then
		xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
	End If
	xStr = xStr & ") AS 売上基本マスタ設定"
	Call asOutputDebugModeSqlLogTxt("afGetPrintableTotalRecord(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPrintableTotalRecord(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		If CInt(xValue) > 1 Then
			'総合計出力不可
			rintShuturyoku = rintShuturyoku - 2
		End If
	End Select
	
	afGetPrintableTotalRecord = True
	
End Function


'************************************************************************
'*----- ワーク作成の関数
'************************************************************************


Function afInsertWorkLogic(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTouGatsudo, ByVal vintUriage, ByVal vstrTenpoList, ByVal vintShuturyoku, ByVal vstrZennenDayList, ByVal vstrTounenDayList)
'************************************************************************
'*	関数名			: Function afInsertWorkLogic
'*	機能概要		: SVA_売上詳細分析ワークの作成
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vintUriage         : 表示条件（0:総売上(税込)、1:総売上(税抜)、2:純売上(税込)、3:純売上(税抜)）(IN)
'*					: ByVal vstrTouGatsudo     : 対象月度(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vintShuturyoku     : 出力内容（0:店舗明細、1:総合計、2:店舗明細＋総合計）(IN)
'*					: ByVal vstrZennenDayList  : 前年除外日リスト(IN)
'*					: ByVal vstrTounenDayList  : 当年除外日リスト(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xstrJoinSql
Dim xstrKigyoCd_L
Dim xstrKigyoNm_L
Dim xstrKigyoLb_R
Dim xstrKigyoCd_R
Dim xstrKigyoNm_R
Dim xstrTenpoNm

Dim xDateInfoCnt
Dim xDateInfoTbl()
Dim xlngKigyoCd
Dim xstrTounenF
Dim xstrTounenT
Dim xstrZennenF
Dim xstrZennenT

Dim xstrGatsudoName

Dim xIdx
Dim xTimeZoneCount
Dim xIdx2
Dim xRecCnt
Dim xNoData
	
	afInsertWorkLogic = False
	
	'帳票表示設定を取得
	If Not(cfGetBatchParamRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonComType, "TMP_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrKigyoCd_L, xstrKigyoNm_L, xstrKigyoLb_R, xstrKigyoCd_R, xstrKigyoNm_R _
						, xstrTenpoNm, False)) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkLogic(default_Control.asp):帳票表示設定取得エラー(" & err.Description & ")"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	Call asOutputDebugModeLogMessage("afInsertWorkLogic(default_Control.asp):xstrJoinSql=[" & xstrJoinSql & "]")
	
	'日付範囲を取得
	If Not(cfGetDateRangeInfo(vstrExWkCreateDate, xDateInfoTbl, xDateInfoCnt)) Then
		Exit Function
	End If
	
	'月度の日付範囲が混在している場合は企業単位ループ、統一されている場合は1回で処理
	xNoData = True
	For xIdx = 0 To UBound(xDateInfoTbl, 2)
		xlngKigyoCd = CLng(xDateInfoTbl(0,xIdx))
		xstrTounenF = CStr(xDateInfoTbl(1,xIdx))
		xstrTounenT = CStr(xDateInfoTbl(2,xIdx))
		xstrZennenF = CStr(xDateInfoTbl(3,xIdx))
		xstrZennenT = CStr(xDateInfoTbl(4,xIdx))
		
		'月度名称の取得
		If Not(afGetGatsudoName(vstrExWkCreateDate, xlngKigyoCd, 1, vstrTouGatsudo, xstrGatsudoName)) Then
			apstrMessage = MSG_ERR001
			apstrDetail = "afInsertWorkLogic(default_Control.asp):afGetGatsudoName:" & err.Description & "【xlngKigyoCd】" & xlngKigyoCd & "【vstrTouGatsudo】" & vstrTouGatsudo
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		End If
		
		'★一回のSQLでINSERTするには項目的に無理があったのと、
		'★一度に多くの項目をINSERTしたときに性能劣化が発生したため、
		'★ある程度のまとまりごとに登録するように変更
		
		
		'○SVA_売上詳細分析ワークの店舗明細データキー項目登録
		If Not(afInsertWorkTenpoMeisai(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, _
			xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT, _
			xstrKigyoCd_L, xstrKigyoNm_L, xstrKigyoLb_R, xstrKigyoCd_R, xstrKigyoNm_R, xstrTenpoNm, xstrJoinSql, _
			afGetExcludeName(vstrZennenDayList,10), afGetExcludeName(vstrTounenDayList,10), xstrGatsudoName, xRecCnt)) Then
			Exit Function
		End If
		
		If xRecCnt > 0 Then
			xNoData = False
			
			'○SVA_売上詳細分析ワークの店舗明細データにA_日別売上F関連項目を登録
			If Not(afUpdateWorkTenpoMeisai_1(vstrWorkCreateDate, vstrExWkCreateDate, vintUriage, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT)) Then
				Exit Function
			End If
			
			
			'○SVA_売上詳細分析ワークの店舗明細データにA_日別時間売上F関連項目を登録
			If Not(afUpdateWorkTenpoMeisai_2(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT)) Then
				Exit Function
			End If
			
			
			'○SVA_売上詳細分析ワークの店舗明細データにIN・OUT別の関連項目を登録
			If Not(afUpdateWorkTenpoMeisai_3(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT)) Then
				Exit Function
			End If
			
			
			'○SVA_売上詳細分析ワークの店舗明細データに曜日別INの関連項目を登録
			If Not(afUpdateWorkTenpoMeisai_4(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT)) Then
				Exit Function
			End If
			
			
			'○SVA_売上詳細分析ワークの店舗明細データに曜日別OUTの関連項目を登録
			If Not(afUpdateWorkTenpoMeisai_5(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT)) Then
				Exit Function
			End If
			
			
			'○SVA_売上詳細分析ワークの店舗明細データに平均売上金額とA_日別時間売上F関連項目を登録
			If Not(afUpdateWorkTenpoMeisai_6(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT)) Then
				Exit Function
			End If
			
			'○時間帯の定義数を取得する
			If Not(afGetTimeZoneCount(vstrWorkCreateDate, xlngKigyoCd, xTimeZoneCount)) Then
				Exit Function
			End If
			
			'時間帯1～3
			For xIdx2 = 1 To xTimeZoneCount
				'○SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別でA_日別時間売上Fの関連項目を登録
				If Not(afUpdateWorkTenpoMeisaiTimeZone_1(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT, xIdx2)) Then
					Exit Function
				End If
				
				
				'○SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別で時間帯別（IN）・時間帯別（OUT）の関連項目を登録
				If Not(afUpdateWorkTenpoMeisaiTimeZone_2(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT, xIdx2)) Then
					Exit Function
				End If
				
				
				'○SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別で曜日別時間帯別の関連項目を登録
				If Not(afUpdateWorkTenpoMeisaiTimeZone_3(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT, xIdx2)) Then
					Exit Function
				End If
				
				
				'○SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別で数量時間帯項目を登録
				If Not(afUpdateWorkTenpoMeisaiTimeZone_4(vstrWorkCreateDate, vstrExWkCreateDate, vstrTenpoList, xlngKigyoCd, xstrTounenF, xstrTounenT, xstrZennenF, xstrZennenT, xIdx2)) Then
					Exit Function
				End If
			Next
		End If
	Next
	
	If xNoData Then
		'データなし
		apstrMessage = MSG_INF007
		apstrDetail = "afInsertWorkLogic(default_Control.asp):INSERT:NODATA"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'○総合計の計算処理（※売上金額・客数・数量の積み上げを単価や比率の算出より先に行う）
	If vintShuturyoku > 0 Then
		If Not(afInsertTotal(vstrWorkCreateDate)) Then
			Exit Function
		End If
		If vintShuturyoku = 1 Then
			'総合計以外を削除
			If Not(afDeleteTenpoMeisai(vstrWorkCreateDate)) Then
				Exit Function
			End If
		End If
	End If
	
	
	'○売上金額÷1000/客単価の計算/テイクアウト比率の計算/平均皿数の計算/平均皿単価の計算
	If Not(afUpdateWorkTanka(vstrWorkCreateDate)) Then
		Exit Function
	End If
	
	'○差/前年比の計算
	If Not(afUpdateWorkDiffAndZennenRate(vstrWorkCreateDate)) Then
		Exit Function
	End If
	
	afInsertWorkLogic = True
	
End Function

Function cfGetDateRangeInfo(ByVal vstrExWkCreateDate, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function cfGetDateRangeInfo
'*	機能概要		: 日付範囲を取得
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByRef rListTbl : リストデータ(OUT)
'*					: ByRef rListCnt : 検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	
	cfGetDateRangeInfo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 当年.企業CD"
	xStr = xStr & ",当年日F"
	xStr = xStr & ",当年日T"
	xStr = xStr & ",前年日F"
	xStr = xStr & ",前年日T"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " 企業CD"
	xStr = xStr & ",MIN(年月日) AS 当年日F"
	xStr = xStr & ",MAX(年月日) AS 当年日T"
	xStr = xStr & " FROM [WTA_売上詳細分析_対象日]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND [当年前年区分] = 1"
	xStr = xStr & " AND [対象日区分] = 1"
	xStr = xStr & " GROUP BY [企業CD]"
	xStr = xStr & ") AS 当年"
	xStr = xStr & " INNER JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [企業CD]"
	xStr = xStr & ",MIN(年月日) AS 前年日F"
	xStr = xStr & ",MAX(年月日) AS 前年日T"
	xStr = xStr & " FROM [WTA_売上詳細分析_対象日]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND [当年前年区分] = 0"
	xStr = xStr & " AND [対象日区分] = 1"
	xStr = xStr & " GROUP BY [企業CD]"
	xStr = xStr & ") AS 前年"
	xStr = xStr & " ON 前年.企業CD = 当年.企業CD"
	Call asOutputDebugModeSqlLogTxt("cfGetDateRangeInfo(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "cfGetDateRangeInfo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	cfGetDateRangeInfo = True
	
End Function


Function afInsertWorkTenpoMeisai(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT, _
	ByVal vstrKigyoCd_L, ByVal vstrKigyoNm_L, ByVal vstrKigyoLb_R, ByVal vstrKigyoCd_R, ByVal vstrKigyoNm_R, ByVal vstrTenpoNm, ByVal vstrJoinSql, _
	ByVal vstrZennenExcludeName, ByVal vstrTounenExcludeName, ByVal vstrGatsudoName, ByRef rRecCnt)
'************************************************************************
'*	関数名			: Function afInsertWorkTenpoMeisai
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データキー項目登録処理
'*	引数			: ByVal vstrWorkCreateDate    : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate    : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList         : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd           : 企業CD(ループ用)(IN)
'*					: ByVal vstrTounenF           : 当年開始日(IN)
'*					: ByVal vstrTounenT           : 当年終了日(IN)
'*					: ByVal vstrZennenF           : 前年開始日(IN)
'*					: ByVal vstrZennenT           : 前年終了日(IN)
'*					: ByVal vstrKigyoCd_L         : 企業Lコード(IN)
'*					: ByVal vstrKigyoNm_L         : 企業L名称(IN)
'*					: ByVal vstrKigyoLb_R         : 企業Rラベル(IN)
'*					: ByVal vstrKigyoCd_R         : 企業Rコード(IN)
'*					: ByVal vstrKigyoNm_R         : 企業R名称(IN)
'*					: ByVal vstrTenpoNm           : 店舗名称(IN)
'*					: ByVal vstrJoinSql           : 結合用SQL(IN)
'*					: ByVal vstrZennenExcludeName : 前年除外日名称(IN)
'*					: ByVal vstrTounenExcludeName : 当年除外日名称(IN)
'*					: ByVal vstrGatsudoName       : 月度名称(IN)
'*					: ByRef rRecCnt : 登録件数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	
	afInsertWorkTenpoMeisai = False
	
	'SQL文
	xStr = "INSERT INTO [SVA_売上詳細分析] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[企業Lコード]"
	xStr = xStr & ",[企業L名称]"
	xStr = xStr & ",[企業Rラベル]"
	xStr = xStr & ",[企業Rコード]"
	xStr = xStr & ",[企業R名称]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[前年除外日]"
	xStr = xStr & ",[当年除外日]"
	xStr = xStr & ",[対象月度]"
	xStr = xStr & ",[時間帯1]"
	xStr = xStr & ",[時間帯2]"
	xStr = xStr & ",[時間帯3]"
	xStr = xStr & ",[前年営業日数平日]"
	xStr = xStr & ",[前年営業日数土]"
	xStr = xStr & ",[前年営業日数日祝]"
	xStr = xStr & ",[前年営業日数合計]"
	xStr = xStr & ",[当年営業日数平日]"
	xStr = xStr & ",[当年営業日数土]"
	xStr = xStr & ",[当年営業日数日祝]"
	xStr = xStr & ",[当年営業日数合計]"
	xStr = xStr & ",[時間開始1]"
	xStr = xStr & ",[時間終了1]"
	xStr = xStr & ",[時間開始2]"
	xStr = xStr & ",[時間終了2]"
	xStr = xStr & ",[時間開始3]"
	xStr = xStr & ",[時間終了3]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & vstrWorkCreateDate & "' AS 作成日時"
	xStr = xStr & ",TMP_店舗.企業CD"
	xStr = xStr & ",TMP_店舗.店舗CD"
	xStr = xStr & "," & vstrKigyoCd_L & " AS 企業Lコード"
	xStr = xStr & "," & vstrKigyoNm_L & " AS 企業L名称"
	xStr = xStr & "," & vstrKigyoLb_R & " AS 企業Rラベル"
	xStr = xStr & "," & vstrKigyoCd_R & " AS 企業Rコード"
	xStr = xStr & "," & vstrKigyoNm_R & " AS 企業R名称"
	xStr = xStr & "," & vstrTenpoNm & " AS 店舗名称"
	xStr = xStr & ",'" & vstrZennenExcludeName & "' AS 前年除外日"
	xStr = xStr & ",'" & vstrTounenExcludeName & "' AS 当年除外日"
	xStr = xStr & ",'" & vstrGatsudoName & "' AS 対象月度"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯1.[出力順] IS NULL THEN NULL ELSE 時間帯1.[時間帯名称] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態1.[出力順] IS NULL THEN NULL ELSE 時間帯業態1.[時間帯名称] END)"
	xStr = xStr & " END AS 時間帯1"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯2.[出力順] IS NULL THEN NULL ELSE 時間帯2.[時間帯名称] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態2.[出力順] IS NULL THEN NULL ELSE 時間帯業態2.[時間帯名称] END)"
	xStr = xStr & " END AS 時間帯2"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯3.[出力順] IS NULL THEN NULL ELSE 時間帯3.[時間帯名称] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態3.[出力順] IS NULL THEN NULL ELSE 時間帯業態3.[時間帯名称] END)"
	xStr = xStr & " END AS 時間帯3"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 前年平日"
	xStr = xStr & " WHERE 前年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年平日.[当年前年区分] = 0"
	xStr = xStr & " AND 前年平日.[対象日区分] = 1"
	xStr = xStr & " AND 前年平日.[休日区分] = 0"
	xStr = xStr & ") AS 前年営業日数平日"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 前年土曜"
	xStr = xStr & " WHERE 前年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年土曜.[当年前年区分] = 0"
	xStr = xStr & " AND 前年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 前年土曜.[休日区分] = 1"
	xStr = xStr & ") AS 前年営業日数土"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 前年日祝"
	xStr = xStr & " WHERE 前年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年日祝.[当年前年区分] = 0"
	xStr = xStr & " AND 前年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 前年日祝.[休日区分] = 2"
	xStr = xStr & ") AS 前年営業日数日祝"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & ") AS 前年営業日数合計"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 当年平日"
	xStr = xStr & " WHERE 当年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年平日.[当年前年区分] = 1"
	xStr = xStr & " AND 当年平日.[対象日区分] = 1"
	xStr = xStr & " AND 当年平日.[休日区分] = 0"
	xStr = xStr & ") AS 当年営業日数平日"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 当年土曜"
	xStr = xStr & " WHERE 当年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年土曜.[当年前年区分] = 1"
	xStr = xStr & " AND 当年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 当年土曜.[休日区分] = 1"
	xStr = xStr & ") AS 当年営業日数土"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 当年日祝"
	xStr = xStr & " WHERE 当年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年日祝.[当年前年区分] = 1"
	xStr = xStr & " AND 当年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 当年日祝.[休日区分] = 2"
	xStr = xStr & ") AS 当年営業日数日祝"
	xStr = xStr & ",(SELECT COUNT([年月日]) AS 日数 FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & ") AS 当年営業日数合計"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯1.[出力順] IS NULL THEN NULL ELSE 時間帯1.[開始時間] * 60 + 時間帯1.[開始分] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態1.[出力順] IS NULL THEN NULL ELSE 時間帯業態1.[開始時間] * 60 + 時間帯業態1.[開始分] END)"
	xStr = xStr & " END AS 時間開始1"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯1.[出力順] IS NULL THEN NULL ELSE 時間帯1.[終了時間] * 60 + 時間帯1.[終了分] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態1.[出力順] IS NULL THEN NULL ELSE 時間帯業態1.[終了時間] * 60 + 時間帯業態1.[終了分] END)"
	xStr = xStr & " END AS 時間終了1"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯2.[出力順] IS NULL THEN NULL ELSE 時間帯2.[開始時間] * 60 + 時間帯2.[開始分] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態2.[出力順] IS NULL THEN NULL ELSE 時間帯業態2.[開始時間] * 60 + 時間帯業態2.[開始分] END)"
	xStr = xStr & " END AS 時間開始2"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯2.[出力順] IS NULL THEN NULL ELSE 時間帯2.[終了時間] * 60 + 時間帯2.[終了分] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態2.[出力順] IS NULL THEN NULL ELSE 時間帯業態2.[終了時間] * 60 + 時間帯業態2.[終了分] END)"
	xStr = xStr & " END AS 時間終了2"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯3.[出力順] IS NULL THEN NULL ELSE 時間帯3.[開始時間] * 60 + 時間帯3.[開始分] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態3.[出力順] IS NULL THEN NULL ELSE 時間帯業態3.[開始時間] * 60 + 時間帯業態3.[開始分] END)"
	xStr = xStr & " END AS 時間開始3"
	xStr = xStr & ",CASE WHEN 時間帯業態1.[出力順] IS NULL"
	xStr = xStr & " THEN (CASE WHEN 時間帯3.[出力順] IS NULL THEN NULL ELSE 時間帯3.[終了時間] * 60 + 時間帯3.[終了分] END)"
	xStr = xStr & " ELSE (CASE WHEN 時間帯業態3.[出力順] IS NULL THEN NULL ELSE 時間帯業態3.[終了時間] * 60 + 時間帯業態3.[終了分] END)"
	xStr = xStr & " END AS 時間終了3"
	'FROM句
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT 企業CD,店舗CD FROM "
	xStr = xStr & "("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " WHERE TMP_店舗.企業CD = " & vlngKigyoCd
		If apblnIsTenpo Then
			xStr = xStr & " AND TMP_店舗.店舗CD = " & apstrLogonTenpoCd
		Else
			If vstrTenpoList <> "0" And Left(vstrTenpoList,2) <> "0," Then
				xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
			End IF
		End If
	Else
		If apblnIsTenpo Then
			xStr = xStr & " WHERE TMP_店舗.店舗CD = " & apstrLogonTenpoCd
		Else
			If vstrTenpoList <> "0" And Left(vstrTenpoList,2) <> "0," Then
				xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
			End IF
		End If
	End If
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.店舗CD"
	xStr = xStr & " LEFT JOIN [M_時間帯] AS 時間帯1"
	xStr = xStr & "  ON 時間帯1.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯1.[出力順] = 1"
	xStr = xStr & " LEFT JOIN [M_時間帯] AS 時間帯2"
	xStr = xStr & "  ON 時間帯2.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯2.[出力順] = 2"
	xStr = xStr & " LEFT JOIN [M_時間帯] AS 時間帯3"
	xStr = xStr & "  ON 時間帯3.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯3.[出力順] = 3"
	xStr = xStr & " LEFT JOIN [M_時間帯業態] AS 時間帯業態1"
	xStr = xStr & "  ON 時間帯業態1.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯業態1.[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " AND 時間帯業態1.[出力順] = 1"
	xStr = xStr & " LEFT JOIN [M_時間帯業態] AS 時間帯業態2"
	xStr = xStr & "  ON 時間帯業態2.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯業態2.[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " AND 時間帯業態2.[出力順] = 2"
	xStr = xStr & " LEFT JOIN [M_時間帯業態] AS 時間帯業態3"
	xStr = xStr & "  ON 時間帯業態3.[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND 時間帯業態3.[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " AND 時間帯業態3.[出力順] = 3"
	xStr = xStr & " " & vstrJoinSql
	'対象月度範囲、または前年月度範囲にA_日別売上Fのレコードがある店舗のみを登録対象とする
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE A_日別売上F.[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND A_日別売上F.[店舗CD] = TMP_店舗.店舗CD"
	xStr = xStr & " AND A_日別売上F.[売上日] BETWEEN '" & vstrTounenF & "' AND '" & vstrTounenT & "'"
	xStr = xStr & ")"
	xStr = xStr & " OR EXISTS "
	xStr = xStr & "(SELECT * FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE A_日別売上F.[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND A_日別売上F.[店舗CD] = TMP_店舗.店舗CD"
	xStr = xStr & " AND A_日別売上F.[売上日] BETWEEN '" & vstrZennenF & "' AND '" & vstrZennenT & "'"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkTenpoMeisai(default_Control.asp):", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'INSERT実行
	objConn.execute xStr, rRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkTenpoMeisai(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkTenpoMeisai = True
	
End Function


Function afUpdateWorkTenpoMeisai_1(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vintUriage, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisai_1
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データにA_日別売上F関連項目項目を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vintUriage         : 表示条件（0:総売上(税込)、1:総売上(税抜)、2:純売上(税込)、3:純売上(税抜)）(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisai_1 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年売上金額] = ISNULL(TMP.前年売上金額,0)"
	xStr = xStr & ",[前年客数] = ISNULL(TMP.前年客数,0)"
	xStr = xStr & ",[当年売上金額] = ISNULL(TMP.当年売上金額,0)"
	xStr = xStr & ",[当年客数] = ISNULL(TMP.当年客数,0)"
	xStr = xStr & ",[前年売上金額平日] = ISNULL(TMP.前年売上金額平日,0)"
	xStr = xStr & ",[前年売上金額土] = ISNULL(TMP.前年売上金額土,0)"
	xStr = xStr & ",[前年売上金額日祝] = ISNULL(TMP.前年売上金額日祝,0)"
	xStr = xStr & ",[前年客数平日] = ISNULL(TMP.前年客数平日,0)"
	xStr = xStr & ",[前年客数土] = ISNULL(TMP.前年客数土,0)"
	xStr = xStr & ",[前年客数日祝] = ISNULL(TMP.前年客数日祝,0)"
	xStr = xStr & ",[当年売上金額平日] = ISNULL(TMP.当年売上金額平日,0)"
	xStr = xStr & ",[当年売上金額土] = ISNULL(TMP.当年売上金額土,0)"
	xStr = xStr & ",[当年売上金額日祝] = ISNULL(TMP.当年売上金額日祝,0)"
	xStr = xStr & ",[当年客数平日] = ISNULL(TMP.当年客数平日,0)"
	xStr = xStr & ",[当年客数土] = ISNULL(TMP.当年客数土,0)"
	xStr = xStr & ",[当年客数日祝] = ISNULL(TMP.当年客数日祝,0)"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",前年売上.売上金額 AS 前年売上金額"
	xStr = xStr & ",前年売上.客数 AS 前年客数"
	xStr = xStr & ",当年売上.売上金額 AS 当年売上金額"
	xStr = xStr & ",当年売上.客数 AS 当年客数"
	xStr = xStr & ",前年平日売上.売上金額 AS 前年売上金額平日"
	xStr = xStr & ",前年土曜売上.売上金額 AS 前年売上金額土"
	xStr = xStr & ",前年日祝売上.売上金額 AS 前年売上金額日祝"
	xStr = xStr & ",前年平日売上.客数 AS 前年客数平日"
	xStr = xStr & ",前年土曜売上.客数 AS 前年客数土"
	xStr = xStr & ",前年日祝売上.客数 AS 前年客数日祝"
	xStr = xStr & ",当年平日売上.売上金額 AS 当年売上金額平日"
	xStr = xStr & ",当年土曜売上.売上金額 AS 当年売上金額土"
	xStr = xStr & ",当年日祝売上.売上金額 AS 当年売上金額日祝"
	xStr = xStr & ",当年平日売上.客数 AS 当年客数平日"
	xStr = xStr & ",当年土曜売上.客数 AS 当年客数土"
	xStr = xStr & ",当年日祝売上.客数 AS 当年客数日祝"
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	'◎標準→当年売上・前年売上
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 当年売上"
	xStr = xStr & "  ON 当年売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 前年売上"
	xStr = xStr & "  ON 前年売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	'◎曜日別→当年平日売上・当年土曜売上・当年日祝売上・前年平日売上・前年土曜売上・前年日祝売上
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年平日"
	xStr = xStr & " WHERE 当年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年平日.[当年前年区分] = 1"
	xStr = xStr & " AND 当年平日.[休日区分] = 0"
	xStr = xStr & " AND 当年平日.[対象日区分] = 1"
	xStr = xStr & " AND 当年平日.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 当年平日売上"
	xStr = xStr & "  ON 当年平日売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年平日売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年土曜"
	xStr = xStr & " WHERE 当年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年土曜.[当年前年区分] = 1"
	xStr = xStr & " AND 当年土曜.[休日区分] = 1"
	xStr = xStr & " AND 当年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 当年土曜.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 当年土曜売上"
	xStr = xStr & "  ON 当年土曜売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年土曜売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年日祝"
	xStr = xStr & " WHERE 当年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年日祝.[当年前年区分] = 1"
	xStr = xStr & " AND 当年日祝.[休日区分] = 2"
	xStr = xStr & " AND 当年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 当年日祝.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 当年日祝売上"
	xStr = xStr & "  ON 当年日祝売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年日祝売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年平日"
	xStr = xStr & " WHERE 前年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年平日.[当年前年区分] = 0"
	xStr = xStr & " AND 前年平日.[休日区分] = 0"
	xStr = xStr & " AND 前年平日.[対象日区分] = 1"
	xStr = xStr & " AND 前年平日.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 前年平日売上"
	xStr = xStr & "  ON 前年平日売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年平日売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年土曜"
	xStr = xStr & " WHERE 前年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年土曜.[当年前年区分] = 0"
	xStr = xStr & " AND 前年土曜.[休日区分] = 1"
	xStr = xStr & " AND 前年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 前年土曜.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 前年土曜売上"
	xStr = xStr & "  ON 前年土曜売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年土曜売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	Select Case vintUriage
	Case 0	'総売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.総売上+A_日別売上F.消費税) AS 売上金額"
	Case 1	'総売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.総売上) AS 売上金額"
	Case 2	'純売上(税込)
		xStr = xStr & ",SUM(A_日別売上F.純売上+A_日別売上F.消費税) AS 売上金額"
	Case 3	'純売上(税抜)
		xStr = xStr & ",SUM(A_日別売上F.純売上) AS 売上金額"
	End Select
	xStr = xStr & ",SUM(A_日別売上F.客数) AS 客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年日祝"
	xStr = xStr & " WHERE 前年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年日祝.[当年前年区分] = 0"
	xStr = xStr & " AND 前年日祝.[休日区分] = 2"
	xStr = xStr & " AND 前年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 前年日祝.[年月日] = A_日別売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別売上F.企業CD"
	xStr = xStr & ",A_日別売上F.店舗CD"
	xStr = xStr & ") AS 前年日祝売上"
	xStr = xStr & "  ON 前年日祝売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年日祝売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisai_1(default_Control.asp):", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisai_1(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisai_1 = True
	
End Function


Function afUpdateWorkTenpoMeisai_2(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisai_2
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データにA_日別時間売上F関連項目を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisai_2 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年時間売上金額] = ISNULL(TMP.前年時間売上金額,0)"
	xStr = xStr & ",[当年時間売上金額] = ISNULL(TMP.当年時間売上金額,0)"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年時間売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年時間売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年時間売上金額"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年時間売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年時間売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年時間売上金額"
	'◎テイクアウト比率の分母→当年時間売上・前年時間売上
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 当年時間売上"
	xStr = xStr & "  ON 当年時間売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年時間売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 前年時間売上"
	xStr = xStr & "  ON 前年時間売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年時間売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisai_2(default_Control.asp):", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisai_2(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisai_2 = True
	
End Function


Function afUpdateWorkTenpoMeisai_3(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisai_3
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データにIN・OUT別の関連項目(A_日別INOUT時間売上F)を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisai_3 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年売上金額IN] = ISNULL(TMP.前年売上金額IN,0)"
	xStr = xStr & ",[前年売上金額OUT] = ISNULL(TMP.前年売上金額OUT,0)"
	xStr = xStr & ",[前年客数IN] = ISNULL(TMP.前年客数IN,0)"
	xStr = xStr & ",[前年客数OUT] = ISNULL(TMP.前年客数OUT,0)"
	xStr = xStr & ",[当年売上金額IN] = ISNULL(TMP.当年売上金額IN,0)"
	xStr = xStr & ",[当年売上金額OUT] = ISNULL(TMP.当年売上金額OUT,0)"
	xStr = xStr & ",[当年客数IN] = ISNULL(TMP.当年客数IN,0)"
	xStr = xStr & ",[当年客数OUT] = ISNULL(TMP.当年客数OUT,0)"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN時間売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年IN時間売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年売上金額IN"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN時間売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年IN時間売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年客数IN"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT時間売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年OUT時間売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年売上金額OUT"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT時間売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年OUT時間売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年客数OUT"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN時間売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年IN時間売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年売上金額IN"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN時間売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年IN時間売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年客数IN"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT時間売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年OUT時間売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年売上金額OUT"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT時間売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年OUT時間売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年客数OUT"
	'◎IN・OUT別→当年IN時間売上・当年OUT時間売上・前年IN時間売上・前年OUT時間売上
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年IN時間売上"
	xStr = xStr & "  ON 当年IN時間売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年IN時間売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年OUT時間売上"
	xStr = xStr & "  ON 当年OUT時間売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年OUT時間売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年IN時間売上"
	xStr = xStr & "  ON 前年IN時間売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年IN時間売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年OUT時間売上"
	xStr = xStr & "  ON 前年OUT時間売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年OUT時間売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisai_3(default_Control.asp):", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisai_3(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisai_3 = True
	
End Function


Function afUpdateWorkTenpoMeisai_4(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisai_4
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データに曜日別INの関連項目(A_日別INOUT時間売上F)を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisai_4 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年IN売上金額平日] = ISNULL(TMP.前年IN売上金額平日,0)"
	xStr = xStr & ",[前年IN売上金額土] = ISNULL(TMP.前年IN売上金額土,0)"
	xStr = xStr & ",[前年IN売上金額日祝] = ISNULL(TMP.前年IN売上金額日祝,0)"
	xStr = xStr & ",[前年IN客数平日] = ISNULL(TMP.前年IN客数平日,0)"
	xStr = xStr & ",[前年IN客数土] = ISNULL(TMP.前年IN客数土,0)"
	xStr = xStr & ",[前年IN客数日祝] = ISNULL(TMP.前年IN客数日祝,0)"
	xStr = xStr & ",[当年IN売上金額平日] = ISNULL(TMP.当年IN売上金額平日,0)"
	xStr = xStr & ",[当年IN売上金額土] = ISNULL(TMP.当年IN売上金額土,0)"
	xStr = xStr & ",[当年IN売上金額日祝] = ISNULL(TMP.当年IN売上金額日祝,0)"
	xStr = xStr & ",[当年IN客数平日] = ISNULL(TMP.当年IN客数平日,0)"
	xStr = xStr & ",[当年IN客数土] = ISNULL(TMP.当年IN客数土,0)"
	xStr = xStr & ",[当年IN客数日祝] = ISNULL(TMP.当年IN客数日祝,0)"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN平日売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年IN平日売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年IN売上金額平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN平日売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年IN平日売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年IN客数平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN土曜売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年IN土曜売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年IN売上金額土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN土曜売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年IN土曜売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年IN客数土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN日祝売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年IN日祝売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年IN売上金額日祝"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN日祝売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年IN日祝売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年IN客数日祝"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN平日売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年IN平日売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年IN売上金額平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN平日売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年IN平日売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年IN客数平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN土曜売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年IN土曜売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年IN売上金額土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN土曜売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年IN土曜売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年IN客数土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN日祝売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年IN日祝売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年IN売上金額日祝"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN日祝売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年IN日祝売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年IN客数日祝"
	'◎曜日別IN→当年IN平日売上・当年IN土曜売上・当年IN日祝売上・前年IN平日売上・前年IN土曜売上・前年IN日祝売上
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年平日"
	xStr = xStr & " WHERE 当年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年平日.[当年前年区分] = 1"
	xStr = xStr & " AND 当年平日.[休日区分] = 0"
	xStr = xStr & " AND 当年平日.[対象日区分] = 1"
	xStr = xStr & " AND 当年平日.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年IN平日売上"
	xStr = xStr & "  ON 当年IN平日売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年IN平日売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年土曜"
	xStr = xStr & " WHERE 当年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年土曜.[当年前年区分] = 1"
	xStr = xStr & " AND 当年土曜.[休日区分] = 1"
	xStr = xStr & " AND 当年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 当年土曜.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年IN土曜売上"
	xStr = xStr & "  ON 当年IN土曜売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年IN土曜売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年日祝"
	xStr = xStr & " WHERE 当年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年日祝.[当年前年区分] = 1"
	xStr = xStr & " AND 当年日祝.[休日区分] = 2"
	xStr = xStr & " AND 当年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 当年日祝.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年IN日祝売上"
	xStr = xStr & "  ON 当年IN日祝売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年IN日祝売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年平日"
	xStr = xStr & " WHERE 前年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年平日.[当年前年区分] = 0"
	xStr = xStr & " AND 前年平日.[休日区分] = 0"
	xStr = xStr & " AND 前年平日.[対象日区分] = 1"
	xStr = xStr & " AND 前年平日.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年IN平日売上"
	xStr = xStr & "  ON 前年IN平日売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年IN平日売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年土曜"
	xStr = xStr & " WHERE 前年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年土曜.[当年前年区分] = 0"
	xStr = xStr & " AND 前年土曜.[休日区分] = 1"
	xStr = xStr & " AND 前年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 前年土曜.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年IN土曜売上"
	xStr = xStr & "  ON 前年IN土曜売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年IN土曜売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年日祝"
	xStr = xStr & " WHERE 前年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年日祝.[当年前年区分] = 0"
	xStr = xStr & " AND 前年日祝.[休日区分] = 2"
	xStr = xStr & " AND 前年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 前年日祝.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年IN日祝売上"
	xStr = xStr & "  ON 前年IN日祝売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年IN日祝売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisai_4(default_Control.asp):", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisai_4(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisai_4 = True
	
End Function


Function afUpdateWorkTenpoMeisai_5(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisai_5
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データに曜日別OUTの関連項目(A_日別INOUT時間売上F)を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisai_5 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年OUT売上金額平日] = ISNULL(TMP.前年OUT売上金額平日,0)"
	xStr = xStr & ",[前年OUT売上金額土] = ISNULL(TMP.前年OUT売上金額土,0)"
	xStr = xStr & ",[前年OUT売上金額日祝] = ISNULL(TMP.前年OUT売上金額日祝,0)"
	xStr = xStr & ",[前年OUT客数平日] = ISNULL(TMP.前年OUT客数平日,0)"
	xStr = xStr & ",[前年OUT客数土] = ISNULL(TMP.前年OUT客数土,0)"
	xStr = xStr & ",[前年OUT客数日祝] = ISNULL(TMP.前年OUT客数日祝,0)"
	xStr = xStr & ",[当年OUT売上金額平日] = ISNULL(TMP.当年OUT売上金額平日,0)"
	xStr = xStr & ",[当年OUT売上金額土] = ISNULL(TMP.当年OUT売上金額土,0)"
	xStr = xStr & ",[当年OUT売上金額日祝] = ISNULL(TMP.当年OUT売上金額日祝,0)"
	xStr = xStr & ",[当年OUT客数平日] = ISNULL(TMP.当年OUT客数平日,0)"
	xStr = xStr & ",[当年OUT客数土] = ISNULL(TMP.当年OUT客数土,0)"
	xStr = xStr & ",[当年OUT客数日祝] = ISNULL(TMP.当年OUT客数日祝,0)"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT平日売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年OUT平日売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年OUT売上金額平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT平日売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年OUT平日売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年OUT客数平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT土曜売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年OUT土曜売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年OUT売上金額土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT土曜売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年OUT土曜売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年OUT客数土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT日祝売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年OUT日祝売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年OUT売上金額日祝"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT日祝売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年OUT日祝売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年OUT客数日祝"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT平日売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年OUT平日売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年OUT売上金額平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT平日売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年OUT平日売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年OUT客数平日"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT土曜売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年OUT土曜売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年OUT売上金額土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT土曜売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年OUT土曜売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年OUT客数土"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT日祝売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年OUT日祝売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年OUT売上金額日祝"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT日祝売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年OUT日祝売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年OUT客数日祝"
	'◎曜日別OUT→当年OUT平日売上・当年OUT土曜売上・当年OUT日祝売上・前年OUT平日売上・前年OUT土曜売上・前年OUT日祝売上
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年平日"
	xStr = xStr & " WHERE 当年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年平日.[当年前年区分] = 1"
	xStr = xStr & " AND 当年平日.[休日区分] = 0"
	xStr = xStr & " AND 当年平日.[対象日区分] = 1"
	xStr = xStr & " AND 当年平日.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年OUT平日売上"
	xStr = xStr & "  ON 当年OUT平日売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年OUT平日売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年土曜"
	xStr = xStr & " WHERE 当年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年土曜.[当年前年区分] = 1"
	xStr = xStr & " AND 当年土曜.[休日区分] = 1"
	xStr = xStr & " AND 当年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 当年土曜.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年OUT土曜売上"
	xStr = xStr & "  ON 当年OUT土曜売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年OUT土曜売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年日祝"
	xStr = xStr & " WHERE 当年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年日祝.[当年前年区分] = 1"
	xStr = xStr & " AND 当年日祝.[休日区分] = 2"
	xStr = xStr & " AND 当年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 当年日祝.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年OUT日祝売上"
	xStr = xStr & "  ON 当年OUT日祝売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年OUT日祝売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年平日"
	xStr = xStr & " WHERE 前年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年平日.[当年前年区分] = 0"
	xStr = xStr & " AND 前年平日.[休日区分] = 0"
	xStr = xStr & " AND 前年平日.[対象日区分] = 1"
	xStr = xStr & " AND 前年平日.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年OUT平日売上"
	xStr = xStr & "  ON 前年OUT平日売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年OUT平日売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年土曜"
	xStr = xStr & " WHERE 前年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年土曜.[当年前年区分] = 0"
	xStr = xStr & " AND 前年土曜.[休日区分] = 1"
	xStr = xStr & " AND 前年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 前年土曜.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年OUT土曜売上"
	xStr = xStr & "  ON 前年OUT土曜売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年OUT土曜売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年日祝"
	xStr = xStr & " WHERE 前年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年日祝.[当年前年区分] = 0"
	xStr = xStr & " AND 前年日祝.[休日区分] = 2"
	xStr = xStr & " AND 前年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 前年日祝.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年OUT日祝売上"
	xStr = xStr & "  ON 前年OUT日祝売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年OUT日祝売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisai_5(default_Control.asp):", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisai_5(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisai_5 = True
	
End Function


Function afUpdateWorkTenpoMeisai_6(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisai_6
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データに平均売上金額とA_日別INOUT時間別ﾒﾆｭｰF関連項目を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisai_6 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年平均売上金額平日] = CASE WHEN ISNULL(前年営業日数平日,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年売上金額平日/前年営業日数平日/1000,0),0) END"
	xStr = xStr & ",[前年平均売上金額土] = CASE WHEN ISNULL(前年営業日数土,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年売上金額土/前年営業日数土/1000,0),0) END"
	xStr = xStr & ",[前年平均売上金額日祝] = CASE WHEN ISNULL(前年営業日数日祝,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年売上金額日祝/前年営業日数日祝/1000,0),0) END"
	xStr = xStr & ",[前年IN平均売上金額平日] = CASE WHEN ISNULL(前年営業日数平日,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年IN売上金額平日/前年営業日数平日/1000,0),0) END"
	xStr = xStr & ",[前年IN平均売上金額土] = CASE WHEN ISNULL(前年営業日数土,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年IN売上金額土/前年営業日数土/1000,0),0) END"
	xStr = xStr & ",[前年IN平均売上金額日祝] = CASE WHEN ISNULL(前年営業日数日祝,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年IN売上金額日祝/前年営業日数日祝/1000,0),0) END"
	xStr = xStr & ",[前年OUT平均売上金額平日] = CASE WHEN ISNULL(前年営業日数平日,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年OUT売上金額平日/前年営業日数平日/1000,0),0) END"
	xStr = xStr & ",[前年OUT平均売上金額土] = CASE WHEN ISNULL(前年営業日数土,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年OUT売上金額土/前年営業日数土/1000,0),0) END"
	xStr = xStr & ",[前年OUT平均売上金額日祝] = CASE WHEN ISNULL(前年営業日数日祝,0) = 0 THEN 0 ELSE ISNULL(ROUND(前年OUT売上金額日祝/前年営業日数日祝/1000,0),0) END"
	xStr = xStr & ",[当年平均売上金額平日] = CASE WHEN ISNULL(当年営業日数平日,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年売上金額平日/当年営業日数平日/1000,0),0) END"
	xStr = xStr & ",[当年平均売上金額土] = CASE WHEN ISNULL(当年営業日数土,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年売上金額土/当年営業日数土/1000,0),0) END"
	xStr = xStr & ",[当年平均売上金額日祝] = CASE WHEN ISNULL(当年営業日数日祝,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年売上金額日祝/当年営業日数日祝/1000,0),0) END"
	xStr = xStr & ",[当年IN平均売上金額平日] = CASE WHEN ISNULL(当年営業日数平日,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年IN売上金額平日/当年営業日数平日/1000,0),0) END"
	xStr = xStr & ",[当年IN平均売上金額土] = CASE WHEN ISNULL(当年営業日数土,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年IN売上金額土/当年営業日数土/1000,0),0) END"
	xStr = xStr & ",[当年IN平均売上金額日祝] = CASE WHEN ISNULL(当年営業日数日祝,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年IN売上金額日祝/当年営業日数日祝/1000,0),0) END"
	xStr = xStr & ",[当年OUT平均売上金額平日] = CASE WHEN ISNULL(当年営業日数平日,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年OUT売上金額平日/当年営業日数平日/1000,0),0) END"
	xStr = xStr & ",[当年OUT平均売上金額土] = CASE WHEN ISNULL(当年営業日数土,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年OUT売上金額土/当年営業日数土/1000,0),0) END"
	xStr = xStr & ",[当年OUT平均売上金額日祝] = CASE WHEN ISNULL(当年営業日数日祝,0) = 0 THEN 0 ELSE ISNULL(ROUND(当年OUT売上金額日祝/当年営業日数日祝/1000,0),0) END"
	xStr = xStr & ",[前年数量] = ISNULL(TMP.前年数量,0)"
	xStr = xStr & ",[当年数量] = ISNULL(TMP.当年数量,0)"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年INメニュー.[S数量]"
	xStr = xStr & " WHEN 1 THEN 当年INメニュー.[O数量]"
	xStr = xStr & " END, 0) AS 当年数量"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年INメニュー.[S数量]"
	xStr = xStr & " WHEN 1 THEN 前年INメニュー.[O数量]"
	xStr = xStr & " END, 0) AS 前年数量"
	'◎皿数→当年INメニュー・前年INメニュー
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.O数量) AS O数量"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.S数量) AS S数量"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間別ﾒﾆｭｰF",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別INOUT時間別ﾒﾆｭｰF.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間別ﾒﾆｭｰF.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ") AS 当年INメニュー"
	xStr = xStr & "  ON 当年INメニュー.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年INメニュー.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.O数量) AS O数量"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.S数量) AS S数量"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間別ﾒﾆｭｰF",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別INOUT時間別ﾒﾆｭｰF.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間別ﾒﾆｭｰF.INOUT区分 = 1"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ") AS 前年INメニュー"
	xStr = xStr & "  ON 前年INメニュー.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年INメニュー.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisai_6(default_Control.asp):", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisai_6(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisai_6 = True
	
End Function


Function afGetTimeZoneCount(ByVal vstrWorkCreateDate, ByVal vlngKigyoCd, ByRef rTimeZoneCount)
'************************************************************************
'*	関数名			: Function afGetTimeZoneCount
'*	機能概要		: 企業マスタの情報を取得
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByRef rUriageInitFlg : 売上初期日付(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
	
	afGetTimeZoneCount = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [時間帯1]"
	xStr = xStr & ",[時間帯2]"
	xStr = xStr & ",[時間帯3]"
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [企業CD] = " & vlngKigyoCd
	End If
	Call asOutputDebugModeSqlLogTxt("afGetTimeZoneCount(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTimeZoneCount(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		If IsNull(xTempTbl(0,0)) Then
			rTimeZoneCount = 0
		ElseIf IsNull(xTempTbl(1,0)) Then
			rTimeZoneCount = 1
		ElseIf IsNull(xTempTbl(2,0)) Then
			rTimeZoneCount = 2
		Else
			rTimeZoneCount = 3
		End If
	End Select
	
	afGetTimeZoneCount = True
	
End Function




Function afUpdateWorkTenpoMeisaiTimeZone_1(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT, ByVal vIdx)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisaiTimeZone_1
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別でA_日別時間売上Fの関連項目を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*					: ByVal vIdx               : 時間帯1～3の別(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisaiTimeZone_1 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年売上金額時間帯,0) END"
	xStr = xStr & ",[前年客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年客数時間帯,0) END"
	xStr = xStr & ",[当年売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年売上金額時間帯,0) END"
	xStr = xStr & ",[当年客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年客数時間帯,0) END"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年客数時間帯"
	'◎時間帯別→当年時間帯売上・前年時間帯売上
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 当年時間帯売上"
	xStr = xStr & "  ON 当年時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 前年時間帯売上"
	xStr = xStr & "  ON 前年時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisaiTimeZone_1(default_Control.asp):" & vIdx & ":", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisaiTimeZone_1(default_Control.asp):" & vIdx & ":" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisaiTimeZone_1 = True
	
End Function


Function afUpdateWorkTenpoMeisaiTimeZone_2(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT, ByVal vIdx)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisaiTimeZone_2
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別で時間帯別（IN）・時間帯別（OUT）の関連項目(A_日別INOUT時間売上F)を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*					: ByVal vIdx               : 時間帯1～3の別(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisaiTimeZone_2 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年IN売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年IN売上金額時間帯,0) END"
	xStr = xStr & ",[前年IN客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年IN客数時間帯,0) END"
	xStr = xStr & ",[当年IN売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年IN売上金額時間帯,0) END"
	xStr = xStr & ",[当年IN客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年IN客数時間帯,0) END"
	xStr = xStr & ",[前年OUT売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年OUT売上金額時間帯,0) END"
	xStr = xStr & ",[前年OUT客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年OUT客数時間帯,0) END"
	xStr = xStr & ",[当年OUT売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年OUT売上金額時間帯,0) END"
	xStr = xStr & ",[当年OUT客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年OUT客数時間帯,0) END"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年IN時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年IN売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年IN時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年IN時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年IN客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年IN時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年IN売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年IN時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年IN時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年IN客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年OUT時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年OUT売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年OUT時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年OUT時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年OUT客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年OUT時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年OUT売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年OUT時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年OUT時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年OUT客数時間帯"
	'◎時間帯別（IN）→当年IN時間帯売上・前年IN時間帯売上
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別INOUT時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年IN時間帯売上"
	xStr = xStr & "  ON 当年IN時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年IN時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別INOUT時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 1"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年IN時間帯売上"
	xStr = xStr & "  ON 前年IN時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年IN時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	'◎時間帯別（OUT）→当年OUT時間帯売上・前年OUT時間帯売上
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別INOUT時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 当年OUT時間帯売上"
	xStr = xStr & "  ON 当年OUT時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年OUT時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別INOUT時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別INOUT時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別INOUT時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間売上F.INOUT区分 = 2"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別INOUT時間売上F.時間 * 60 + A_日別INOUT時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間売上F.企業CD"
	xStr = xStr & ",A_日別INOUT時間売上F.店舗CD"
	xStr = xStr & ") AS 前年OUT時間帯売上"
	xStr = xStr & "  ON 前年OUT時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年OUT時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisaiTimeZone_2(default_Control.asp):" & vIdx & ":", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisaiTimeZone_2(default_Control.asp):" & vIdx & ":" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisaiTimeZone_2 = True
	
End Function


Function afUpdateWorkTenpoMeisaiTimeZone_3(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT, ByVal vIdx)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisaiTimeZone_3
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別で曜日別時間帯別の関連項目(A_日別時間売上F)を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*					: ByVal vIdx               : 時間帯1～3の別(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisaiTimeZone_3 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年平日売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年平日売上金額時間帯,0) END"
	xStr = xStr & ",[前年平日客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年平日客数時間帯,0) END"
	xStr = xStr & ",[当年平日売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年平日売上金額時間帯,0) END"
	xStr = xStr & ",[当年平日客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年平日客数時間帯,0) END"
	xStr = xStr & ",[前年土売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年土曜売上金額時間帯,0) END"
	xStr = xStr & ",[前年土客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年土曜客数時間帯,0) END"
	xStr = xStr & ",[当年土売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年土曜売上金額時間帯,0) END"
	xStr = xStr & ",[当年土客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年土曜客数時間帯,0) END"
	xStr = xStr & ",[前年日祝売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年日祝売上金額時間帯,0) END"
	xStr = xStr & ",[前年日祝客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年日祝客数時間帯,0) END"
	xStr = xStr & ",[当年日祝売上金額時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年日祝売上金額時間帯,0) END"
	xStr = xStr & ",[当年日祝客数時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年日祝客数時間帯,0) END"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年平日時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年平日時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年平日売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年平日時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年平日時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年平日客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年平日時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年平日時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年平日売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年平日時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年平日時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年平日客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年土曜時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年土曜時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年土曜売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年土曜時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年土曜時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年土曜客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年土曜時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年土曜時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年土曜売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年土曜時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年土曜時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年土曜客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年日祝時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 前年日祝時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 前年日祝売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年日祝時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 前年日祝時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 前年日祝客数時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年日祝時間帯売上.[S金額]"
	xStr = xStr & " WHEN 1 THEN 当年日祝時間帯売上.[O金額]"
	xStr = xStr & " END, 0) AS 当年日祝売上金額時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年日祝時間帯売上.[S客数]"
	xStr = xStr & " WHEN 1 THEN 当年日祝時間帯売上.[O客数]"
	xStr = xStr & " END, 0) AS 当年日祝客数時間帯"
	'◎曜日別時間帯別→当年平日時間帯売上・当年土曜時間帯売上・当年日祝時間帯売上・前年平日時間帯売上・前年土曜時間帯売上・前年日祝時間帯売上
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年平日"
	xStr = xStr & " WHERE 当年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年平日.[当年前年区分] = 1"
	xStr = xStr & " AND 当年平日.[休日区分] = 0"
	xStr = xStr & " AND 当年平日.[対象日区分] = 1"
	xStr = xStr & " AND 当年平日.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 当年平日時間帯売上"
	xStr = xStr & "  ON 当年平日時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年平日時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年土曜"
	xStr = xStr & " WHERE 当年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年土曜.[当年前年区分] = 1"
	xStr = xStr & " AND 当年土曜.[休日区分] = 1"
	xStr = xStr & " AND 当年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 当年土曜.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 当年土曜時間帯売上"
	xStr = xStr & "  ON 当年土曜時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年土曜時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年日祝"
	xStr = xStr & " WHERE 当年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年日祝.[当年前年区分] = 1"
	xStr = xStr & " AND 当年日祝.[休日区分] = 2"
	xStr = xStr & " AND 当年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 当年日祝.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 当年日祝時間帯売上"
	xStr = xStr & "  ON 当年日祝時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年日祝時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年平日"
	xStr = xStr & " WHERE 前年平日.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年平日.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年平日.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年平日.[当年前年区分] = 0"
	xStr = xStr & " AND 前年平日.[休日区分] = 0"
	xStr = xStr & " AND 前年平日.[対象日区分] = 1"
	xStr = xStr & " AND 前年平日.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 前年平日時間帯売上"
	xStr = xStr & "  ON 前年平日時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年平日時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年土曜"
	xStr = xStr & " WHERE 前年土曜.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年土曜.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年土曜.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年土曜.[当年前年区分] = 0"
	xStr = xStr & " AND 前年土曜.[休日区分] = 1"
	xStr = xStr & " AND 前年土曜.[対象日区分] = 1"
	xStr = xStr & " AND 前年土曜.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 前年土曜時間帯売上"
	xStr = xStr & "  ON 前年土曜時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年土曜時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ",SUM(A_日別時間売上F.O金額) AS O金額"
	xStr = xStr & ",SUM(A_日別時間売上F.S金額) AS S金額"
	xStr = xStr & ",SUM(A_日別時間売上F.O客数) AS O客数"
	xStr = xStr & ",SUM(A_日別時間売上F.S客数) AS S客数"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別時間売上F",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別時間売上F.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別時間売上F.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年日祝"
	xStr = xStr & " WHERE 前年日祝.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年日祝.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年日祝.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年日祝.[当年前年区分] = 0"
	xStr = xStr & " AND 前年日祝.[休日区分] = 2"
	xStr = xStr & " AND 前年日祝.[対象日区分] = 1"
	xStr = xStr & " AND 前年日祝.[年月日] = A_日別時間売上F.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別時間売上F.時間 * 60 + A_日別時間売上F.分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別時間売上F.企業CD"
	xStr = xStr & ",A_日別時間売上F.店舗CD"
	xStr = xStr & ") AS 前年日祝時間帯売上"
	xStr = xStr & "  ON 前年日祝時間帯売上.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年日祝時間帯売上.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisaiTimeZone_3(default_Control.asp):" & vIdx & ":", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisaiTimeZone_3(default_Control.asp):" & vIdx & ":" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisaiTimeZone_3 = True
	
End Function


Function afUpdateWorkTenpoMeisaiTimeZone_4(ByVal vstrWorkCreateDate, ByVal vstrExWkCreateDate, ByVal vstrTenpoList, _
	ByVal vlngKigyoCd, ByVal vstrTounenF, ByVal vstrTounenT, ByVal vstrZennenF, ByVal vstrZennenT, ByVal vIdx)
'************************************************************************
'*	関数名			: Function afUpdateWorkTenpoMeisaiTimeZone_4
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データに時間帯1～3別で数量時間帯項目を登録
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(ループ用)
'*					: ByVal vstrTounenF        : 当年開始日(IN)
'*					: ByVal vstrTounenT        : 当年終了日(IN)
'*					: ByVal vstrZennenF        : 前年開始日(IN)
'*					: ByVal vstrZennenT        : 前年終了日(IN)
'*					: ByVal vIdx               : 時間帯1～3の別(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTenpoMeisaiTimeZone_4 = False
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年数量時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.前年数量時間帯,0) END"
	xStr = xStr & ",[当年数量時間帯" & vIdx & "] = CASE WHEN [時間帯" & vIdx & "] IS NULL THEN NULL ELSE ISNULL(TMP.当年数量時間帯,0) END"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & ",[SVA_売上詳細分析].[作成日時]"
	xStr = xStr & ",[SVA_売上詳細分析].[企業CD]"
	xStr = xStr & ",[SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 前年時間帯INメニュー.[S数量]"
	xStr = xStr & " WHEN 1 THEN 前年時間帯INメニュー.[O数量]"
	xStr = xStr & " END, 0) AS 前年数量時間帯"
	xStr = xStr & ",ISNULL(CASE ISNULL([M_売上業態基本].[出力時間区分],ISNULL([M_売上基本].[出力時間区分],0))"
	xStr = xStr & " WHEN 0 THEN 当年時間帯INメニュー.[S数量]"
	xStr = xStr & " WHEN 1 THEN 当年時間帯INメニュー.[O数量]"
	xStr = xStr & " END, 0) AS 当年数量時間帯"
	'◎数量時間帯項目→当年時間帯INメニュー・前年時間帯INメニュー
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [SVA_売上詳細分析].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & " ON [M_売上基本].[企業CD] = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_売上業態基本]"
	xStr = xStr & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.O数量) AS O数量"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.S数量) AS S数量"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間別ﾒﾆｭｰF",vstrTounenF,vstrTounenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 当年"
	xStr = xStr & " WHERE 当年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 当年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 当年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 当年.[当年前年区分] = 1"
	xStr = xStr & " AND 当年.[対象日区分] = 1"
	xStr = xStr & " AND 当年.[年月日] = A_日別INOUT時間別ﾒﾆｭｰF.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間別ﾒﾆｭｰF.INOUT区分 = 1"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ") AS 当年時間帯INメニュー"
	xStr = xStr & "  ON 当年時間帯INメニュー.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 当年時間帯INメニュー.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & "(SELECT"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.O数量) AS O数量"
	xStr = xStr & ",SUM(A_日別INOUT時間別ﾒﾆｭｰF.S数量) AS S数量"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別INOUT時間別ﾒﾆｭｰF",vstrZennenF,vstrZennenT,apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,0,"0",vstrTenpoList,"",False)
	xStr = xStr & " INNER JOIN [SVA_売上詳細分析] "
	xStr = xStr & " ON [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & " AND [SVA_売上詳細分析].[店舗CD] = A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & " WHERE EXISTS "
	xStr = xStr & "(SELECT * FROM [WTA_売上詳細分析_対象日] AS 前年"
	xStr = xStr & " WHERE 前年.[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND 前年.[作成日時] = '" & vstrExWkCreateDate & "'"
	xStr = xStr & " AND 前年.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 前年.[当年前年区分] = 0"
	xStr = xStr & " AND 前年.[対象日区分] = 1"
	xStr = xStr & " AND 前年.[年月日] = A_日別INOUT時間別ﾒﾆｭｰF.売上日"
	xStr = xStr & ")"
	xStr = xStr & " AND A_日別INOUT時間別ﾒﾆｭｰF.INOUT区分 = 1"
	xStr = xStr & " AND "
	xStr = xStr & "("
	xStr = xStr & " (A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 >= [SVA_売上詳細分析].[時間開始" & vIdx & "]"
	xStr = xStr & " AND"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 <"
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間終了" & vIdx & "] ELSE 1440"
	xStr = xStr & " END)"
	xStr = xStr & " OR "
	xStr = xStr & " (A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 >="
	xStr = xStr & " CASE WHEN [SVA_売上詳細分析].[時間開始" & vIdx & "] <= [SVA_売上詳細分析].[時間終了" & vIdx & "]"
	xStr = xStr & " THEN [SVA_売上詳細分析].[時間開始" & vIdx & "] ELSE 0"
	xStr = xStr & " END"
	xStr = xStr & " AND A_日別INOUT時間別ﾒﾆｭｰF.売上時 * 60 + A_日別INOUT時間別ﾒﾆｭｰF.売上分 < [SVA_売上詳細分析].[時間終了" & vIdx & "])"
	xStr = xStr & ")"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " A_日別INOUT時間別ﾒﾆｭｰF.企業CD"
	xStr = xStr & ",A_日別INOUT時間別ﾒﾆｭｰF.店舗CD"
	xStr = xStr & ") AS 前年時間帯INメニュー"
	xStr = xStr & "  ON 前年時間帯INメニュー.企業CD = [SVA_売上詳細分析].企業CD"
	xStr = xStr & " AND 前年時間帯INメニュー.店舗CD = [SVA_売上詳細分析].店舗CD"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [SVA_売上詳細分析].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVA_売上詳細分析].[作成日時] = '" & vstrWorkCreateDate & "'"
	If vlngKigyoCd <> 0 Then
		xStr = xStr & " AND [SVA_売上詳細分析].[企業CD] = " & vlngKigyoCd
	End If
	xStr = xStr & " AND TMP.SESSIONID = [SVA_売上詳細分析].[SESSIONID]"
	xStr = xStr & " AND TMP.作成日時 = [SVA_売上詳細分析].[作成日時]"
	xStr = xStr & " AND TMP.企業CD = [SVA_売上詳細分析].[企業CD]"
	xStr = xStr & " AND TMP.店舗CD = [SVA_売上詳細分析].[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTenpoMeisaiTimeZone_4(default_Control.asp):" & vIdx & ":", xStr)
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTenpoMeisaiTimeZone_4(default_Control.asp):" & vIdx & ":" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTenpoMeisaiTimeZone_4 = True
	
End Function



Function afInsertTotal(ByVal vstrWorkCreateDate)
'************************************************************************
'*	関数名			: Function afInsertTotal
'*	機能概要		: SVA_売上詳細分析ワークの総合計データ登録処理
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertTotal = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVA_売上詳細分析] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[企業Lコード]"
	xStr = xStr & ",[企業L名称]"
	xStr = xStr & ",[企業Rラベル]"
	xStr = xStr & ",[企業Rコード]"
	xStr = xStr & ",[企業R名称]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[前年除外日]"
	xStr = xStr & ",[当年除外日]"
	xStr = xStr & ",[対象月度]"
	xStr = xStr & ",[時間帯1]"
	xStr = xStr & ",[時間帯2]"
	xStr = xStr & ",[時間帯3]"
	xStr = xStr & ",[前年営業日数平日]"
	xStr = xStr & ",[前年営業日数土]"
	xStr = xStr & ",[前年営業日数日祝]"
	xStr = xStr & ",[前年営業日数合計]"
	xStr = xStr & ",[当年営業日数平日]"
	xStr = xStr & ",[当年営業日数土]"
	xStr = xStr & ",[当年営業日数日祝]"
	xStr = xStr & ",[当年営業日数合計]"
	xStr = xStr & ",[前年売上金額]"
	xStr = xStr & ",[前年客数]"
	xStr = xStr & ",[当年売上金額]"
	xStr = xStr & ",[当年客数]"
	xStr = xStr & ",[前年売上金額IN]"
	xStr = xStr & ",[前年売上金額OUT]"
	xStr = xStr & ",[前年客数IN]"
	xStr = xStr & ",[前年客数OUT]"
	xStr = xStr & ",[当年売上金額IN]"
	xStr = xStr & ",[当年売上金額OUT]"
	xStr = xStr & ",[当年客数IN]"
	xStr = xStr & ",[当年客数OUT]"
	xStr = xStr & ",[前年売上金額時間帯1]"
	xStr = xStr & ",[前年売上金額時間帯2]"
	xStr = xStr & ",[前年売上金額時間帯3]"
	xStr = xStr & ",[前年客数時間帯1]"
	xStr = xStr & ",[前年客数時間帯2]"
	xStr = xStr & ",[前年客数時間帯3]"
	xStr = xStr & ",[当年売上金額時間帯1]"
	xStr = xStr & ",[当年売上金額時間帯2]"
	xStr = xStr & ",[当年売上金額時間帯3]"
	xStr = xStr & ",[当年客数時間帯1]"
	xStr = xStr & ",[当年客数時間帯2]"
	xStr = xStr & ",[当年客数時間帯3]"
	xStr = xStr & ",[前年IN売上金額時間帯1]"
	xStr = xStr & ",[前年IN売上金額時間帯2]"
	xStr = xStr & ",[前年IN売上金額時間帯3]"
	xStr = xStr & ",[前年IN客数時間帯1]"
	xStr = xStr & ",[前年IN客数時間帯2]"
	xStr = xStr & ",[前年IN客数時間帯3]"
	xStr = xStr & ",[当年IN売上金額時間帯1]"
	xStr = xStr & ",[当年IN売上金額時間帯2]"
	xStr = xStr & ",[当年IN売上金額時間帯3]"
	xStr = xStr & ",[当年IN客数時間帯1]"
	xStr = xStr & ",[当年IN客数時間帯2]"
	xStr = xStr & ",[当年IN客数時間帯3]"
	xStr = xStr & ",[前年OUT売上金額時間帯1]"
	xStr = xStr & ",[前年OUT売上金額時間帯2]"
	xStr = xStr & ",[前年OUT売上金額時間帯3]"
	xStr = xStr & ",[前年OUT客数時間帯1]"
	xStr = xStr & ",[前年OUT客数時間帯2]"
	xStr = xStr & ",[前年OUT客数時間帯3]"
	xStr = xStr & ",[当年OUT売上金額時間帯1]"
	xStr = xStr & ",[当年OUT売上金額時間帯2]"
	xStr = xStr & ",[当年OUT売上金額時間帯3]"
	xStr = xStr & ",[当年OUT客数時間帯1]"
	xStr = xStr & ",[当年OUT客数時間帯2]"
	xStr = xStr & ",[当年OUT客数時間帯3]"
	xStr = xStr & ",[前年売上金額平日]"
	xStr = xStr & ",[前年売上金額土]"
	xStr = xStr & ",[前年売上金額日祝]"
	xStr = xStr & ",[前年客数平日]"
	xStr = xStr & ",[前年客数土]"
	xStr = xStr & ",[前年客数日祝]"
	xStr = xStr & ",[当年売上金額平日]"
	xStr = xStr & ",[当年売上金額土]"
	xStr = xStr & ",[当年売上金額日祝]"
	xStr = xStr & ",[当年客数平日]"
	xStr = xStr & ",[当年客数土]"
	xStr = xStr & ",[当年客数日祝]"
	xStr = xStr & ",[前年平均売上金額平日]"
	xStr = xStr & ",[前年平均売上金額土]"
	xStr = xStr & ",[前年平均売上金額日祝]"
	xStr = xStr & ",[前年IN平均売上金額平日]"
	xStr = xStr & ",[前年IN平均売上金額土]"
	xStr = xStr & ",[前年IN平均売上金額日祝]"
	xStr = xStr & ",[前年OUT平均売上金額平日]"
	xStr = xStr & ",[前年OUT平均売上金額土]"
	xStr = xStr & ",[前年OUT平均売上金額日祝]"
	xStr = xStr & ",[当年平均売上金額平日]"
	xStr = xStr & ",[当年平均売上金額土]"
	xStr = xStr & ",[当年平均売上金額日祝]"
	xStr = xStr & ",[当年IN平均売上金額平日]"
	xStr = xStr & ",[当年IN平均売上金額土]"
	xStr = xStr & ",[当年IN平均売上金額日祝]"
	xStr = xStr & ",[当年OUT平均売上金額平日]"
	xStr = xStr & ",[当年OUT平均売上金額土]"
	xStr = xStr & ",[当年OUT平均売上金額日祝]"
	xStr = xStr & ",[前年IN売上金額平日]"
	xStr = xStr & ",[前年IN売上金額土]"
	xStr = xStr & ",[前年IN売上金額日祝]"
	xStr = xStr & ",[前年IN客数平日]"
	xStr = xStr & ",[前年IN客数土]"
	xStr = xStr & ",[前年IN客数日祝]"
	xStr = xStr & ",[当年IN売上金額平日]"
	xStr = xStr & ",[当年IN売上金額土]"
	xStr = xStr & ",[当年IN売上金額日祝]"
	xStr = xStr & ",[当年IN客数平日]"
	xStr = xStr & ",[当年IN客数土]"
	xStr = xStr & ",[当年IN客数日祝]"
	xStr = xStr & ",[前年OUT売上金額平日]"
	xStr = xStr & ",[前年OUT売上金額土]"
	xStr = xStr & ",[前年OUT売上金額日祝]"
	xStr = xStr & ",[前年OUT客数平日]"
	xStr = xStr & ",[前年OUT客数土]"
	xStr = xStr & ",[前年OUT客数日祝]"
	xStr = xStr & ",[当年OUT売上金額平日]"
	xStr = xStr & ",[当年OUT売上金額土]"
	xStr = xStr & ",[当年OUT売上金額日祝]"
	xStr = xStr & ",[当年OUT客数平日]"
	xStr = xStr & ",[当年OUT客数土]"
	xStr = xStr & ",[当年OUT客数日祝]"
	xStr = xStr & ",[前年平日売上金額時間帯1]"
	xStr = xStr & ",[前年平日売上金額時間帯2]"
	xStr = xStr & ",[前年平日売上金額時間帯3]"
	xStr = xStr & ",[前年平日客数時間帯1]"
	xStr = xStr & ",[前年平日客数時間帯2]"
	xStr = xStr & ",[前年平日客数時間帯3]"
	xStr = xStr & ",[当年平日売上金額時間帯1]"
	xStr = xStr & ",[当年平日売上金額時間帯2]"
	xStr = xStr & ",[当年平日売上金額時間帯3]"
	xStr = xStr & ",[当年平日客数時間帯1]"
	xStr = xStr & ",[当年平日客数時間帯2]"
	xStr = xStr & ",[当年平日客数時間帯3]"
	xStr = xStr & ",[前年土売上金額時間帯1]"
	xStr = xStr & ",[前年土売上金額時間帯2]"
	xStr = xStr & ",[前年土売上金額時間帯3]"
	xStr = xStr & ",[前年土客数時間帯1]"
	xStr = xStr & ",[前年土客数時間帯2]"
	xStr = xStr & ",[前年土客数時間帯3]"
	xStr = xStr & ",[当年土売上金額時間帯1]"
	xStr = xStr & ",[当年土売上金額時間帯2]"
	xStr = xStr & ",[当年土売上金額時間帯3]"
	xStr = xStr & ",[当年土客数時間帯1]"
	xStr = xStr & ",[当年土客数時間帯2]"
	xStr = xStr & ",[当年土客数時間帯3]"
	xStr = xStr & ",[前年日祝売上金額時間帯1]"
	xStr = xStr & ",[前年日祝売上金額時間帯2]"
	xStr = xStr & ",[前年日祝売上金額時間帯3]"
	xStr = xStr & ",[前年日祝客数時間帯1]"
	xStr = xStr & ",[前年日祝客数時間帯2]"
	xStr = xStr & ",[前年日祝客数時間帯3]"
	xStr = xStr & ",[当年日祝売上金額時間帯1]"
	xStr = xStr & ",[当年日祝売上金額時間帯2]"
	xStr = xStr & ",[当年日祝売上金額時間帯3]"
	xStr = xStr & ",[当年日祝客数時間帯1]"
	xStr = xStr & ",[当年日祝客数時間帯2]"
	xStr = xStr & ",[当年日祝客数時間帯3]"
	xStr = xStr & ",[前年時間売上金額]"
	xStr = xStr & ",[当年時間売上金額]"
	xStr = xStr & ",[前年数量]"
	xStr = xStr & ",[当年数量]"
	xStr = xStr & ",[前年数量時間帯1]"
	xStr = xStr & ",[前年数量時間帯2]"
	xStr = xStr & ",[前年数量時間帯3]"
	xStr = xStr & ",[当年数量時間帯1]"
	xStr = xStr & ",[当年数量時間帯2]"
	xStr = xStr & ",[当年数量時間帯3]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & vstrWorkCreateDate & "' AS 作成日時"
	xStr = xStr & ",999999999 AS 企業CD"
	xStr = xStr & ",99999 AS 店舗CD"
	xStr = xStr & ",NULL AS 企業Lコード"
	xStr = xStr & ",NULL AS 企業L名称"
	xStr = xStr & ",NULL AS 企業Rラベル"
	xStr = xStr & ",NULL AS 企業Rコード"
	xStr = xStr & ",NULL AS 企業R名称"
	xStr = xStr & ",'★総合計★' AS 店舗名称"
	xStr = xStr & ",MAX(前年除外日) AS 前年除外日"
	xStr = xStr & ",MAX(当年除外日) AS 当年除外日"
	xStr = xStr & ",MAX(対象月度) AS 対象月度"
	xStr = xStr & ",MAX(時間帯1) AS 時間帯1"
	xStr = xStr & ",MAX(時間帯2) AS 時間帯2"
	xStr = xStr & ",MAX(時間帯3) AS 時間帯3"
	xStr = xStr & ",MAX(前年営業日数平日) AS 前年営業日数平日"
	xStr = xStr & ",MAX(前年営業日数土) AS 前年営業日数土"
	xStr = xStr & ",MAX(前年営業日数日祝) AS 前年営業日数日祝"
	xStr = xStr & ",MAX(前年営業日数合計) AS 前年営業日数合計"
	xStr = xStr & ",MAX(当年営業日数平日) AS 当年営業日数平日"
	xStr = xStr & ",MAX(当年営業日数土) AS 当年営業日数土"
	xStr = xStr & ",MAX(当年営業日数日祝) AS 当年営業日数日祝"
	xStr = xStr & ",MAX(当年営業日数合計) AS 当年営業日数合計"
	xStr = xStr & ",SUM(前年売上金額) AS 前年売上金額"
	xStr = xStr & ",SUM(前年客数) AS 前年客数"
	xStr = xStr & ",SUM(当年売上金額) AS 当年売上金額"
	xStr = xStr & ",SUM(当年客数) AS 当年客数"
	xStr = xStr & ",SUM(前年売上金額IN) AS 前年売上金額IN"
	xStr = xStr & ",SUM(前年売上金額OUT) AS 前年売上金額OUT"
	xStr = xStr & ",SUM(前年客数IN) AS 前年客数IN"
	xStr = xStr & ",SUM(前年客数OUT) AS 前年客数OUT"
	xStr = xStr & ",SUM(当年売上金額IN) AS 当年売上金額IN"
	xStr = xStr & ",SUM(当年売上金額OUT) AS 当年売上金額OUT"
	xStr = xStr & ",SUM(当年客数IN) AS 当年客数IN"
	xStr = xStr & ",SUM(当年客数OUT) AS 当年客数OUT"
	xStr = xStr & ",SUM(前年売上金額時間帯1) AS 前年売上金額時間帯1"
	xStr = xStr & ",SUM(前年売上金額時間帯2) AS 前年売上金額時間帯2"
	xStr = xStr & ",SUM(前年売上金額時間帯3) AS 前年売上金額時間帯3"
	xStr = xStr & ",SUM(前年客数時間帯1) AS 前年客数時間帯1"
	xStr = xStr & ",SUM(前年客数時間帯2) AS 前年客数時間帯2"
	xStr = xStr & ",SUM(前年客数時間帯3) AS 前年客数時間帯3"
	xStr = xStr & ",SUM(当年売上金額時間帯1) AS 当年売上金額時間帯1"
	xStr = xStr & ",SUM(当年売上金額時間帯2) AS 当年売上金額時間帯2"
	xStr = xStr & ",SUM(当年売上金額時間帯3) AS 当年売上金額時間帯3"
	xStr = xStr & ",SUM(当年客数時間帯1) AS 当年客数時間帯1"
	xStr = xStr & ",SUM(当年客数時間帯2) AS 当年客数時間帯2"
	xStr = xStr & ",SUM(当年客数時間帯3) AS 当年客数時間帯3"
	xStr = xStr & ",SUM(前年IN売上金額時間帯1) AS 前年IN売上金額時間帯1"
	xStr = xStr & ",SUM(前年IN売上金額時間帯2) AS 前年IN売上金額時間帯2"
	xStr = xStr & ",SUM(前年IN売上金額時間帯3) AS 前年IN売上金額時間帯3"
	xStr = xStr & ",SUM(前年IN客数時間帯1) AS 前年IN客数時間帯1"
	xStr = xStr & ",SUM(前年IN客数時間帯2) AS 前年IN客数時間帯2"
	xStr = xStr & ",SUM(前年IN客数時間帯3) AS 前年IN客数時間帯3"
	xStr = xStr & ",SUM(当年IN売上金額時間帯1) AS 当年IN売上金額時間帯1"
	xStr = xStr & ",SUM(当年IN売上金額時間帯2) AS 当年IN売上金額時間帯2"
	xStr = xStr & ",SUM(当年IN売上金額時間帯3) AS 当年IN売上金額時間帯3"
	xStr = xStr & ",SUM(当年IN客数時間帯1) AS 当年IN客数時間帯1"
	xStr = xStr & ",SUM(当年IN客数時間帯2) AS 当年IN客数時間帯2"
	xStr = xStr & ",SUM(当年IN客数時間帯3) AS 当年IN客数時間帯3"
	xStr = xStr & ",SUM(前年OUT売上金額時間帯1) AS 前年OUT売上金額時間帯1"
	xStr = xStr & ",SUM(前年OUT売上金額時間帯2) AS 前年OUT売上金額時間帯2"
	xStr = xStr & ",SUM(前年OUT売上金額時間帯3) AS 前年OUT売上金額時間帯3"
	xStr = xStr & ",SUM(前年OUT客数時間帯1) AS 前年OUT客数時間帯1"
	xStr = xStr & ",SUM(前年OUT客数時間帯2) AS 前年OUT客数時間帯2"
	xStr = xStr & ",SUM(前年OUT客数時間帯3) AS 前年OUT客数時間帯3"
	xStr = xStr & ",SUM(当年OUT売上金額時間帯1) AS 当年OUT売上金額時間帯1"
	xStr = xStr & ",SUM(当年OUT売上金額時間帯2) AS 当年OUT売上金額時間帯2"
	xStr = xStr & ",SUM(当年OUT売上金額時間帯3) AS 当年OUT売上金額時間帯3"
	xStr = xStr & ",SUM(当年OUT客数時間帯1) AS 当年OUT客数時間帯1"
	xStr = xStr & ",SUM(当年OUT客数時間帯2) AS 当年OUT客数時間帯2"
	xStr = xStr & ",SUM(当年OUT客数時間帯3) AS 当年OUT客数時間帯3"
	xStr = xStr & ",SUM(前年売上金額平日) AS 前年売上金額平日"
	xStr = xStr & ",SUM(前年売上金額土) AS 前年売上金額土"
	xStr = xStr & ",SUM(前年売上金額日祝) AS 前年売上金額日祝"
	xStr = xStr & ",SUM(前年客数平日) AS 前年客数平日"
	xStr = xStr & ",SUM(前年客数土) AS 前年客数土"
	xStr = xStr & ",SUM(前年客数日祝) AS 前年客数日祝"
	xStr = xStr & ",SUM(当年売上金額平日) AS 当年売上金額平日"
	xStr = xStr & ",SUM(当年売上金額土) AS 当年売上金額土"
	xStr = xStr & ",SUM(当年売上金額日祝) AS 当年売上金額日祝"
	xStr = xStr & ",SUM(当年客数平日) AS 当年客数平日"
	xStr = xStr & ",SUM(当年客数土) AS 当年客数土"
	xStr = xStr & ",SUM(当年客数日祝) AS 当年客数日祝"
	xStr = xStr & ",SUM(前年平均売上金額平日) AS 前年平均売上金額平日"
	xStr = xStr & ",SUM(前年平均売上金額土) AS 前年平均売上金額土"
	xStr = xStr & ",SUM(前年平均売上金額日祝) AS 前年平均売上金額日祝"
	xStr = xStr & ",SUM(前年IN平均売上金額平日) AS 前年IN平均売上金額平日"
	xStr = xStr & ",SUM(前年IN平均売上金額土) AS 前年IN平均売上金額土"
	xStr = xStr & ",SUM(前年IN平均売上金額日祝) AS 前年IN平均売上金額日祝"
	xStr = xStr & ",SUM(前年OUT平均売上金額平日) AS 前年OUT平均売上金額平日"
	xStr = xStr & ",SUM(前年OUT平均売上金額土) AS 前年OUT平均売上金額土"
	xStr = xStr & ",SUM(前年OUT平均売上金額日祝) AS 前年OUT平均売上金額日祝"
	xStr = xStr & ",SUM(当年平均売上金額平日) AS 当年平均売上金額平日"
	xStr = xStr & ",SUM(当年平均売上金額土) AS 当年平均売上金額土"
	xStr = xStr & ",SUM(当年平均売上金額日祝) AS 当年平均売上金額日祝"
	xStr = xStr & ",SUM(当年IN平均売上金額平日) AS 当年IN平均売上金額平日"
	xStr = xStr & ",SUM(当年IN平均売上金額土) AS 当年IN平均売上金額土"
	xStr = xStr & ",SUM(当年IN平均売上金額日祝) AS 当年IN平均売上金額日祝"
	xStr = xStr & ",SUM(当年OUT平均売上金額平日) AS 当年OUT平均売上金額平日"
	xStr = xStr & ",SUM(当年OUT平均売上金額土) AS 当年OUT平均売上金額土"
	xStr = xStr & ",SUM(当年OUT平均売上金額日祝) AS 当年OUT平均売上金額日祝"
	xStr = xStr & ",SUM(前年IN売上金額平日) AS 前年IN売上金額平日"
	xStr = xStr & ",SUM(前年IN売上金額土) AS 前年IN売上金額土"
	xStr = xStr & ",SUM(前年IN売上金額日祝) AS 前年IN売上金額日祝"
	xStr = xStr & ",SUM(前年IN客数平日) AS 前年IN客数平日"
	xStr = xStr & ",SUM(前年IN客数土) AS 前年IN客数土"
	xStr = xStr & ",SUM(前年IN客数日祝) AS 前年IN客数日祝"
	xStr = xStr & ",SUM(当年IN売上金額平日) AS 当年IN売上金額平日"
	xStr = xStr & ",SUM(当年IN売上金額土) AS 当年IN売上金額土"
	xStr = xStr & ",SUM(当年IN売上金額日祝) AS 当年IN売上金額日祝"
	xStr = xStr & ",SUM(当年IN客数平日) AS 当年IN客数平日"
	xStr = xStr & ",SUM(当年IN客数土) AS 当年IN客数土"
	xStr = xStr & ",SUM(当年IN客数日祝) AS 当年IN客数日祝"
	xStr = xStr & ",SUM(前年OUT売上金額平日) AS 前年OUT売上金額平日"
	xStr = xStr & ",SUM(前年OUT売上金額土) AS 前年OUT売上金額土"
	xStr = xStr & ",SUM(前年OUT売上金額日祝) AS 前年OUT売上金額日祝"
	xStr = xStr & ",SUM(前年OUT客数平日) AS 前年OUT客数平日"
	xStr = xStr & ",SUM(前年OUT客数土) AS 前年OUT客数土"
	xStr = xStr & ",SUM(前年OUT客数日祝) AS 前年OUT客数日祝"
	xStr = xStr & ",SUM(当年OUT売上金額平日) AS 当年OUT売上金額平日"
	xStr = xStr & ",SUM(当年OUT売上金額土) AS 当年OUT売上金額土"
	xStr = xStr & ",SUM(当年OUT売上金額日祝) AS 当年OUT売上金額日祝"
	xStr = xStr & ",SUM(当年OUT客数平日) AS 当年OUT客数平日"
	xStr = xStr & ",SUM(当年OUT客数土) AS 当年OUT客数土"
	xStr = xStr & ",SUM(当年OUT客数日祝) AS 当年OUT客数日祝"
	xStr = xStr & ",SUM(前年平日売上金額時間帯1) AS 前年平日売上金額時間帯1"
	xStr = xStr & ",SUM(前年平日売上金額時間帯2) AS 前年平日売上金額時間帯2"
	xStr = xStr & ",SUM(前年平日売上金額時間帯3) AS 前年平日売上金額時間帯3"
	xStr = xStr & ",SUM(前年平日客数時間帯1) AS 前年平日客数時間帯1"
	xStr = xStr & ",SUM(前年平日客数時間帯2) AS 前年平日客数時間帯2"
	xStr = xStr & ",SUM(前年平日客数時間帯3) AS 前年平日客数時間帯3"
	xStr = xStr & ",SUM(当年平日売上金額時間帯1) AS 当年平日売上金額時間帯1"
	xStr = xStr & ",SUM(当年平日売上金額時間帯2) AS 当年平日売上金額時間帯2"
	xStr = xStr & ",SUM(当年平日売上金額時間帯3) AS 当年平日売上金額時間帯3"
	xStr = xStr & ",SUM(当年平日客数時間帯1) AS 当年平日客数時間帯1"
	xStr = xStr & ",SUM(当年平日客数時間帯2) AS 当年平日客数時間帯2"
	xStr = xStr & ",SUM(当年平日客数時間帯3) AS 当年平日客数時間帯3"
	xStr = xStr & ",SUM(前年土売上金額時間帯1) AS 前年土売上金額時間帯1"
	xStr = xStr & ",SUM(前年土売上金額時間帯2) AS 前年土売上金額時間帯2"
	xStr = xStr & ",SUM(前年土売上金額時間帯3) AS 前年土売上金額時間帯3"
	xStr = xStr & ",SUM(前年土客数時間帯1) AS 前年土客数時間帯1"
	xStr = xStr & ",SUM(前年土客数時間帯2) AS 前年土客数時間帯2"
	xStr = xStr & ",SUM(前年土客数時間帯3) AS 前年土客数時間帯3"
	xStr = xStr & ",SUM(当年土売上金額時間帯1) AS 当年土売上金額時間帯1"
	xStr = xStr & ",SUM(当年土売上金額時間帯2) AS 当年土売上金額時間帯2"
	xStr = xStr & ",SUM(当年土売上金額時間帯3) AS 当年土売上金額時間帯3"
	xStr = xStr & ",SUM(当年土客数時間帯1) AS 当年土客数時間帯1"
	xStr = xStr & ",SUM(当年土客数時間帯2) AS 当年土客数時間帯2"
	xStr = xStr & ",SUM(当年土客数時間帯3) AS 当年土客数時間帯3"
	xStr = xStr & ",SUM(前年日祝売上金額時間帯1) AS 前年日祝売上金額時間帯1"
	xStr = xStr & ",SUM(前年日祝売上金額時間帯2) AS 前年日祝売上金額時間帯2"
	xStr = xStr & ",SUM(前年日祝売上金額時間帯3) AS 前年日祝売上金額時間帯3"
	xStr = xStr & ",SUM(前年日祝客数時間帯1) AS 前年日祝客数時間帯1"
	xStr = xStr & ",SUM(前年日祝客数時間帯2) AS 前年日祝客数時間帯2"
	xStr = xStr & ",SUM(前年日祝客数時間帯3) AS 前年日祝客数時間帯3"
	xStr = xStr & ",SUM(当年日祝売上金額時間帯1) AS 当年日祝売上金額時間帯1"
	xStr = xStr & ",SUM(当年日祝売上金額時間帯2) AS 当年日祝売上金額時間帯2"
	xStr = xStr & ",SUM(当年日祝売上金額時間帯3) AS 当年日祝売上金額時間帯3"
	xStr = xStr & ",SUM(当年日祝客数時間帯1) AS 当年日祝客数時間帯1"
	xStr = xStr & ",SUM(当年日祝客数時間帯2) AS 当年日祝客数時間帯2"
	xStr = xStr & ",SUM(当年日祝客数時間帯3) AS 当年日祝客数時間帯3"
	xStr = xStr & ",SUM(前年時間売上金額) AS 前年時間売上金額"
	xStr = xStr & ",SUM(当年時間売上金額) AS 当年時間売上金額"
	xStr = xStr & ",SUM(前年数量) AS 前年数量"
	xStr = xStr & ",SUM(当年数量) AS 当年数量"
	xStr = xStr & ",SUM(前年数量時間帯1) AS 前年数量時間帯1"
	xStr = xStr & ",SUM(前年数量時間帯2) AS 前年数量時間帯2"
	xStr = xStr & ",SUM(前年数量時間帯3) AS 前年数量時間帯3"
	xStr = xStr & ",SUM(当年数量時間帯1) AS 当年数量時間帯1"
	xStr = xStr & ",SUM(当年数量時間帯2) AS 当年数量時間帯2"
	xStr = xStr & ",SUM(当年数量時間帯3) AS 当年数量時間帯3"
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afInsertTotal(default_Control.asp):", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertTotal(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertTotal = True
	
End Function


Function afDeleteTenpoMeisai(ByVal vstrWorkCreateDate)
'************************************************************************
'*	関数名			: Function afDeleteTenpoMeisai
'*	機能概要		: SVA_売上詳細分析ワークの店舗明細データ削除処理
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteTenpoMeisai = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [SVA_売上詳細分析]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [企業CD] < 999999999"
	Call asOutputDebugModeSqlLogTxt("afDeleteTenpoMeisai(default_Control.asp):", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteTenpoMeisai(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteTenpoMeisai = True
	
End Function



Function afUpdateWorkTanka(ByVal vstrWorkCreateDate)
'************************************************************************
'*	関数名			: Function afUpdateWorkTanka
'*	機能概要		: SVA_売上詳細分析ワークの売上金額÷1000/客単価の計算/テイクアウト比率の計算/平均皿数の計算/平均皿単価の計算の処理
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkTanka = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [前年売上金額] = ROUND(前年売上金額/1000, 0)"
	xStr = xStr & ",[当年売上金額] = ROUND(当年売上金額/1000, 0)"
	xStr = xStr & ",[前年売上金額IN] = ROUND(前年売上金額IN/1000, 0)"
	xStr = xStr & ",[前年売上金額OUT] = ROUND(前年売上金額OUT/1000, 0)"
	xStr = xStr & ",[当年売上金額IN] = ROUND(当年売上金額IN/1000, 0)"
	xStr = xStr & ",[当年売上金額OUT] = ROUND(当年売上金額OUT/1000, 0)"
	xStr = xStr & ",[前年売上金額平日] = ROUND(前年売上金額平日/1000, 0)"
	xStr = xStr & ",[前年売上金額土] = ROUND(前年売上金額土/1000, 0)"
	xStr = xStr & ",[前年売上金額日祝] = ROUND(前年売上金額日祝/1000, 0)"
	xStr = xStr & ",[当年売上金額平日] = ROUND(当年売上金額平日/1000, 0)"
	xStr = xStr & ",[当年売上金額土] = ROUND(当年売上金額土/1000, 0)"
	xStr = xStr & ",[当年売上金額日祝] = ROUND(当年売上金額日祝/1000, 0)"
	xStr = xStr & ",[前年IN売上金額平日] = ROUND(前年IN売上金額平日/1000, 0)"
	xStr = xStr & ",[前年IN売上金額土] = ROUND(前年IN売上金額土/1000, 0)"
	xStr = xStr & ",[前年IN売上金額日祝] = ROUND(前年IN売上金額日祝/1000, 0)"
	xStr = xStr & ",[当年IN売上金額平日] = ROUND(当年IN売上金額平日/1000, 0)"
	xStr = xStr & ",[当年IN売上金額土] = ROUND(当年IN売上金額土/1000, 0)"
	xStr = xStr & ",[当年IN売上金額日祝] = ROUND(当年IN売上金額日祝/1000, 0)"
	xStr = xStr & ",[前年OUT売上金額平日] = ROUND(前年OUT売上金額平日/1000, 0)"
	xStr = xStr & ",[前年OUT売上金額土] = ROUND(前年OUT売上金額土/1000, 0)"
	xStr = xStr & ",[前年OUT売上金額日祝] = ROUND(前年OUT売上金額日祝/1000, 0)"
	xStr = xStr & ",[当年OUT売上金額平日] = ROUND(当年OUT売上金額平日/1000, 0)"
	xStr = xStr & ",[当年OUT売上金額土] = ROUND(当年OUT売上金額土/1000, 0)"
	xStr = xStr & ",[当年OUT売上金額日祝] = ROUND(当年OUT売上金額日祝/1000, 0)"
	xStr = xStr & ",[前年売上金額時間帯1] = ROUND(前年売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[前年売上金額時間帯2] = ROUND(前年売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[前年売上金額時間帯3] = ROUND(前年売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[当年売上金額時間帯1] = ROUND(当年売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[当年売上金額時間帯2] = ROUND(当年売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[当年売上金額時間帯3] = ROUND(当年売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[前年IN売上金額時間帯1] = ROUND(前年IN売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[前年IN売上金額時間帯2] = ROUND(前年IN売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[前年IN売上金額時間帯3] = ROUND(前年IN売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[当年IN売上金額時間帯1] = ROUND(当年IN売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[当年IN売上金額時間帯2] = ROUND(当年IN売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[当年IN売上金額時間帯3] = ROUND(当年IN売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[前年OUT売上金額時間帯1] = ROUND(前年OUT売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[前年OUT売上金額時間帯2] = ROUND(前年OUT売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[前年OUT売上金額時間帯3] = ROUND(前年OUT売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[当年OUT売上金額時間帯1] = ROUND(当年OUT売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[当年OUT売上金額時間帯2] = ROUND(当年OUT売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[当年OUT売上金額時間帯3] = ROUND(当年OUT売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[前年平日売上金額時間帯1] = ROUND(前年平日売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[前年平日売上金額時間帯2] = ROUND(前年平日売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[前年平日売上金額時間帯3] = ROUND(前年平日売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[当年平日売上金額時間帯1] = ROUND(当年平日売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[当年平日売上金額時間帯2] = ROUND(当年平日売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[当年平日売上金額時間帯3] = ROUND(当年平日売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[前年土売上金額時間帯1] = ROUND(前年土売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[前年土売上金額時間帯2] = ROUND(前年土売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[前年土売上金額時間帯3] = ROUND(前年土売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[当年土売上金額時間帯1] = ROUND(当年土売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[当年土売上金額時間帯2] = ROUND(当年土売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[当年土売上金額時間帯3] = ROUND(当年土売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[前年日祝売上金額時間帯1] = ROUND(前年日祝売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[前年日祝売上金額時間帯2] = ROUND(前年日祝売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[前年日祝売上金額時間帯3] = ROUND(前年日祝売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[当年日祝売上金額時間帯1] = ROUND(当年日祝売上金額時間帯1/1000, 0)"
	xStr = xStr & ",[当年日祝売上金額時間帯2] = ROUND(当年日祝売上金額時間帯2/1000, 0)"
	xStr = xStr & ",[当年日祝売上金額時間帯3] = ROUND(当年日祝売上金額時間帯3/1000, 0)"
	xStr = xStr & ",[前年客単価] = CASE WHEN ISNULL(前年客数,0) = 0 THEN 0 ELSE ROUND(前年売上金額/前年客数,0) END"
	xStr = xStr & ",[当年客単価] = CASE WHEN ISNULL(当年客数,0) = 0 THEN 0 ELSE ROUND(当年売上金額/当年客数,0) END"
	xStr = xStr & ",[前年客単価IN] = CASE WHEN ISNULL(前年客数IN,0) = 0 THEN 0 ELSE ROUND(前年売上金額IN/前年客数IN,0) END"
	xStr = xStr & ",[前年客単価OUT] = CASE WHEN ISNULL(前年客数OUT,0) = 0 THEN 0 ELSE ROUND(前年売上金額OUT/前年客数OUT,0) END"
	xStr = xStr & ",[当年客単価IN] = CASE WHEN ISNULL(当年客数IN,0) = 0 THEN 0 ELSE ROUND(当年売上金額IN/当年客数IN,0) END"
	xStr = xStr & ",[当年客単価OUT] = CASE WHEN ISNULL(当年客数OUT,0) = 0 THEN 0 ELSE ROUND(当年売上金額OUT/当年客数OUT,0) END"
	xStr = xStr & ",[前年客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年客数時間帯1,0) = 0 THEN 0 ELSE ROUND(前年売上金額時間帯1/前年客数時間帯1,0) END END"
	xStr = xStr & ",[前年客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年客数時間帯2,0) = 0 THEN 0 ELSE ROUND(前年売上金額時間帯2/前年客数時間帯2,0) END END"
	xStr = xStr & ",[前年客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年客数時間帯3,0) = 0 THEN 0 ELSE ROUND(前年売上金額時間帯3/前年客数時間帯3,0) END END"
	xStr = xStr & ",[当年客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年客数時間帯1,0) = 0 THEN 0 ELSE ROUND(当年売上金額時間帯1/当年客数時間帯1,0) END END"
	xStr = xStr & ",[当年客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年客数時間帯2,0) = 0 THEN 0 ELSE ROUND(当年売上金額時間帯2/当年客数時間帯2,0) END END"
	xStr = xStr & ",[当年客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年客数時間帯3,0) = 0 THEN 0 ELSE ROUND(当年売上金額時間帯3/当年客数時間帯3,0) END END"
	xStr = xStr & ",[前年IN客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年IN客数時間帯1,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額時間帯1/前年IN客数時間帯1,0) END END"
	xStr = xStr & ",[前年IN客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年IN客数時間帯2,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額時間帯2/前年IN客数時間帯2,0) END END"
	xStr = xStr & ",[前年IN客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年IN客数時間帯3,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額時間帯3/前年IN客数時間帯3,0) END END"
	xStr = xStr & ",[当年IN客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年IN客数時間帯1,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額時間帯1/当年IN客数時間帯1,0) END END"
	xStr = xStr & ",[当年IN客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年IN客数時間帯2,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額時間帯2/当年IN客数時間帯2,0) END END"
	xStr = xStr & ",[当年IN客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年IN客数時間帯3,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額時間帯3/当年IN客数時間帯3,0) END END"
	xStr = xStr & ",[前年OUT客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年OUT客数時間帯1,0) = 0 THEN 0 ELSE ROUND(前年OUT売上金額時間帯1/前年OUT客数時間帯1,0) END END"
	xStr = xStr & ",[前年OUT客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年OUT客数時間帯2,0) = 0 THEN 0 ELSE ROUND(前年OUT売上金額時間帯2/前年OUT客数時間帯2,0) END END"
	xStr = xStr & ",[前年OUT客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年OUT客数時間帯3,0) = 0 THEN 0 ELSE ROUND(前年OUT売上金額時間帯3/前年OUT客数時間帯3,0) END END"
	xStr = xStr & ",[当年OUT客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年OUT客数時間帯1,0) = 0 THEN 0 ELSE ROUND(当年OUT売上金額時間帯1/当年OUT客数時間帯1,0) END END"
	xStr = xStr & ",[当年OUT客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年OUT客数時間帯2,0) = 0 THEN 0 ELSE ROUND(当年OUT売上金額時間帯2/当年OUT客数時間帯2,0) END END"
	xStr = xStr & ",[当年OUT客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年OUT客数時間帯3,0) = 0 THEN 0 ELSE ROUND(当年OUT売上金額時間帯3/当年OUT客数時間帯3,0) END END"
	xStr = xStr & ",[前年客単価平日] = CASE WHEN ISNULL(前年客数平日,0) = 0 THEN 0 ELSE ROUND(前年売上金額平日/前年客数平日,0) END"
	xStr = xStr & ",[前年客単価土] = CASE WHEN ISNULL(前年客数土,0) = 0 THEN 0 ELSE ROUND(前年売上金額土/前年客数土,0) END"
	xStr = xStr & ",[前年客単価日祝] = CASE WHEN ISNULL(前年客数日祝,0) = 0 THEN 0 ELSE ROUND(前年売上金額日祝/前年客数日祝,0) END"
	xStr = xStr & ",[当年客単価平日] = CASE WHEN ISNULL(当年客数平日,0) = 0 THEN 0 ELSE ROUND(当年売上金額平日/当年客数平日,0) END"
	xStr = xStr & ",[当年客単価土] = CASE WHEN ISNULL(当年客数土,0) = 0 THEN 0 ELSE ROUND(当年売上金額土/当年客数土,0) END"
	xStr = xStr & ",[当年客単価日祝] = CASE WHEN ISNULL(当年客数日祝,0) = 0 THEN 0 ELSE ROUND(当年売上金額日祝/当年客数日祝,0) END"
	xStr = xStr & ",[前年IN客単価平日] = CASE WHEN ISNULL(前年IN客数平日,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額平日/前年IN客数平日,0) END"
	xStr = xStr & ",[前年IN客単価土] = CASE WHEN ISNULL(前年IN客数土,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額土/前年IN客数土,0) END"
	xStr = xStr & ",[前年IN客単価日祝] = CASE WHEN ISNULL(前年IN客数日祝,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額日祝/前年IN客数日祝,0) END"
	xStr = xStr & ",[当年IN客単価平日] = CASE WHEN ISNULL(当年IN客数平日,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額平日/当年IN客数平日,0) END"
	xStr = xStr & ",[当年IN客単価土] = CASE WHEN ISNULL(当年IN客数土,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額土/当年IN客数土,0) END"
	xStr = xStr & ",[当年IN客単価日祝] = CASE WHEN ISNULL(当年IN客数日祝,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額日祝/当年IN客数日祝,0) END"
	xStr = xStr & ",[前年OUT客単価平日] = CASE WHEN ISNULL(前年OUT客数平日,0) = 0 THEN 0 ELSE ROUND(前年OUT売上金額平日/前年OUT客数平日,0) END"
	xStr = xStr & ",[前年OUT客単価土] = CASE WHEN ISNULL(前年OUT客数土,0) = 0 THEN 0 ELSE ROUND(前年OUT売上金額土/前年OUT客数土,0) END"
	xStr = xStr & ",[前年OUT客単価日祝] = CASE WHEN ISNULL(前年OUT客数日祝,0) = 0 THEN 0 ELSE ROUND(前年OUT売上金額日祝/前年OUT客数日祝,0) END"
	xStr = xStr & ",[当年OUT客単価平日] = CASE WHEN ISNULL(当年OUT客数平日,0) = 0 THEN 0 ELSE ROUND(当年OUT売上金額平日/当年OUT客数平日,0) END"
	xStr = xStr & ",[当年OUT客単価土] = CASE WHEN ISNULL(当年OUT客数土,0) = 0 THEN 0 ELSE ROUND(当年OUT売上金額土/当年OUT客数土,0) END"
	xStr = xStr & ",[当年OUT客単価日祝] = CASE WHEN ISNULL(当年OUT客数日祝,0) = 0 THEN 0 ELSE ROUND(当年OUT売上金額日祝/当年OUT客数日祝,0) END"
	xStr = xStr & ",[前年平日客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年平日客数時間帯1,0) = 0 THEN 0 ELSE ROUND(前年平日売上金額時間帯1/前年平日客数時間帯1,0) END END"
	xStr = xStr & ",[前年平日客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年平日客数時間帯2,0) = 0 THEN 0 ELSE ROUND(前年平日売上金額時間帯2/前年平日客数時間帯2,0) END END"
	xStr = xStr & ",[前年平日客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年平日客数時間帯3,0) = 0 THEN 0 ELSE ROUND(前年平日売上金額時間帯3/前年平日客数時間帯3,0) END END"
	xStr = xStr & ",[当年平日客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年平日客数時間帯1,0) = 0 THEN 0 ELSE ROUND(当年平日売上金額時間帯1/当年平日客数時間帯1,0) END END"
	xStr = xStr & ",[当年平日客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年平日客数時間帯2,0) = 0 THEN 0 ELSE ROUND(当年平日売上金額時間帯2/当年平日客数時間帯2,0) END END"
	xStr = xStr & ",[当年平日客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年平日客数時間帯3,0) = 0 THEN 0 ELSE ROUND(当年平日売上金額時間帯3/当年平日客数時間帯3,0) END END"
	xStr = xStr & ",[前年土客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年土客数時間帯1,0) = 0 THEN 0 ELSE ROUND(前年土売上金額時間帯1/前年土客数時間帯1,0) END END"
	xStr = xStr & ",[前年土客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年土客数時間帯2,0) = 0 THEN 0 ELSE ROUND(前年土売上金額時間帯2/前年土客数時間帯2,0) END END"
	xStr = xStr & ",[前年土客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年土客数時間帯3,0) = 0 THEN 0 ELSE ROUND(前年土売上金額時間帯3/前年土客数時間帯3,0) END END"
	xStr = xStr & ",[当年土客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年土客数時間帯1,0) = 0 THEN 0 ELSE ROUND(当年土売上金額時間帯1/当年土客数時間帯1,0) END END"
	xStr = xStr & ",[当年土客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年土客数時間帯2,0) = 0 THEN 0 ELSE ROUND(当年土売上金額時間帯2/当年土客数時間帯2,0) END END"
	xStr = xStr & ",[当年土客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年土客数時間帯3,0) = 0 THEN 0 ELSE ROUND(当年土売上金額時間帯3/当年土客数時間帯3,0) END END"
	xStr = xStr & ",[前年日祝客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年日祝客数時間帯1,0) = 0 THEN 0 ELSE ROUND(前年日祝売上金額時間帯1/前年日祝客数時間帯1,0) END END"
	xStr = xStr & ",[前年日祝客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年日祝客数時間帯2,0) = 0 THEN 0 ELSE ROUND(前年日祝売上金額時間帯2/前年日祝客数時間帯2,0) END END"
	xStr = xStr & ",[前年日祝客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年日祝客数時間帯3,0) = 0 THEN 0 ELSE ROUND(前年日祝売上金額時間帯3/前年日祝客数時間帯3,0) END END"
	xStr = xStr & ",[当年日祝客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年日祝客数時間帯1,0) = 0 THEN 0 ELSE ROUND(当年日祝売上金額時間帯1/当年日祝客数時間帯1,0) END END"
	xStr = xStr & ",[当年日祝客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年日祝客数時間帯2,0) = 0 THEN 0 ELSE ROUND(当年日祝売上金額時間帯2/当年日祝客数時間帯2,0) END END"
	xStr = xStr & ",[当年日祝客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年日祝客数時間帯3,0) = 0 THEN 0 ELSE ROUND(当年日祝売上金額時間帯3/当年日祝客数時間帯3,0) END END"
	xStr = xStr & ",[前年TO比率] = CASE WHEN ISNULL(前年時間売上金額,0) = 0 THEN 0 ELSE ROUND(前年売上金額OUT/前年時間売上金額*100,1) END"
	xStr = xStr & ",[当年TO比率] = CASE WHEN ISNULL(当年時間売上金額,0) = 0 THEN 0 ELSE ROUND(当年売上金額OUT/当年時間売上金額*100,1) END"
	xStr = xStr & ",[前年平均皿数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年IN客数時間帯1,0) = 0 THEN 0 ELSE ROUND(前年数量時間帯1/前年IN客数時間帯1,1) END END"
	xStr = xStr & ",[前年平均皿数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年IN客数時間帯2,0) = 0 THEN 0 ELSE ROUND(前年数量時間帯2/前年IN客数時間帯2,1) END END"
	xStr = xStr & ",[前年平均皿数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年IN客数時間帯3,0) = 0 THEN 0 ELSE ROUND(前年数量時間帯3/前年IN客数時間帯3,1) END END"
	xStr = xStr & ",[前年平均皿数全体] = CASE WHEN ISNULL(前年客数IN,0) = 0 THEN 0 ELSE ROUND(前年数量/前年客数IN,1) END"
	xStr = xStr & ",[当年平均皿数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年IN客数時間帯1,0) = 0 THEN 0 ELSE ROUND(当年数量時間帯1/当年IN客数時間帯1,1) END END"
	xStr = xStr & ",[当年平均皿数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年IN客数時間帯2,0) = 0 THEN 0 ELSE ROUND(当年数量時間帯2/当年IN客数時間帯2,1) END END"
	xStr = xStr & ",[当年平均皿数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年IN客数時間帯3,0) = 0 THEN 0 ELSE ROUND(当年数量時間帯3/当年IN客数時間帯3,1) END END"
	xStr = xStr & ",[当年平均皿数全体] = CASE WHEN ISNULL(当年客数IN,0) = 0 THEN 0 ELSE ROUND(当年数量/当年客数IN,1) END"
	xStr = xStr & ",[前年平均皿単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年数量時間帯1,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額時間帯1/前年数量時間帯1,1) END END"
	xStr = xStr & ",[前年平均皿単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年数量時間帯2,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額時間帯2/前年数量時間帯2,1) END END"
	xStr = xStr & ",[前年平均皿単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(前年数量時間帯3,0) = 0 THEN 0 ELSE ROUND(前年IN売上金額時間帯3/前年数量時間帯3,1) END END"
	xStr = xStr & ",[前年平均皿単価全体] = CASE WHEN ISNULL(前年数量,0) = 0 THEN 0 ELSE ROUND(前年売上金額IN/前年数量,1) END"
	xStr = xStr & ",[当年平均皿単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年数量時間帯1,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額時間帯1/当年数量時間帯1,1) END END"
	xStr = xStr & ",[当年平均皿単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年数量時間帯2,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額時間帯2/当年数量時間帯2,1) END END"
	xStr = xStr & ",[当年平均皿単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL(当年数量時間帯3,0) = 0 THEN 0 ELSE ROUND(当年IN売上金額時間帯3/当年数量時間帯3,1) END END"
	xStr = xStr & ",[当年平均皿単価全体] = CASE WHEN ISNULL(当年数量,0) = 0 THEN 0 ELSE ROUND(当年売上金額IN/当年数量,1) END"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkTanka(default_Control.asp):", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkTanka(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkTanka = True
	
End Function


Function afUpdateWorkDiffAndZennenRate(ByVal vstrWorkCreateDate)
'************************************************************************
'*	関数名			: Function afUpdateWorkDiffAndZennenRate
'*	機能概要		: SVA_売上詳細分析ワークの差/前年比計算処理
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkDiffAndZennenRate = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [SVA_売上詳細分析] SET"
	xStr = xStr & " [差売上金額] = [当年売上金額] - [前年売上金額]"
	xStr = xStr & ",[差客数] = [当年客数] - [前年客数]"
	xStr = xStr & ",[差客単価] = [当年客単価] - [前年客単価]"
	xStr = xStr & ",[前年比売上金額] = CASE WHEN ISNULL([前年売上金額],0) = 0 THEN 0 ELSE ROUND([当年売上金額]/[前年売上金額] * 100, 1) END"
	xStr = xStr & ",[前年比客数] = CASE WHEN ISNULL([前年客数],0) = 0 THEN 0 ELSE ROUND([当年客数]/[前年客数] * 100, 1) END"
	xStr = xStr & ",[前年比客単価] = CASE WHEN ISNULL([前年客単価],0) = 0 THEN 0 ELSE ROUND([当年客単価]/[前年客単価] * 100, 1) END"
	xStr = xStr & ",[差営業日数平日] = [当年営業日数平日] - [前年営業日数平日]"
	xStr = xStr & ",[差営業日数土] = [当年営業日数土] - [前年営業日数土]"
	xStr = xStr & ",[差営業日数日祝] = [当年営業日数日祝] - [前年営業日数日祝]"
	xStr = xStr & ",[差営業日数合計] = [当年営業日数合計] - [前年営業日数合計]"
	xStr = xStr & ",[差売上金額IN] = [当年売上金額IN] - [前年売上金額IN]"
	xStr = xStr & ",[差売上金額OUT] = [当年売上金額OUT] - [前年売上金額OUT]"
	xStr = xStr & ",[差客数IN] = [当年客数IN] - [前年客数IN]"
	xStr = xStr & ",[差客数OUT] = [当年客数OUT] - [前年客数OUT]"
	xStr = xStr & ",[差客単価IN] = [当年客単価IN] - [前年客単価IN]"
	xStr = xStr & ",[差客単価OUT] = [当年客単価OUT] - [前年客単価OUT]"
	xStr = xStr & ",[前年比売上金額IN] = CASE WHEN ISNULL([前年売上金額IN],0) = 0 THEN 0 ELSE ROUND([当年売上金額IN]/[前年売上金額IN] * 100, 1) END"
	xStr = xStr & ",[前年比売上金額OUT] = CASE WHEN ISNULL([前年売上金額OUT],0) = 0 THEN 0 ELSE ROUND([当年売上金額OUT]/[前年売上金額OUT] * 100, 1) END"
	xStr = xStr & ",[前年比客数IN] = CASE WHEN ISNULL([前年客数IN],0) = 0 THEN 0 ELSE ROUND([当年客数IN]/[前年客数IN] * 100, 1) END"
	xStr = xStr & ",[前年比客数OUT] = CASE WHEN ISNULL([前年客数OUT],0) = 0 THEN 0 ELSE ROUND([当年客数OUT]/[前年客数OUT] * 100, 1) END"
	xStr = xStr & ",[前年比客単価IN] = CASE WHEN ISNULL([前年客単価IN],0) = 0 THEN 0 ELSE ROUND([当年客単価IN]/[前年客単価IN] * 100, 1) END"
	xStr = xStr & ",[前年比客単価OUT] = CASE WHEN ISNULL([前年客単価OUT],0) = 0 THEN 0 ELSE ROUND([当年客単価OUT]/[前年客単価OUT] * 100, 1) END"
	xStr = xStr & ",[差TO比率] = [当年TO比率] - [前年TO比率]"
	xStr = xStr & ",[差売上金額時間帯1] = [当年売上金額時間帯1] - [前年売上金額時間帯1]"
	xStr = xStr & ",[差売上金額時間帯2] = [当年売上金額時間帯2] - [前年売上金額時間帯2]"
	xStr = xStr & ",[差売上金額時間帯3] = [当年売上金額時間帯3] - [前年売上金額時間帯3]"
	xStr = xStr & ",[差客数時間帯1] = [当年客数時間帯1] - [前年客数時間帯1]"
	xStr = xStr & ",[差客数時間帯2] = [当年客数時間帯2] - [前年客数時間帯2]"
	xStr = xStr & ",[差客数時間帯3] = [当年客数時間帯3] - [前年客数時間帯3]"
	xStr = xStr & ",[差客単価時間帯1] = [当年客単価時間帯1] - [前年客単価時間帯1]"
	xStr = xStr & ",[差客単価時間帯2] = [当年客単価時間帯2] - [前年客単価時間帯2]"
	xStr = xStr & ",[差客単価時間帯3] = [当年客単価時間帯3] - [前年客単価時間帯3]"
	xStr = xStr & ",[前年比売上金額時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年売上金額時間帯1],0) = 0 THEN 0 ELSE ROUND([当年売上金額時間帯1]/[前年売上金額時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比売上金額時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年売上金額時間帯2],0) = 0 THEN 0 ELSE ROUND([当年売上金額時間帯2]/[前年売上金額時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比売上金額時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年売上金額時間帯3],0) = 0 THEN 0 ELSE ROUND([当年売上金額時間帯3]/[前年売上金額時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比客数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年客数時間帯1],0) = 0 THEN 0 ELSE ROUND([当年客数時間帯1]/[前年客数時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比客数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年客数時間帯2],0) = 0 THEN 0 ELSE ROUND([当年客数時間帯2]/[前年客数時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比客数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年客数時間帯3],0) = 0 THEN 0 ELSE ROUND([当年客数時間帯3]/[前年客数時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年客単価時間帯1],0) = 0 THEN 0 ELSE ROUND([当年客単価時間帯1]/[前年客単価時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年客単価時間帯2],0) = 0 THEN 0 ELSE ROUND([当年客単価時間帯2]/[前年客単価時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年客単価時間帯3],0) = 0 THEN 0 ELSE ROUND([当年客単価時間帯3]/[前年客単価時間帯3] * 100, 1) END END"
	xStr = xStr & ",[差IN売上金額時間帯1] = [当年IN売上金額時間帯1] - [前年IN売上金額時間帯1]"
	xStr = xStr & ",[差IN売上金額時間帯2] = [当年IN売上金額時間帯2] - [前年IN売上金額時間帯2]"
	xStr = xStr & ",[差IN売上金額時間帯3] = [当年IN売上金額時間帯3] - [前年IN売上金額時間帯3]"
	xStr = xStr & ",[差IN客数時間帯1] = [当年IN客数時間帯1] - [前年IN客数時間帯1]"
	xStr = xStr & ",[差IN客数時間帯2] = [当年IN客数時間帯2] - [前年IN客数時間帯2]"
	xStr = xStr & ",[差IN客数時間帯3] = [当年IN客数時間帯3] - [前年IN客数時間帯3]"
	xStr = xStr & ",[差IN客単価時間帯1] = [当年IN客単価時間帯1] - [前年IN客単価時間帯1]"
	xStr = xStr & ",[差IN客単価時間帯2] = [当年IN客単価時間帯2] - [前年IN客単価時間帯2]"
	xStr = xStr & ",[差IN客単価時間帯3] = [当年IN客単価時間帯3] - [前年IN客単価時間帯3]"
	xStr = xStr & ",[前年比IN売上金額時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN売上金額時間帯1],0) = 0 THEN 0 ELSE ROUND([当年IN売上金額時間帯1]/[前年IN売上金額時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比IN売上金額時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN売上金額時間帯2],0) = 0 THEN 0 ELSE ROUND([当年IN売上金額時間帯2]/[前年IN売上金額時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比IN売上金額時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN売上金額時間帯3],0) = 0 THEN 0 ELSE ROUND([当年IN売上金額時間帯3]/[前年IN売上金額時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比IN客数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN客数時間帯1],0) = 0 THEN 0 ELSE ROUND([当年IN客数時間帯1]/[前年IN客数時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比IN客数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN客数時間帯2],0) = 0 THEN 0 ELSE ROUND([当年IN客数時間帯2]/[前年IN客数時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比IN客数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN客数時間帯3],0) = 0 THEN 0 ELSE ROUND([当年IN客数時間帯3]/[前年IN客数時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比IN客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN客単価時間帯1],0) = 0 THEN 0 ELSE ROUND([当年IN客単価時間帯1]/[前年IN客単価時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比IN客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN客単価時間帯2],0) = 0 THEN 0 ELSE ROUND([当年IN客単価時間帯2]/[前年IN客単価時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比IN客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年IN客単価時間帯3],0) = 0 THEN 0 ELSE ROUND([当年IN客単価時間帯3]/[前年IN客単価時間帯3] * 100, 1) END END"
	xStr = xStr & ",[差OUT売上金額時間帯1] = [当年OUT売上金額時間帯1] - [前年OUT売上金額時間帯1]"
	xStr = xStr & ",[差OUT売上金額時間帯2] = [当年OUT売上金額時間帯2] - [前年OUT売上金額時間帯2]"
	xStr = xStr & ",[差OUT売上金額時間帯3] = [当年OUT売上金額時間帯3] - [前年OUT売上金額時間帯3]"
	xStr = xStr & ",[差OUT客数時間帯1] = [当年OUT客数時間帯1] - [前年OUT客数時間帯1]"
	xStr = xStr & ",[差OUT客数時間帯2] = [当年OUT客数時間帯2] - [前年OUT客数時間帯2]"
	xStr = xStr & ",[差OUT客数時間帯3] = [当年OUT客数時間帯3] - [前年OUT客数時間帯3]"
	xStr = xStr & ",[差OUT客単価時間帯1] = [当年OUT客単価時間帯1] - [前年OUT客単価時間帯1]"
	xStr = xStr & ",[差OUT客単価時間帯2] = [当年OUT客単価時間帯2] - [前年OUT客単価時間帯2]"
	xStr = xStr & ",[差OUT客単価時間帯3] = [当年OUT客単価時間帯3] - [前年OUT客単価時間帯3]"
	xStr = xStr & ",[前年比OUT売上金額時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT売上金額時間帯1],0) = 0 THEN 0 ELSE ROUND([当年OUT売上金額時間帯1]/[前年OUT売上金額時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT売上金額時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT売上金額時間帯2],0) = 0 THEN 0 ELSE ROUND([当年OUT売上金額時間帯2]/[前年OUT売上金額時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT売上金額時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT売上金額時間帯3],0) = 0 THEN 0 ELSE ROUND([当年OUT売上金額時間帯3]/[前年OUT売上金額時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT客数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT客数時間帯1],0) = 0 THEN 0 ELSE ROUND([当年OUT客数時間帯1]/[前年OUT客数時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT客数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT客数時間帯2],0) = 0 THEN 0 ELSE ROUND([当年OUT客数時間帯2]/[前年OUT客数時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT客数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT客数時間帯3],0) = 0 THEN 0 ELSE ROUND([当年OUT客数時間帯3]/[前年OUT客数時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT客単価時間帯1],0) = 0 THEN 0 ELSE ROUND([当年OUT客単価時間帯1]/[前年OUT客単価時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT客単価時間帯2],0) = 0 THEN 0 ELSE ROUND([当年OUT客単価時間帯2]/[前年OUT客単価時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比OUT客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年OUT客単価時間帯3],0) = 0 THEN 0 ELSE ROUND([当年OUT客単価時間帯3]/[前年OUT客単価時間帯3] * 100, 1) END END"
	xStr = xStr & ",[差平均皿数時間帯1] = [当年平均皿数時間帯1] - [前年平均皿数時間帯1]"
	xStr = xStr & ",[差平均皿数時間帯2] = [当年平均皿数時間帯2] - [前年平均皿数時間帯2]"
	xStr = xStr & ",[差平均皿数時間帯3] = [当年平均皿数時間帯3] - [前年平均皿数時間帯3]"
	xStr = xStr & ",[差平均皿数全体] = [当年平均皿数全体] - [前年平均皿数全体]"
	xStr = xStr & ",[前年比平均皿数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平均皿数時間帯1],0) = 0 THEN 0 ELSE ROUND([当年平均皿数時間帯1]/[前年平均皿数時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比平均皿数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平均皿数時間帯2],0) = 0 THEN 0 ELSE ROUND([当年平均皿数時間帯2]/[前年平均皿数時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比平均皿数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平均皿数時間帯3],0) = 0 THEN 0 ELSE ROUND([当年平均皿数時間帯3]/[前年平均皿数時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比平均皿数全体] = CASE WHEN ISNULL([前年平均皿数全体],0) = 0 THEN 0 ELSE ROUND([当年平均皿数全体]/[前年平均皿数全体] * 100, 1) END"
	xStr = xStr & ",[差平均皿単価時間帯1] = [当年平均皿単価時間帯1] - [前年平均皿単価時間帯1]"
	xStr = xStr & ",[差平均皿単価時間帯2] = [当年平均皿単価時間帯2] - [前年平均皿単価時間帯2]"
	xStr = xStr & ",[差平均皿単価時間帯3] = [当年平均皿単価時間帯3] - [前年平均皿単価時間帯3]"
	xStr = xStr & ",[差平均皿単価全体] = [当年平均皿単価全体] - [前年平均皿単価全体]"
	xStr = xStr & ",[前年比平均皿単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平均皿単価時間帯1],0) = 0 THEN 0 ELSE ROUND([当年平均皿単価時間帯1]/[前年平均皿単価時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比平均皿単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平均皿単価時間帯2],0) = 0 THEN 0 ELSE ROUND([当年平均皿単価時間帯2]/[前年平均皿単価時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比平均皿単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平均皿単価時間帯3],0) = 0 THEN 0 ELSE ROUND([当年平均皿単価時間帯3]/[前年平均皿単価時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比平均皿単価全体] = CASE WHEN ISNULL([前年平均皿単価全体],0) = 0 THEN 0 ELSE ROUND([当年平均皿単価全体]/[前年平均皿単価全体] * 100, 1) END"
	xStr = xStr & ",[差売上金額平日] = [当年売上金額平日] - [前年売上金額平日]"
	xStr = xStr & ",[差売上金額土] = [当年売上金額土] - [前年売上金額土]"
	xStr = xStr & ",[差売上金額日祝] = [当年売上金額日祝] - [前年売上金額日祝]"
	xStr = xStr & ",[差客数平日] = [当年客数平日] - [前年客数平日]"
	xStr = xStr & ",[差客数土] = [当年客数土] - [前年客数土]"
	xStr = xStr & ",[差客数日祝] = [当年客数日祝] - [前年客数日祝]"
	xStr = xStr & ",[差客単価平日] = [当年客単価平日] - [前年客単価平日]"
	xStr = xStr & ",[差客単価土] = [当年客単価土] - [前年客単価土]"
	xStr = xStr & ",[差客単価日祝] = [当年客単価日祝] - [前年客単価日祝]"
	xStr = xStr & ",[前年比売上金額平日] = CASE WHEN ISNULL([前年売上金額平日],0) = 0 THEN 0 ELSE ROUND([当年売上金額平日]/[前年売上金額平日] * 100, 1) END"
	xStr = xStr & ",[前年比売上金額土] = CASE WHEN ISNULL([前年売上金額土],0) = 0 THEN 0 ELSE ROUND([当年売上金額土]/[前年売上金額土] * 100, 1) END"
	xStr = xStr & ",[前年比売上金額日祝] = CASE WHEN ISNULL([前年売上金額日祝],0) = 0 THEN 0 ELSE ROUND([当年売上金額日祝]/[前年売上金額日祝] * 100, 1) END"
	xStr = xStr & ",[前年比客数平日] = CASE WHEN ISNULL([前年客数平日],0) = 0 THEN 0 ELSE ROUND([当年客数平日]/[前年客数平日] * 100, 1) END"
	xStr = xStr & ",[前年比客数土] = CASE WHEN ISNULL([前年客数土],0) = 0 THEN 0 ELSE ROUND([当年客数土]/[前年客数土] * 100, 1) END"
	xStr = xStr & ",[前年比客数日祝] = CASE WHEN ISNULL([前年客数日祝],0) = 0 THEN 0 ELSE ROUND([当年客数日祝]/[前年客数日祝] * 100, 1) END"
	xStr = xStr & ",[前年比客単価平日] = CASE WHEN ISNULL([前年客単価平日],0) = 0 THEN 0 ELSE ROUND([当年客単価平日]/[前年客単価平日] * 100, 1) END"
	xStr = xStr & ",[前年比客単価土] = CASE WHEN ISNULL([前年客単価土],0) = 0 THEN 0 ELSE ROUND([当年客単価土]/[前年客単価土] * 100, 1) END"
	xStr = xStr & ",[前年比客単価日祝] = CASE WHEN ISNULL([前年客単価日祝],0) = 0 THEN 0 ELSE ROUND([当年客単価日祝]/[前年客単価日祝] * 100, 1) END"
	xStr = xStr & ",[差平均売上金額平日] = [当年平均売上金額平日] - [前年平均売上金額平日]"
	xStr = xStr & ",[差平均売上金額土] = [当年平均売上金額土] - [前年平均売上金額土]"
	xStr = xStr & ",[差平均売上金額日祝] = [当年平均売上金額日祝] - [前年平均売上金額日祝]"
	xStr = xStr & ",[差IN平均売上金額平日] = [当年IN平均売上金額平日] - [前年IN平均売上金額平日]"
	xStr = xStr & ",[差IN平均売上金額土] = [当年IN平均売上金額土] - [前年IN平均売上金額土]"
	xStr = xStr & ",[差IN平均売上金額日祝] = [当年IN平均売上金額日祝] - [前年IN平均売上金額日祝]"
	xStr = xStr & ",[差OUT平均売上金額平日] = [当年OUT平均売上金額平日] - [前年OUT平均売上金額平日]"
	xStr = xStr & ",[差OUT平均売上金額土] = [当年OUT平均売上金額土] - [前年OUT平均売上金額土]"
	xStr = xStr & ",[差OUT平均売上金額日祝] = [当年OUT平均売上金額日祝] - [前年OUT平均売上金額日祝]"
	xStr = xStr & ",[前年比平均売上金額平日] = CASE WHEN ISNULL([前年平均売上金額平日],0) = 0 THEN 0 ELSE ROUND([当年平均売上金額平日]/[前年平均売上金額平日] * 100, 1) END"
	xStr = xStr & ",[前年比平均売上金額土] = CASE WHEN ISNULL([前年平均売上金額土],0) = 0 THEN 0 ELSE ROUND([当年平均売上金額土]/[前年平均売上金額土] * 100, 1) END"
	xStr = xStr & ",[前年比平均売上金額日祝] = CASE WHEN ISNULL([前年平均売上金額日祝],0) = 0 THEN 0 ELSE ROUND([当年平均売上金額日祝]/[前年平均売上金額日祝] * 100, 1) END"
	xStr = xStr & ",[前年比IN平均売上金額平日] = CASE WHEN ISNULL([前年IN平均売上金額平日],0) = 0 THEN 0 ELSE ROUND([当年IN平均売上金額平日]/[前年IN平均売上金額平日] * 100, 1) END"
	xStr = xStr & ",[前年比IN平均売上金額土] = CASE WHEN ISNULL([前年IN平均売上金額土],0) = 0 THEN 0 ELSE ROUND([当年IN平均売上金額土]/[前年IN平均売上金額土] * 100, 1) END"
	xStr = xStr & ",[前年比IN平均売上金額日祝] = CASE WHEN ISNULL([前年IN平均売上金額日祝],0) = 0 THEN 0 ELSE ROUND([当年IN平均売上金額日祝]/[前年IN平均売上金額日祝] * 100, 1) END"
	xStr = xStr & ",[前年比OUT平均売上金額平日] = CASE WHEN ISNULL([前年OUT平均売上金額平日],0) = 0 THEN 0 ELSE ROUND([当年OUT平均売上金額平日]/[前年OUT平均売上金額平日] * 100, 1) END"
	xStr = xStr & ",[前年比OUT平均売上金額土] = CASE WHEN ISNULL([前年OUT平均売上金額土],0) = 0 THEN 0 ELSE ROUND([当年OUT平均売上金額土]/[前年OUT平均売上金額土] * 100, 1) END"
	xStr = xStr & ",[前年比OUT平均売上金額日祝] = CASE WHEN ISNULL([前年OUT平均売上金額日祝],0) = 0 THEN 0 ELSE ROUND([当年OUT平均売上金額日祝]/[前年OUT平均売上金額日祝] * 100, 1) END"
	xStr = xStr & ",[差IN売上金額平日] = [当年IN売上金額平日] - [前年IN売上金額平日]"
	xStr = xStr & ",[差IN売上金額土] = [当年IN売上金額土] - [前年IN売上金額土]"
	xStr = xStr & ",[差IN売上金額日祝] = [当年IN売上金額日祝] - [前年IN売上金額日祝]"
	xStr = xStr & ",[差IN客数平日] = [当年IN客数平日] - [前年IN客数平日]"
	xStr = xStr & ",[差IN客数土] = [当年IN客数土] - [前年IN客数土]"
	xStr = xStr & ",[差IN客数日祝] = [当年IN客数日祝] - [前年IN客数日祝]"
	xStr = xStr & ",[差IN客単価平日] = [当年IN客単価平日] - [前年IN客単価平日]"
	xStr = xStr & ",[差IN客単価土] = [当年IN客単価土] - [前年IN客単価土]"
	xStr = xStr & ",[差IN客単価日祝] = [当年IN客単価日祝] - [前年IN客単価日祝]"
	xStr = xStr & ",[前年比IN売上金額平日] = CASE WHEN ISNULL([前年IN売上金額平日],0) = 0 THEN 0 ELSE ROUND([当年IN売上金額平日]/[前年IN売上金額平日] * 100, 1) END"
	xStr = xStr & ",[前年比IN売上金額土] = CASE WHEN ISNULL([前年IN売上金額土],0) = 0 THEN 0 ELSE ROUND([当年IN売上金額土]/[前年IN売上金額土] * 100, 1) END"
	xStr = xStr & ",[前年比IN売上金額日祝] = CASE WHEN ISNULL([前年IN売上金額日祝],0) = 0 THEN 0 ELSE ROUND([当年IN売上金額日祝]/[前年IN売上金額日祝] * 100, 1) END"
	xStr = xStr & ",[前年比IN客数平日] = CASE WHEN ISNULL([前年IN客数平日],0) = 0 THEN 0 ELSE ROUND([当年IN客数平日]/[前年IN客数平日] * 100, 1) END"
	xStr = xStr & ",[前年比IN客数土] = CASE WHEN ISNULL([前年IN客数土],0) = 0 THEN 0 ELSE ROUND([当年IN客数土]/[前年IN客数土] * 100, 1) END"
	xStr = xStr & ",[前年比IN客数日祝] = CASE WHEN ISNULL([前年IN客数日祝],0) = 0 THEN 0 ELSE ROUND([当年IN客数日祝]/[前年IN客数日祝] * 100, 1) END"
	xStr = xStr & ",[前年比IN客単価平日] = CASE WHEN ISNULL([前年IN客単価平日],0) = 0 THEN 0 ELSE ROUND([当年IN客単価平日]/[前年IN客単価平日] * 100, 1) END"
	xStr = xStr & ",[前年比IN客単価土] = CASE WHEN ISNULL([前年IN客単価土],0) = 0 THEN 0 ELSE ROUND([当年IN客単価土]/[前年IN客単価土] * 100, 1) END"
	xStr = xStr & ",[前年比IN客単価日祝] = CASE WHEN ISNULL([前年IN客単価日祝],0) = 0 THEN 0 ELSE ROUND([当年IN客単価日祝]/[前年IN客単価日祝] * 100, 1) END"
	xStr = xStr & ",[差OUT売上金額平日] = [当年OUT売上金額平日] - [前年OUT売上金額平日]"
	xStr = xStr & ",[差OUT売上金額土] = [当年OUT売上金額土] - [前年OUT売上金額土]"
	xStr = xStr & ",[差OUT売上金額日祝] = [当年OUT売上金額日祝] - [前年OUT売上金額日祝]"
	xStr = xStr & ",[差OUT客数平日] = [当年OUT客数平日] - [前年OUT客数平日]"
	xStr = xStr & ",[差OUT客数土] = [当年OUT客数土] - [前年OUT客数土]"
	xStr = xStr & ",[差OUT客数日祝] = [当年OUT客数日祝] - [前年OUT客数日祝]"
	xStr = xStr & ",[差OUT客単価平日] = [当年OUT客単価平日] - [前年OUT客単価平日]"
	xStr = xStr & ",[差OUT客単価土] = [当年OUT客単価土] - [前年OUT客単価土]"
	xStr = xStr & ",[差OUT客単価日祝] = [当年OUT客単価日祝] - [前年OUT客単価日祝]"
	xStr = xStr & ",[前年比OUT売上金額平日] = CASE WHEN ISNULL([前年OUT売上金額平日],0) = 0 THEN 0 ELSE ROUND([当年OUT売上金額平日]/[前年OUT売上金額平日] * 100, 1) END"
	xStr = xStr & ",[前年比OUT売上金額土] = CASE WHEN ISNULL([前年OUT売上金額土],0) = 0 THEN 0 ELSE ROUND([当年OUT売上金額土]/[前年OUT売上金額土] * 100, 1) END"
	xStr = xStr & ",[前年比OUT売上金額日祝] = CASE WHEN ISNULL([前年OUT売上金額日祝],0) = 0 THEN 0 ELSE ROUND([当年OUT売上金額日祝]/[前年OUT売上金額日祝] * 100, 1) END"
	xStr = xStr & ",[前年比OUT客数平日] = CASE WHEN ISNULL([前年OUT客数平日],0) = 0 THEN 0 ELSE ROUND([当年OUT客数平日]/[前年OUT客数平日] * 100, 1) END"
	xStr = xStr & ",[前年比OUT客数土] = CASE WHEN ISNULL([前年OUT客数土],0) = 0 THEN 0 ELSE ROUND([当年OUT客数土]/[前年OUT客数土] * 100, 1) END"
	xStr = xStr & ",[前年比OUT客数日祝] = CASE WHEN ISNULL([前年OUT客数日祝],0) = 0 THEN 0 ELSE ROUND([当年OUT客数日祝]/[前年OUT客数日祝] * 100, 1) END"
	xStr = xStr & ",[前年比OUT客単価平日] = CASE WHEN ISNULL([前年OUT客単価平日],0) = 0 THEN 0 ELSE ROUND([当年OUT客単価平日]/[前年OUT客単価平日] * 100, 1) END"
	xStr = xStr & ",[前年比OUT客単価土] = CASE WHEN ISNULL([前年OUT客単価土],0) = 0 THEN 0 ELSE ROUND([当年OUT客単価土]/[前年OUT客単価土] * 100, 1) END"
	xStr = xStr & ",[前年比OUT客単価日祝] = CASE WHEN ISNULL([前年OUT客単価日祝],0) = 0 THEN 0 ELSE ROUND([当年OUT客単価日祝]/[前年OUT客単価日祝] * 100, 1) END"
	xStr = xStr & ",[差平日売上金額時間帯1] = [当年平日売上金額時間帯1] - [前年平日売上金額時間帯1]"
	xStr = xStr & ",[差平日売上金額時間帯2] = [当年平日売上金額時間帯2] - [前年平日売上金額時間帯2]"
	xStr = xStr & ",[差平日売上金額時間帯3] = [当年平日売上金額時間帯3] - [前年平日売上金額時間帯3]"
	xStr = xStr & ",[差平日客数時間帯1] = [当年平日客数時間帯1] - [前年平日客数時間帯1]"
	xStr = xStr & ",[差平日客数時間帯2] = [当年平日客数時間帯2] - [前年平日客数時間帯2]"
	xStr = xStr & ",[差平日客数時間帯3] = [当年平日客数時間帯3] - [前年平日客数時間帯3]"
	xStr = xStr & ",[差平日客単価時間帯1] = [当年平日客単価時間帯1] - [前年平日客単価時間帯1]"
	xStr = xStr & ",[差平日客単価時間帯2] = [当年平日客単価時間帯2] - [前年平日客単価時間帯2]"
	xStr = xStr & ",[差平日客単価時間帯3] = [当年平日客単価時間帯3] - [前年平日客単価時間帯3]"
	xStr = xStr & ",[前年比平日売上金額時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日売上金額時間帯1],0) = 0 THEN 0 ELSE ROUND([当年平日売上金額時間帯1]/[前年平日売上金額時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比平日売上金額時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日売上金額時間帯2],0) = 0 THEN 0 ELSE ROUND([当年平日売上金額時間帯2]/[前年平日売上金額時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比平日売上金額時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日売上金額時間帯3],0) = 0 THEN 0 ELSE ROUND([当年平日売上金額時間帯3]/[前年平日売上金額時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比平日客数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日客数時間帯1],0) = 0 THEN 0 ELSE ROUND([当年平日客数時間帯1]/[前年平日客数時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比平日客数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日客数時間帯2],0) = 0 THEN 0 ELSE ROUND([当年平日客数時間帯2]/[前年平日客数時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比平日客数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日客数時間帯3],0) = 0 THEN 0 ELSE ROUND([当年平日客数時間帯3]/[前年平日客数時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比平日客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日客単価時間帯1],0) = 0 THEN 0 ELSE ROUND([当年平日客単価時間帯1]/[前年平日客単価時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比平日客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日客単価時間帯2],0) = 0 THEN 0 ELSE ROUND([当年平日客単価時間帯2]/[前年平日客単価時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比平日客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年平日客単価時間帯3],0) = 0 THEN 0 ELSE ROUND([当年平日客単価時間帯3]/[前年平日客単価時間帯3] * 100, 1) END END"
	xStr = xStr & ",[差土売上金額時間帯1] = [当年土売上金額時間帯1] - [前年土売上金額時間帯1]"
	xStr = xStr & ",[差土売上金額時間帯2] = [当年土売上金額時間帯2] - [前年土売上金額時間帯2]"
	xStr = xStr & ",[差土売上金額時間帯3] = [当年土売上金額時間帯3] - [前年土売上金額時間帯3]"
	xStr = xStr & ",[差土客数時間帯1] = [当年土客数時間帯1] - [前年土客数時間帯1]"
	xStr = xStr & ",[差土客数時間帯2] = [当年土客数時間帯2] - [前年土客数時間帯2]"
	xStr = xStr & ",[差土客数時間帯3] = [当年土客数時間帯3] - [前年土客数時間帯3]"
	xStr = xStr & ",[差土客単価時間帯1] = [当年土客単価時間帯1] - [前年土客単価時間帯1]"
	xStr = xStr & ",[差土客単価時間帯2] = [当年土客単価時間帯2] - [前年土客単価時間帯2]"
	xStr = xStr & ",[差土客単価時間帯3] = [当年土客単価時間帯3] - [前年土客単価時間帯3]"
	xStr = xStr & ",[前年比土売上金額時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土売上金額時間帯1],0) = 0 THEN 0 ELSE ROUND([当年土売上金額時間帯1]/[前年土売上金額時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比土売上金額時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土売上金額時間帯2],0) = 0 THEN 0 ELSE ROUND([当年土売上金額時間帯2]/[前年土売上金額時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比土売上金額時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土売上金額時間帯3],0) = 0 THEN 0 ELSE ROUND([当年土売上金額時間帯3]/[前年土売上金額時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比土客数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土客数時間帯1],0) = 0 THEN 0 ELSE ROUND([当年土客数時間帯1]/[前年土客数時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比土客数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土客数時間帯2],0) = 0 THEN 0 ELSE ROUND([当年土客数時間帯2]/[前年土客数時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比土客数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土客数時間帯3],0) = 0 THEN 0 ELSE ROUND([当年土客数時間帯3]/[前年土客数時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比土客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土客単価時間帯1],0) = 0 THEN 0 ELSE ROUND([当年土客単価時間帯1]/[前年土客単価時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比土客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土客単価時間帯2],0) = 0 THEN 0 ELSE ROUND([当年土客単価時間帯2]/[前年土客単価時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比土客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年土客単価時間帯3],0) = 0 THEN 0 ELSE ROUND([当年土客単価時間帯3]/[前年土客単価時間帯3] * 100, 1) END END"
	xStr = xStr & ",[差日祝売上金額時間帯1] = [当年日祝売上金額時間帯1] - [前年日祝売上金額時間帯1]"
	xStr = xStr & ",[差日祝売上金額時間帯2] = [当年日祝売上金額時間帯2] - [前年日祝売上金額時間帯2]"
	xStr = xStr & ",[差日祝売上金額時間帯3] = [当年日祝売上金額時間帯3] - [前年日祝売上金額時間帯3]"
	xStr = xStr & ",[差日祝客数時間帯1] = [当年日祝客数時間帯1] - [前年日祝客数時間帯1]"
	xStr = xStr & ",[差日祝客数時間帯2] = [当年日祝客数時間帯2] - [前年日祝客数時間帯2]"
	xStr = xStr & ",[差日祝客数時間帯3] = [当年日祝客数時間帯3] - [前年日祝客数時間帯3]"
	xStr = xStr & ",[差日祝客単価時間帯1] = [当年日祝客単価時間帯1] - [前年日祝客単価時間帯1]"
	xStr = xStr & ",[差日祝客単価時間帯2] = [当年日祝客単価時間帯2] - [前年日祝客単価時間帯2]"
	xStr = xStr & ",[差日祝客単価時間帯3] = [当年日祝客単価時間帯3] - [前年日祝客単価時間帯3]"
	xStr = xStr & ",[前年比日祝売上金額時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝売上金額時間帯1],0) = 0 THEN 0 ELSE ROUND([当年日祝売上金額時間帯1]/[前年日祝売上金額時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝売上金額時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝売上金額時間帯2],0) = 0 THEN 0 ELSE ROUND([当年日祝売上金額時間帯2]/[前年日祝売上金額時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝売上金額時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝売上金額時間帯3],0) = 0 THEN 0 ELSE ROUND([当年日祝売上金額時間帯3]/[前年日祝売上金額時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝客数時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝客数時間帯1],0) = 0 THEN 0 ELSE ROUND([当年日祝客数時間帯1]/[前年日祝客数時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝客数時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝客数時間帯2],0) = 0 THEN 0 ELSE ROUND([当年日祝客数時間帯2]/[前年日祝客数時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝客数時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝客数時間帯3],0) = 0 THEN 0 ELSE ROUND([当年日祝客数時間帯3]/[前年日祝客数時間帯3] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝客単価時間帯1] = CASE WHEN 時間帯1 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝客単価時間帯1],0) = 0 THEN 0 ELSE ROUND([当年日祝客単価時間帯1]/[前年日祝客単価時間帯1] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝客単価時間帯2] = CASE WHEN 時間帯2 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝客単価時間帯2],0) = 0 THEN 0 ELSE ROUND([当年日祝客単価時間帯2]/[前年日祝客単価時間帯2] * 100, 1) END END"
	xStr = xStr & ",[前年比日祝客単価時間帯3] = CASE WHEN 時間帯3 IS NULL THEN NULL ELSE CASE WHEN ISNULL([前年日祝客単価時間帯3],0) = 0 THEN 0 ELSE ROUND([当年日祝客単価時間帯3]/[前年日祝客単価時間帯3] * 100, 1) END END"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkDiffAndZennenRate(default_Control.asp):", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkDiffAndZennenRate(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkDiffAndZennenRate = True
	
End Function



'************************************************************************
'*----- ワーク作成前提の関数
'************************************************************************


Function afGetTenpoNameList(ByVal vstrWorkCreateDate, ByVal vintShuturyoku, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTenpoNameList
'*	機能概要		: 店舗SELECTデータの取得処理
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vintShuturyoku :出力内容（0:店舗明細、1:総合計、2:店舗明細＋総合計）(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	
	afGetTenpoNameList = False
	
	If vintShuturyoku = 1 Then
		'総合計のみ
		ReDim Preserve rListTbl(3, 0)
		rListTbl(0, apTenpoNameCnt) = "999999999:99999"
		rListTbl(1, apTenpoNameCnt) = "★総合計★"
		rListTbl(2, apTenpoNameCnt) = "999999999"
		rListTbl(3, apTenpoNameCnt) = "99999"
		rListCnt = 1
	Else
		'SQL文
		xStr = "SELECT DISTINCT"
		xStr = xStr & " RIGHT('000000000' + CAST([企業CD] AS VARCHAR),9)+':'+RIGHT('00000' + CAST([店舗CD] AS VARCHAR),5) AS 企業店舗CD"
		xStr = xStr & ",[店舗名称]"
		xStr = xStr & ",CASE WHEN [企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE [企業CD] END"
		xStr = xStr & ",[店舗CD]"
		xStr = xStr & " FROM [SVA_売上詳細分析]"
		xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
		xStr = xStr & " AND [企業CD] < 999999999"
		If vintShuturyoku = 2 Then
			xStr = xStr & " UNION ALL"
			xStr = xStr & " SELECT"
			xStr = xStr & " '999999999:99999' AS 企業店舗CD"
			xStr = xStr & ",'★総合計★' AS 店舗名称"
			xStr = xStr & ",999999999"
			xStr = xStr & ",99999"
		End If
		xStr = xStr & " ORDER BY 3, 4"
		Call asOutputDebugModeSqlLogTxt("afGetTenpoNameList(default_Control.asp)", xStr)
		
		Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
		Case SQL_NG,SQL_DATA_NONE
			apstrMessage = MSG_ERR001
			apstrDetail = "afGetTenpoNameList(default_Control.asp):" & err.Description & "【SQL】" & xStr
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		Case Else
			'SQL_SUCCESS
		End Select
	End If
	
	afGetTenpoNameList = True
	
End Function


Function afGetGatsudoName(ByVal vstrExWkCreateDate, ByVal vlngKigyoCd, ByVal vintTouZenKbn, ByVal vstrGatsudo, ByRef rstrGatsudoName)
'************************************************************************
'*	関数名			: Function afGetGatsudoName
'*	機能概要		: 月度名称の取得処理
'*	引数			: ByVal vstrExWkCreateDate : 対象日ワーク作成日付(IN)
'*					: ByVal vlngKigyoCd        : 企業CD(IN)
'*					: ByVal vintTouZenKbn      : 当年前年区分(IN)
'*					: ByVal vstrGatsudo        : 対象月度(IN)
'*					: ByRef rstrGatsudoName ：月度名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	
	afGetGatsudoName = False
	
	If vlngKigyoCd = 999999999 Then
		rstrGatsudoName = Left(vstrGatsudo, 4) & "年" & Right(vstrGatsudo, 2) & "月度"
	Else
		'SQL文
		xStr = "SELECT"
		xStr = xStr & " '" & Left(vstrGatsudo, 4) & "年" & Right(vstrGatsudo, 2) & "月度　' + LEFT(期間F,4) + '年' + SUBSTRING(期間F,6,2) + '月' + RIGHT(期間F,2) + '日 ～ ' + LEFT(期間T,4) + '年' + SUBSTRING(期間T,6,2) + '月' + RIGHT(期間T,2) + '日'"
		xStr = xStr & "FROM ("
		xStr = xStr & "SELECT"
		xStr = xStr & " MIN(年月日) AS 期間F"
		xStr = xStr & ",MAX(年月日) AS 期間T"
		xStr = xStr & " FROM [WTA_売上詳細分析_対象日]"
		xStr = xStr & " WHERE SESSIONID = '" & apstrSessionId & "'"
		xStr = xStr & " AND 作成日時 = '" & vstrExWkCreateDate & "'"
		xStr = xStr & " AND 企業CD = " & vlngKigyoCd
		xStr = xStr & " AND 当年前年区分 = " & vintTouZenKbn
		xStr = xStr & ") AS TMP"
		Call asOutputDebugModeSqlLogTxt("afGetGatsudoName(default_Control.asp)", xStr)
		
		Select Case cfGetSearchData(xStr, rstrGatsudoName, False)
		Case SQL_NG,SQL_DATA_NONE
			apstrMessage = MSG_ERR001
			apstrDetail = "afGetGatsudoName(default_Control.asp):" & err.Description & "【SQL】" & xStr
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		Case Else
			'SQL_SUCCESS
		End Select
	End If
	
	afGetGatsudoName = True
	
End Function


Function afGetMeisaiDataList(ByVal vstrWorkCreateDate, ByVal vstrKigyoTenpoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetMeisaiDataList
'*	機能概要		: 表示データの取得処理
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrKigyoTenpoCd   : 企業店舗CD(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xlngKigyoCd
Dim xlngTenpoCd
	
	afGetMeisaiDataList = False
	
	xlngKigyoCd = CLng(Left(vstrKigyoTenpoCd ,9))
	xlngTenpoCd = CLng(Right(vstrKigyoTenpoCd ,5))
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[企業Lコード]"
	xStr = xStr & ",[企業L名称]"
	xStr = xStr & ",[企業Rラベル]"
	xStr = xStr & ",[企業Rコード]"
	xStr = xStr & ",[企業R名称]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[前年除外日]"
	xStr = xStr & ",[当年除外日]"
	xStr = xStr & ",[対象月度]"
	xStr = xStr & ",[時間帯1]"
	xStr = xStr & ",[時間帯2]"
	xStr = xStr & ",[時間帯3]"
	xStr = xStr & ",[前年売上金額]"
	xStr = xStr & ",[前年客数]"
	xStr = xStr & ",[前年客単価]"
	xStr = xStr & ",[当年売上金額]"
	xStr = xStr & ",[当年客数]"
	xStr = xStr & ",[当年客単価]"
	xStr = xStr & ",[差売上金額]"
	xStr = xStr & ",[差客数]"
	xStr = xStr & ",[差客単価]"
	xStr = xStr & ",[前年比売上金額]"
	xStr = xStr & ",[前年比客数]"
	xStr = xStr & ",[前年比客単価]"
	xStr = xStr & ",[前年営業日数平日]"
	xStr = xStr & ",[前年営業日数土]"
	xStr = xStr & ",[前年営業日数日祝]"
	xStr = xStr & ",[前年営業日数合計]"
	xStr = xStr & ",[当年営業日数平日]"
	xStr = xStr & ",[当年営業日数土]"
	xStr = xStr & ",[当年営業日数日祝]"
	xStr = xStr & ",[当年営業日数合計]"
	xStr = xStr & ",[差営業日数平日]"
	xStr = xStr & ",[差営業日数土]"
	xStr = xStr & ",[差営業日数日祝]"
	xStr = xStr & ",[差営業日数合計]"
	xStr = xStr & ",[前年売上金額IN]"
	xStr = xStr & ",[前年売上金額OUT]"
	xStr = xStr & ",[前年客数IN]"
	xStr = xStr & ",[前年客数OUT]"
	xStr = xStr & ",[前年客単価IN]"
	xStr = xStr & ",[前年客単価OUT]"
	xStr = xStr & ",[当年売上金額IN]"
	xStr = xStr & ",[当年売上金額OUT]"
	xStr = xStr & ",[当年客数IN]"
	xStr = xStr & ",[当年客数OUT]"
	xStr = xStr & ",[当年客単価IN]"
	xStr = xStr & ",[当年客単価OUT]"
	xStr = xStr & ",[差売上金額IN]"
	xStr = xStr & ",[差売上金額OUT]"
	xStr = xStr & ",[差客数IN]"
	xStr = xStr & ",[差客数OUT]"
	xStr = xStr & ",[差客単価IN]"
	xStr = xStr & ",[差客単価OUT]"
	xStr = xStr & ",[前年比売上金額IN]"
	xStr = xStr & ",[前年比売上金額OUT]"
	xStr = xStr & ",[前年比客数IN]"
	xStr = xStr & ",[前年比客数OUT]"
	xStr = xStr & ",[前年比客単価IN]"
	xStr = xStr & ",[前年比客単価OUT]"
	xStr = xStr & ",[前年TO比率]"
	xStr = xStr & ",[当年TO比率]"
	xStr = xStr & ",[差TO比率]"
	xStr = xStr & ",[前年売上金額時間帯1]"
	xStr = xStr & ",[前年売上金額時間帯2]"
	xStr = xStr & ",[前年売上金額時間帯3]"
	xStr = xStr & ",[前年客数時間帯1]"
	xStr = xStr & ",[前年客数時間帯2]"
	xStr = xStr & ",[前年客数時間帯3]"
	xStr = xStr & ",[前年客単価時間帯1]"
	xStr = xStr & ",[前年客単価時間帯2]"
	xStr = xStr & ",[前年客単価時間帯3]"
	xStr = xStr & ",[当年売上金額時間帯1]"
	xStr = xStr & ",[当年売上金額時間帯2]"
	xStr = xStr & ",[当年売上金額時間帯3]"
	xStr = xStr & ",[当年客数時間帯1]"
	xStr = xStr & ",[当年客数時間帯2]"
	xStr = xStr & ",[当年客数時間帯3]"
	xStr = xStr & ",[当年客単価時間帯1]"
	xStr = xStr & ",[当年客単価時間帯2]"
	xStr = xStr & ",[当年客単価時間帯3]"
	xStr = xStr & ",[差売上金額時間帯1]"
	xStr = xStr & ",[差売上金額時間帯2]"
	xStr = xStr & ",[差売上金額時間帯3]"
	xStr = xStr & ",[差客数時間帯1]"
	xStr = xStr & ",[差客数時間帯2]"
	xStr = xStr & ",[差客数時間帯3]"
	xStr = xStr & ",[差客単価時間帯1]"
	xStr = xStr & ",[差客単価時間帯2]"
	xStr = xStr & ",[差客単価時間帯3]"
	xStr = xStr & ",[前年比売上金額時間帯1]"
	xStr = xStr & ",[前年比売上金額時間帯2]"
	xStr = xStr & ",[前年比売上金額時間帯3]"
	xStr = xStr & ",[前年比客数時間帯1]"
	xStr = xStr & ",[前年比客数時間帯2]"
	xStr = xStr & ",[前年比客数時間帯3]"
	xStr = xStr & ",[前年比客単価時間帯1]"
	xStr = xStr & ",[前年比客単価時間帯2]"
	xStr = xStr & ",[前年比客単価時間帯3]"
	xStr = xStr & ",[前年IN売上金額時間帯1]"
	xStr = xStr & ",[前年IN売上金額時間帯2]"
	xStr = xStr & ",[前年IN売上金額時間帯3]"
	xStr = xStr & ",[前年IN客数時間帯1]"
	xStr = xStr & ",[前年IN客数時間帯2]"
	xStr = xStr & ",[前年IN客数時間帯3]"
	xStr = xStr & ",[前年IN客単価時間帯1]"
	xStr = xStr & ",[前年IN客単価時間帯2]"
	xStr = xStr & ",[前年IN客単価時間帯3]"
	xStr = xStr & ",[当年IN売上金額時間帯1]"
	xStr = xStr & ",[当年IN売上金額時間帯2]"
	xStr = xStr & ",[当年IN売上金額時間帯3]"
	xStr = xStr & ",[当年IN客数時間帯1]"
	xStr = xStr & ",[当年IN客数時間帯2]"
	xStr = xStr & ",[当年IN客数時間帯3]"
	xStr = xStr & ",[当年IN客単価時間帯1]"
	xStr = xStr & ",[当年IN客単価時間帯2]"
	xStr = xStr & ",[当年IN客単価時間帯3]"
	xStr = xStr & ",[差IN売上金額時間帯1]"
	xStr = xStr & ",[差IN売上金額時間帯2]"
	xStr = xStr & ",[差IN売上金額時間帯3]"
	xStr = xStr & ",[差IN客数時間帯1]"
	xStr = xStr & ",[差IN客数時間帯2]"
	xStr = xStr & ",[差IN客数時間帯3]"
	xStr = xStr & ",[差IN客単価時間帯1]"
	xStr = xStr & ",[差IN客単価時間帯2]"
	xStr = xStr & ",[差IN客単価時間帯3]"
	xStr = xStr & ",[前年比IN売上金額時間帯1]"
	xStr = xStr & ",[前年比IN売上金額時間帯2]"
	xStr = xStr & ",[前年比IN売上金額時間帯3]"
	xStr = xStr & ",[前年比IN客数時間帯1]"
	xStr = xStr & ",[前年比IN客数時間帯2]"
	xStr = xStr & ",[前年比IN客数時間帯3]"
	xStr = xStr & ",[前年比IN客単価時間帯1]"
	xStr = xStr & ",[前年比IN客単価時間帯2]"
	xStr = xStr & ",[前年比IN客単価時間帯3]"
	xStr = xStr & ",[前年OUT売上金額時間帯1]"
	xStr = xStr & ",[前年OUT売上金額時間帯2]"
	xStr = xStr & ",[前年OUT売上金額時間帯3]"
	xStr = xStr & ",[前年OUT客数時間帯1]"
	xStr = xStr & ",[前年OUT客数時間帯2]"
	xStr = xStr & ",[前年OUT客数時間帯3]"
	xStr = xStr & ",[前年OUT客単価時間帯1]"
	xStr = xStr & ",[前年OUT客単価時間帯2]"
	xStr = xStr & ",[前年OUT客単価時間帯3]"
	xStr = xStr & ",[当年OUT売上金額時間帯1]"
	xStr = xStr & ",[当年OUT売上金額時間帯2]"
	xStr = xStr & ",[当年OUT売上金額時間帯3]"
	xStr = xStr & ",[当年OUT客数時間帯1]"
	xStr = xStr & ",[当年OUT客数時間帯2]"
	xStr = xStr & ",[当年OUT客数時間帯3]"
	xStr = xStr & ",[当年OUT客単価時間帯1]"
	xStr = xStr & ",[当年OUT客単価時間帯2]"
	xStr = xStr & ",[当年OUT客単価時間帯3]"
	xStr = xStr & ",[差OUT売上金額時間帯1]"
	xStr = xStr & ",[差OUT売上金額時間帯2]"
	xStr = xStr & ",[差OUT売上金額時間帯3]"
	xStr = xStr & ",[差OUT客数時間帯1]"
	xStr = xStr & ",[差OUT客数時間帯2]"
	xStr = xStr & ",[差OUT客数時間帯3]"
	xStr = xStr & ",[差OUT客単価時間帯1]"
	xStr = xStr & ",[差OUT客単価時間帯2]"
	xStr = xStr & ",[差OUT客単価時間帯3]"
	xStr = xStr & ",[前年比OUT売上金額時間帯1]"
	xStr = xStr & ",[前年比OUT売上金額時間帯2]"
	xStr = xStr & ",[前年比OUT売上金額時間帯3]"
	xStr = xStr & ",[前年比OUT客数時間帯1]"
	xStr = xStr & ",[前年比OUT客数時間帯2]"
	xStr = xStr & ",[前年比OUT客数時間帯3]"
	xStr = xStr & ",[前年比OUT客単価時間帯1]"
	xStr = xStr & ",[前年比OUT客単価時間帯2]"
	xStr = xStr & ",[前年比OUT客単価時間帯3]"
	xStr = xStr & ",[前年平均皿数時間帯1]"
	xStr = xStr & ",[前年平均皿数時間帯2]"
	xStr = xStr & ",[前年平均皿数時間帯3]"
	xStr = xStr & ",[前年平均皿数全体]"
	xStr = xStr & ",[当年平均皿数時間帯1]"
	xStr = xStr & ",[当年平均皿数時間帯2]"
	xStr = xStr & ",[当年平均皿数時間帯3]"
	xStr = xStr & ",[当年平均皿数全体]"
	xStr = xStr & ",[差平均皿数時間帯1]"
	xStr = xStr & ",[差平均皿数時間帯2]"
	xStr = xStr & ",[差平均皿数時間帯3]"
	xStr = xStr & ",[差平均皿数全体]"
	xStr = xStr & ",[前年比平均皿数時間帯1]"
	xStr = xStr & ",[前年比平均皿数時間帯2]"
	xStr = xStr & ",[前年比平均皿数時間帯3]"
	xStr = xStr & ",[前年比平均皿数全体]"
	xStr = xStr & ",[前年平均皿単価時間帯1]"
	xStr = xStr & ",[前年平均皿単価時間帯2]"
	xStr = xStr & ",[前年平均皿単価時間帯3]"
	xStr = xStr & ",[前年平均皿単価全体]"
	xStr = xStr & ",[当年平均皿単価時間帯1]"
	xStr = xStr & ",[当年平均皿単価時間帯2]"
	xStr = xStr & ",[当年平均皿単価時間帯3]"
	xStr = xStr & ",[当年平均皿単価全体]"
	xStr = xStr & ",[差平均皿単価時間帯1]"
	xStr = xStr & ",[差平均皿単価時間帯2]"
	xStr = xStr & ",[差平均皿単価時間帯3]"
	xStr = xStr & ",[差平均皿単価全体]"
	xStr = xStr & ",[前年比平均皿単価時間帯1]"
	xStr = xStr & ",[前年比平均皿単価時間帯2]"
	xStr = xStr & ",[前年比平均皿単価時間帯3]"
	xStr = xStr & ",[前年比平均皿単価全体]"
	xStr = xStr & ",[前年売上金額平日]"
	xStr = xStr & ",[前年売上金額土]"
	xStr = xStr & ",[前年売上金額日祝]"
	xStr = xStr & ",[前年客数平日]"
	xStr = xStr & ",[前年客数土]"
	xStr = xStr & ",[前年客数日祝]"
	xStr = xStr & ",[前年客単価平日]"
	xStr = xStr & ",[前年客単価土]"
	xStr = xStr & ",[前年客単価日祝]"
	xStr = xStr & ",[当年売上金額平日]"
	xStr = xStr & ",[当年売上金額土]"
	xStr = xStr & ",[当年売上金額日祝]"
	xStr = xStr & ",[当年客数平日]"
	xStr = xStr & ",[当年客数土]"
	xStr = xStr & ",[当年客数日祝]"
	xStr = xStr & ",[当年客単価平日]"
	xStr = xStr & ",[当年客単価土]"
	xStr = xStr & ",[当年客単価日祝]"
	xStr = xStr & ",[差売上金額平日]"
	xStr = xStr & ",[差売上金額土]"
	xStr = xStr & ",[差売上金額日祝]"
	xStr = xStr & ",[差客数平日]"
	xStr = xStr & ",[差客数土]"
	xStr = xStr & ",[差客数日祝]"
	xStr = xStr & ",[差客単価平日]"
	xStr = xStr & ",[差客単価土]"
	xStr = xStr & ",[差客単価日祝]"
	xStr = xStr & ",[前年比売上金額平日]"
	xStr = xStr & ",[前年比売上金額土]"
	xStr = xStr & ",[前年比売上金額日祝]"
	xStr = xStr & ",[前年比客数平日]"
	xStr = xStr & ",[前年比客数土]"
	xStr = xStr & ",[前年比客数日祝]"
	xStr = xStr & ",[前年比客単価平日]"
	xStr = xStr & ",[前年比客単価土]"
	xStr = xStr & ",[前年比客単価日祝]"
	xStr = xStr & ",[前年平均売上金額平日]"
	xStr = xStr & ",[前年平均売上金額土]"
	xStr = xStr & ",[前年平均売上金額日祝]"
	xStr = xStr & ",[前年IN平均売上金額平日]"
	xStr = xStr & ",[前年IN平均売上金額土]"
	xStr = xStr & ",[前年IN平均売上金額日祝]"
	xStr = xStr & ",[前年OUT平均売上金額平日]"
	xStr = xStr & ",[前年OUT平均売上金額土]"
	xStr = xStr & ",[前年OUT平均売上金額日祝]"
	xStr = xStr & ",[当年平均売上金額平日]"
	xStr = xStr & ",[当年平均売上金額土]"
	xStr = xStr & ",[当年平均売上金額日祝]"
	xStr = xStr & ",[当年IN平均売上金額平日]"
	xStr = xStr & ",[当年IN平均売上金額土]"
	xStr = xStr & ",[当年IN平均売上金額日祝]"
	xStr = xStr & ",[当年OUT平均売上金額平日]"
	xStr = xStr & ",[当年OUT平均売上金額土]"
	xStr = xStr & ",[当年OUT平均売上金額日祝]"
	xStr = xStr & ",[差平均売上金額平日]"
	xStr = xStr & ",[差平均売上金額土]"
	xStr = xStr & ",[差平均売上金額日祝]"
	xStr = xStr & ",[差IN平均売上金額平日]"
	xStr = xStr & ",[差IN平均売上金額土]"
	xStr = xStr & ",[差IN平均売上金額日祝]"
	xStr = xStr & ",[差OUT平均売上金額平日]"
	xStr = xStr & ",[差OUT平均売上金額土]"
	xStr = xStr & ",[差OUT平均売上金額日祝]"
	xStr = xStr & ",[前年比平均売上金額平日]"
	xStr = xStr & ",[前年比平均売上金額土]"
	xStr = xStr & ",[前年比平均売上金額日祝]"
	xStr = xStr & ",[前年比IN平均売上金額平日]"
	xStr = xStr & ",[前年比IN平均売上金額土]"
	xStr = xStr & ",[前年比IN平均売上金額日祝]"
	xStr = xStr & ",[前年比OUT平均売上金額平日]"
	xStr = xStr & ",[前年比OUT平均売上金額土]"
	xStr = xStr & ",[前年比OUT平均売上金額日祝]"
	xStr = xStr & ",[前年IN売上金額平日]"
	xStr = xStr & ",[前年IN売上金額土]"
	xStr = xStr & ",[前年IN売上金額日祝]"
	xStr = xStr & ",[前年IN客数平日]"
	xStr = xStr & ",[前年IN客数土]"
	xStr = xStr & ",[前年IN客数日祝]"
	xStr = xStr & ",[前年IN客単価平日]"
	xStr = xStr & ",[前年IN客単価土]"
	xStr = xStr & ",[前年IN客単価日祝]"
	xStr = xStr & ",[当年IN売上金額平日]"
	xStr = xStr & ",[当年IN売上金額土]"
	xStr = xStr & ",[当年IN売上金額日祝]"
	xStr = xStr & ",[当年IN客数平日]"
	xStr = xStr & ",[当年IN客数土]"
	xStr = xStr & ",[当年IN客数日祝]"
	xStr = xStr & ",[当年IN客単価平日]"
	xStr = xStr & ",[当年IN客単価土]"
	xStr = xStr & ",[当年IN客単価日祝]"
	xStr = xStr & ",[差IN売上金額平日]"
	xStr = xStr & ",[差IN売上金額土]"
	xStr = xStr & ",[差IN売上金額日祝]"
	xStr = xStr & ",[差IN客数平日]"
	xStr = xStr & ",[差IN客数土]"
	xStr = xStr & ",[差IN客数日祝]"
	xStr = xStr & ",[差IN客単価平日]"
	xStr = xStr & ",[差IN客単価土]"
	xStr = xStr & ",[差IN客単価日祝]"
	xStr = xStr & ",[前年比IN売上金額平日]"
	xStr = xStr & ",[前年比IN売上金額土]"
	xStr = xStr & ",[前年比IN売上金額日祝]"
	xStr = xStr & ",[前年比IN客数平日]"
	xStr = xStr & ",[前年比IN客数土]"
	xStr = xStr & ",[前年比IN客数日祝]"
	xStr = xStr & ",[前年比IN客単価平日]"
	xStr = xStr & ",[前年比IN客単価土]"
	xStr = xStr & ",[前年比IN客単価日祝]"
	xStr = xStr & ",[前年OUT売上金額平日]"
	xStr = xStr & ",[前年OUT売上金額土]"
	xStr = xStr & ",[前年OUT売上金額日祝]"
	xStr = xStr & ",[前年OUT客数平日]"
	xStr = xStr & ",[前年OUT客数土]"
	xStr = xStr & ",[前年OUT客数日祝]"
	xStr = xStr & ",[前年OUT客単価平日]"
	xStr = xStr & ",[前年OUT客単価土]"
	xStr = xStr & ",[前年OUT客単価日祝]"
	xStr = xStr & ",[当年OUT売上金額平日]"
	xStr = xStr & ",[当年OUT売上金額土]"
	xStr = xStr & ",[当年OUT売上金額日祝]"
	xStr = xStr & ",[当年OUT客数平日]"
	xStr = xStr & ",[当年OUT客数土]"
	xStr = xStr & ",[当年OUT客数日祝]"
	xStr = xStr & ",[当年OUT客単価平日]"
	xStr = xStr & ",[当年OUT客単価土]"
	xStr = xStr & ",[当年OUT客単価日祝]"
	xStr = xStr & ",[差OUT売上金額平日]"
	xStr = xStr & ",[差OUT売上金額土]"
	xStr = xStr & ",[差OUT売上金額日祝]"
	xStr = xStr & ",[差OUT客数平日]"
	xStr = xStr & ",[差OUT客数土]"
	xStr = xStr & ",[差OUT客数日祝]"
	xStr = xStr & ",[差OUT客単価平日]"
	xStr = xStr & ",[差OUT客単価土]"
	xStr = xStr & ",[差OUT客単価日祝]"
	xStr = xStr & ",[前年比OUT売上金額平日]"
	xStr = xStr & ",[前年比OUT売上金額土]"
	xStr = xStr & ",[前年比OUT売上金額日祝]"
	xStr = xStr & ",[前年比OUT客数平日]"
	xStr = xStr & ",[前年比OUT客数土]"
	xStr = xStr & ",[前年比OUT客数日祝]"
	xStr = xStr & ",[前年比OUT客単価平日]"
	xStr = xStr & ",[前年比OUT客単価土]"
	xStr = xStr & ",[前年比OUT客単価日祝]"
	xStr = xStr & ",[前年平日売上金額時間帯1]"
	xStr = xStr & ",[前年平日売上金額時間帯2]"
	xStr = xStr & ",[前年平日売上金額時間帯3]"
	xStr = xStr & ",[前年平日客数時間帯1]"
	xStr = xStr & ",[前年平日客数時間帯2]"
	xStr = xStr & ",[前年平日客数時間帯3]"
	xStr = xStr & ",[前年平日客単価時間帯1]"
	xStr = xStr & ",[前年平日客単価時間帯2]"
	xStr = xStr & ",[前年平日客単価時間帯3]"
	xStr = xStr & ",[当年平日売上金額時間帯1]"
	xStr = xStr & ",[当年平日売上金額時間帯2]"
	xStr = xStr & ",[当年平日売上金額時間帯3]"
	xStr = xStr & ",[当年平日客数時間帯1]"
	xStr = xStr & ",[当年平日客数時間帯2]"
	xStr = xStr & ",[当年平日客数時間帯3]"
	xStr = xStr & ",[当年平日客単価時間帯1]"
	xStr = xStr & ",[当年平日客単価時間帯2]"
	xStr = xStr & ",[当年平日客単価時間帯3]"
	xStr = xStr & ",[差平日売上金額時間帯1]"
	xStr = xStr & ",[差平日売上金額時間帯2]"
	xStr = xStr & ",[差平日売上金額時間帯3]"
	xStr = xStr & ",[差平日客数時間帯1]"
	xStr = xStr & ",[差平日客数時間帯2]"
	xStr = xStr & ",[差平日客数時間帯3]"
	xStr = xStr & ",[差平日客単価時間帯1]"
	xStr = xStr & ",[差平日客単価時間帯2]"
	xStr = xStr & ",[差平日客単価時間帯3]"
	xStr = xStr & ",[前年比平日売上金額時間帯1]"
	xStr = xStr & ",[前年比平日売上金額時間帯2]"
	xStr = xStr & ",[前年比平日売上金額時間帯3]"
	xStr = xStr & ",[前年比平日客数時間帯1]"
	xStr = xStr & ",[前年比平日客数時間帯2]"
	xStr = xStr & ",[前年比平日客数時間帯3]"
	xStr = xStr & ",[前年比平日客単価時間帯1]"
	xStr = xStr & ",[前年比平日客単価時間帯2]"
	xStr = xStr & ",[前年比平日客単価時間帯3]"
	xStr = xStr & ",[前年土売上金額時間帯1]"
	xStr = xStr & ",[前年土売上金額時間帯2]"
	xStr = xStr & ",[前年土売上金額時間帯3]"
	xStr = xStr & ",[前年土客数時間帯1]"
	xStr = xStr & ",[前年土客数時間帯2]"
	xStr = xStr & ",[前年土客数時間帯3]"
	xStr = xStr & ",[前年土客単価時間帯1]"
	xStr = xStr & ",[前年土客単価時間帯2]"
	xStr = xStr & ",[前年土客単価時間帯3]"
	xStr = xStr & ",[当年土売上金額時間帯1]"
	xStr = xStr & ",[当年土売上金額時間帯2]"
	xStr = xStr & ",[当年土売上金額時間帯3]"
	xStr = xStr & ",[当年土客数時間帯1]"
	xStr = xStr & ",[当年土客数時間帯2]"
	xStr = xStr & ",[当年土客数時間帯3]"
	xStr = xStr & ",[当年土客単価時間帯1]"
	xStr = xStr & ",[当年土客単価時間帯2]"
	xStr = xStr & ",[当年土客単価時間帯3]"
	xStr = xStr & ",[差土売上金額時間帯1]"
	xStr = xStr & ",[差土売上金額時間帯2]"
	xStr = xStr & ",[差土売上金額時間帯3]"
	xStr = xStr & ",[差土客数時間帯1]"
	xStr = xStr & ",[差土客数時間帯2]"
	xStr = xStr & ",[差土客数時間帯3]"
	xStr = xStr & ",[差土客単価時間帯1]"
	xStr = xStr & ",[差土客単価時間帯2]"
	xStr = xStr & ",[差土客単価時間帯3]"
	xStr = xStr & ",[前年比土売上金額時間帯1]"
	xStr = xStr & ",[前年比土売上金額時間帯2]"
	xStr = xStr & ",[前年比土売上金額時間帯3]"
	xStr = xStr & ",[前年比土客数時間帯1]"
	xStr = xStr & ",[前年比土客数時間帯2]"
	xStr = xStr & ",[前年比土客数時間帯3]"
	xStr = xStr & ",[前年比土客単価時間帯1]"
	xStr = xStr & ",[前年比土客単価時間帯2]"
	xStr = xStr & ",[前年比土客単価時間帯3]"
	xStr = xStr & ",[前年日祝売上金額時間帯1]"
	xStr = xStr & ",[前年日祝売上金額時間帯2]"
	xStr = xStr & ",[前年日祝売上金額時間帯3]"
	xStr = xStr & ",[前年日祝客数時間帯1]"
	xStr = xStr & ",[前年日祝客数時間帯2]"
	xStr = xStr & ",[前年日祝客数時間帯3]"
	xStr = xStr & ",[前年日祝客単価時間帯1]"
	xStr = xStr & ",[前年日祝客単価時間帯2]"
	xStr = xStr & ",[前年日祝客単価時間帯3]"
	xStr = xStr & ",[当年日祝売上金額時間帯1]"
	xStr = xStr & ",[当年日祝売上金額時間帯2]"
	xStr = xStr & ",[当年日祝売上金額時間帯3]"
	xStr = xStr & ",[当年日祝客数時間帯1]"
	xStr = xStr & ",[当年日祝客数時間帯2]"
	xStr = xStr & ",[当年日祝客数時間帯3]"
	xStr = xStr & ",[当年日祝客単価時間帯1]"
	xStr = xStr & ",[当年日祝客単価時間帯2]"
	xStr = xStr & ",[当年日祝客単価時間帯3]"
	xStr = xStr & ",[差日祝売上金額時間帯1]"
	xStr = xStr & ",[差日祝売上金額時間帯2]"
	xStr = xStr & ",[差日祝売上金額時間帯3]"
	xStr = xStr & ",[差日祝客数時間帯1]"
	xStr = xStr & ",[差日祝客数時間帯2]"
	xStr = xStr & ",[差日祝客数時間帯3]"
	xStr = xStr & ",[差日祝客単価時間帯1]"
	xStr = xStr & ",[差日祝客単価時間帯2]"
	xStr = xStr & ",[差日祝客単価時間帯3]"
	xStr = xStr & ",[前年比日祝売上金額時間帯1]"
	xStr = xStr & ",[前年比日祝売上金額時間帯2]"
	xStr = xStr & ",[前年比日祝売上金額時間帯3]"
	xStr = xStr & ",[前年比日祝客数時間帯1]"
	xStr = xStr & ",[前年比日祝客数時間帯2]"
	xStr = xStr & ",[前年比日祝客数時間帯3]"
	xStr = xStr & ",[前年比日祝客単価時間帯1]"
	xStr = xStr & ",[前年比日祝客単価時間帯2]"
	xStr = xStr & ",[前年比日祝客単価時間帯3]"
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
	xStr = xStr & " AND [企業CD] = " & xlngKigyoCd
	xStr = xStr & " AND [店舗CD] = " & xlngTenpoCd
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiDataList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiDataList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		If xlngKigyoCd = 999999999 Then
			apstrMessage = "対象期間、または出力時間区分(精算時間/オーダー時間)、または時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。"
		Else
			apstrMessage = MSG_ERR001
			apstrDetail = "afGetMeisaiDataList(default_Control.asp):NODATA:【SQL】" & xStr
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		End If
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMeisaiDataList = True
	
End Function

Function afGetReportSelectSql(ByVal vstrWorkCreateDate, ByVal vstrKigyoTenpoCd, ByRef rReportSelectSql)
'************************************************************************
'*	関数名			: Function afGetReportSelectSql
'*	機能概要		: ワーク抽出ＳＱＬ構築とデータの存在チェック
'*	引数			: ByVal vstrWorkCreateDate : ワーク作成日付(IN)
'*					: ByVal vstrKigyoTenpoCd   : 企業店舗CD(IN)
'*					: ByRef rReportSelectSql：ワーク抽出ＳＱＬ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xlngKigyoCd
Dim xlngTenpoCd
	
	afGetReportSelectSql = False
	
	If vstrKigyoTenpoCd <> "" Then
		'印刷対象店舗CDの取得
		xlngKigyoCd = CLng(Left(vstrKigyoTenpoCd ,9))
		xlngTenpoCd = CLng(Right(vstrKigyoTenpoCd ,5))
	End If
	
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " *"
	xStr = xStr & ",RIGHT('0000000'+convert(varchar,[企業CD]),8)"
	xStr = xStr & "+RIGHT('000'+convert(varchar,[店舗CD]),4) AS 改ページキー"
	xStr = xStr & " FROM [SVA_売上詳細分析]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWorkCreateDate & "'"
	If vstrKigyoTenpoCd <> "" Then
		xStr = xStr & " AND [企業CD] = " & xlngKigyoCd
		xStr = xStr & " AND [店舗CD] = " & xlngTenpoCd
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " CASE WHEN [企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE [企業CD] END"
	xStr = xStr & ",[店舗CD]"
	Call asOutputDebugModeSqlLogTxt("afGetReportSelectSql(default_Control.asp)", xStr)
	
	Select Case csIsReportDataExist(xStr, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetReportSelectSql(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Function
	Case Else
		'SQL_SUCCESS
		rReportSelectSql = xStr
	End Select
	
	afGetReportSelectSql = True
	
End Function


'************************************************************************
'*----- フォーマット関数
'************************************************************************

Function afFormatUriageKingaku(ByVal vValue)
'************************************************************************
'*	関数名			: Function afFormatUriageKingaku
'*	機能概要		: FormatNumber関数をラッピングしたもの。整数。NULL時は空白。
'*	引数			: ByVal vValue    :数値文字列(IN)
'*	戻り値			: フォーマット結果文字列
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTmpValue
	If IsNull(vValue) Then
		afFormatUriageKingaku = "&nbsp;"
	Else
		xTmpValue = Round(CCur(vValue), 0)
		afFormatUriageKingaku = FormatNumber(xTmpValue, 0, -1, 0, -1)
	End If
	
End Function

Function afFormatRate(ByVal vValue)
'************************************************************************
'*	関数名			: Function afFormatZennenRate
'*	機能概要		: FormatNumber関数をラッピングしたもの。小数１ケタ。NULL時は空白。
'*	引数			: ByVal vValue    :数値文字列(IN)
'*	戻り値			: フォーマット結果文字列
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTmpValue
	If IsNull(vValue) Then
		afFormatRate = "&nbsp;"
	Else
		xTmpValue = Round(CCur(vValue), 1)
		afFormatRate = FormatNumber(xTmpValue, 1, -1, 0, -1)
	End If
	
End Function

Function afFormatZennenRate(ByVal vValue)
'************************************************************************
'*	関数名			: Function afFormatZennenRate
'*	機能概要		: FormatNumber関数をラッピングしたもの。小数１ケタ。100未満ならば赤太字。NULL時は空白。
'*	引数			: ByVal vValue    :数値文字列(IN)
'*	戻り値			: フォーマット結果文字列
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTmpValue
	If IsNull(vValue) Then
		afFormatZennenRate = "&nbsp;"
	Else
		xTmpValue = Round(CCur(vValue), 1)
		If xTmpValue < 100 Then
			afFormatZennenRate = "<span style=""color: red; font-weight: bold;"">" & FormatNumber(xTmpValue, 1, -1, 0, -1) & "</span>"
		Else
			afFormatZennenRate = FormatNumber(xTmpValue, 1, -1, 0, -1)
		End If
	End If
	
End Function

Function afFormatNissuu(ByVal vValue)
'************************************************************************
'*	関数名			: Function afFormatNissuu
'*	機能概要		: NULL時は空白。
'*	引数			: ByVal vValue    :数値文字列(IN)
'*	戻り値			: フォーマット結果文字列
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTmpValue
	If IsNull(vValue) Then
		afFormatNissuu = "&nbsp;"
	Else
		afFormatNissuu = vValue
	End If
	
End Function



'************************************************************************
'*----- 以下は無条件で用意した汎用関数(default_Common.asp変数にのみ依存)
'************************************************************************

Function afGetKigyoName(ByVal vstrKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetKigyoName
'*	機能概要		: 企業名称の取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rValue       :企業名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
	
	afGetKigyoName = False
	
	If vstrKigyoCd = "0" Then
		rValue = ""
		afGetKigyoName = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 企業名称"
	xStr = xStr & " FROM M_企業 WITH (NOLOCK)"
	xStr = xStr & " WHERE 企業CD = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoName = True
	
End Function


Function afGetKigyoAbbr(ByVal vstrKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetKigyoAbbr
'*	機能概要		: 企業略称の取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rValue       :企業名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
	
	afGetKigyoAbbr = False
	
	If vstrKigyoCd = "0" Then
		rValue = ""
		afGetKigyoAbbr = True
		Exit Function
	End If
	
	If vstrKigyoCd = apstrLogonKigyoCd Then
		rValue = "(自企業)"
		afGetKigyoAbbr = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " CAST(企業CD AS VARCHAR) + ' ' + 企業略称"
	xStr = xStr & " FROM M_企業 WITH (NOLOCK)"
	xStr = xStr & " WHERE 企業CD = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoAbbr(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoAbbr(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoAbbr = True
	
End Function

Function afGetTenpoName(ByVal vstrTenpoIndex, ByVal vstrHeitenKitenDay, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTenpoName
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: ファイルの新規作成に準じる
'************************************************************************
	
	afGetTenpoName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP_店舗.表示順"
	xStr = xStr & ",M_店舗.店舗名称"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " LEFT JOIN M_店舗"
	xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
	If apblnIsTenpo Then
		xStr = xStr & " WHERE TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex = "0" Then
			xStr = xStr & " WHERE TMP_店舗.表示切替日 >= '" & vstrHeitenKitenDay & "'"
		Else
			xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " TMP_店舗.表示順"
	Call asOutputDebugModeSqlLogTxt("afGetTenpoName(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTenpoName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetTenpoName = True
	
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
