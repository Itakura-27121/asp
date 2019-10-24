<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 週間管理報告書：DBアクセス等の関数群
'*	備考			: 
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************


Function afGetKigyoInfo(ByRef rintKessanDay, ByRef rintGatsudoFlg, ByRef rWeekFirstDay, ByRef rUriageInitFlg)
'************************************************************************
'*	関数名			: Function afGetKigyoInfo
'*	機能概要		: 企業マスタの情報を取得
'*	引数			: ByRef rintKessanDay     : 決算日(OUT)
'*					: ByRef rintGatsudoFlg    : 月度ﾌﾗｸﾞ(OUT)
'*					: ByRef rWeekFirstDay  : 週初曜日(OUT)
'*					: ByRef rUriageInitFlg : 売上初期日付(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
	
	afGetKigyoInfo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_企業].[決算日]"
	xStr = xStr & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xStr = xStr & ",[M_企業].[週初曜日]"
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
		rWeekFirstDay  = CInt(xTempTbl(2,0))
		rUriageInitFlg = CInt(xTempTbl(3,0))
	End Select
	
	afGetKigyoInfo = True
	
End Function


Function afGetExistFcTenpo(ByRef rblnExistFcTenpo)
'************************************************************************
'*	関数名			: Function afGetExistFcTenpo
'*	機能概要		: FC店舗の有無を取得
'*	引数			: ByRef rblnExistFcTenpo     : FC店舗の有無(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTemp
	
	afGetExistFcTenpo = False
	
	If apblnIsTenpo Or apintFcMode = SYS_PORTAL_ID_LOGIN_KBN_SEE Then
		'店舗・FCｼﾞｰの場合は判定不要
		rblnExistFcTenpo = False
		afGetExistFcTenpo = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_店舗].[店舗CD]"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = TMP_店舗.[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.[店舗CD]"
	xStr = xStr & " WHERE TMP_店舗.表示切替日 >= '" & apstrKitenDay & "'"
	xStr = xStr & " AND [M_店舗].[FC区分] = 1"
	Call asOutputDebugModeSqlLogTxt("afGetExistFcTenpo(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xTemp, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetExistFcTenpo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rblnExistFcTenpo = False
	Case Else
		'SQL_SUCCESS
		rblnExistFcTenpo = True
	End Select
	
	afGetExistFcTenpo = True
	
End Function


Function afGetExistRecord(ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrTenpoList, ByRef rblnExistRecord)
'************************************************************************
'*	関数名			: Function afGetExistRecord
'*	機能概要		: レコードの有無を取得
'*	引数			: ByVal vstrKikanFrom   : 対象期間FROM(IN)
'*					: ByVal vstrKikanTo     : 対象期間TO(IN)
'*					: ByVal vstrTenpoList   : 店舗INDEXリスト(IN)
'*					: ByRef rblnExistRecord : レコードの有無(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTemp
	
	afGetExistRecord = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " A_日別売上F.[売上日]"
	xStr = xStr & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F", vstrKikanFrom, vstrKikanTo, apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, 0, vstrTenpoList, "", False)
	If apblnIsTenpo Then
		xStr = xStr & " WHERE A_日別売上F.[企業CD] = " & apstrLogonKigyoCd
		xStr = xStr & " AND A_日別売上F.[店舗CD] = " & apstrLogonTenpoCd
		xStr = xStr & " AND A_日別売上F.[売上日] BETWEEN '" & vstrKikanFrom & "' AND '" & vstrKikanTo & "'"
	Else
		xStr = xStr & " INNER JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " ON TMP_店舗.[企業CD] = A_日別売上F.[企業CD]"
		xStr = xStr & " AND TMP_店舗.[店舗CD] = A_日別売上F.[店舗CD]"
		xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
		xStr = xStr & " AND A_日別売上F.[売上日] BETWEEN '" & vstrKikanFrom & "' AND '" & vstrKikanTo & "'"
	End If
	Call asOutputDebugModeSqlLogTxt("afGetExistRecord(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xTemp, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetExistRecord(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rblnExistRecord = False
	Case Else
		'SQL_SUCCESS
		rblnExistRecord = True
	End Select
	
	afGetExistRecord = True
	
End Function


Function afGetPrintableTotalRecord(ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrTenpoList, ByRef rintJinkenConfigCount, ByRef rintJikantaiConfigCount)
'************************************************************************
'*	関数名			: Function afGetPrintableTotalRecord
'*	機能概要		: 総合計出力可否判定用の値を取得
'*	引数			: ByVal vstrKikanFrom   : 対象期間FROM(IN)
'*					: ByVal vstrKikanTo     : 対象期間TO(IN)
'*					: ByVal vstrTenpoList   : 店舗INDEXリスト(IN)
'*					: ByRef rintJinkenConfigCount : 人件費表示区分COUNT(OUT)
'*					: ByRef rintJikantaiConfigCount : 時間帯設定COUNT(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
	
	afGetPrintableTotalRecord = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 人件費表示区分COUNT"
	xStr = xStr & ",時間帯設定COUNT"
	xStr = xStr & " FROM"
	xStr = xStr & "(SELECT COUNT(人件費表示区分) AS 人件費表示区分COUNT"
	xStr = xStr & " FROM"
	xStr = xStr & "(SELECT DISTINCT"
	xStr = xStr & " ISNULL([M_勤怠基本].[人件費表示区分], 0) AS 人件費表示区分"
	xStr = xStr & " FROM"
	xStr = xStr & "("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "  ON [M_店舗].[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.店舗CD"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "  ON FC判定用企業修正.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
	xStr = xStr & " AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "  ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], TMP_店舗.企業CD)"
	xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
	xStr = xStr & " AND EXISTS "
	xStr = xStr & "(SELECT * FROM A_日別売上F"
	xStr = xStr & " WHERE A_日別売上F.[売上日] BETWEEN '" & vstrKikanFrom & "' AND '" & vstrKikanTo & "'"
	xStr = xStr & " AND A_日別売上F.[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND A_日別売上F.[店舗CD] = TMP_店舗.店舗CD"
	xStr = xStr & ")"
	xStr = xStr & ") AS 勤怠基本"
	xStr = xStr & ") AS 勤怠基本COUNT,"
	xStr = xStr & "(SELECT COUNT(時間帯別売上_名称1) AS 時間帯設定COUNT"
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
	xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
	xStr = xStr & " AND EXISTS "
	xStr = xStr & "(SELECT * FROM A_日別売上F"
	xStr = xStr & " WHERE A_日別売上F.[売上日] BETWEEN '" & vstrKikanFrom & "' AND '" & vstrKikanTo & "'"
	xStr = xStr & " AND A_日別売上F.[企業CD] = TMP_店舗.企業CD"
	xStr = xStr & " AND A_日別売上F.[店舗CD] = TMP_店舗.店舗CD"
	xStr = xStr & ")"
	xStr = xStr & ") AS 時間帯設定"
	xStr = xStr & ") AS 時間帯設定COUNT"
	Call asOutputDebugModeSqlLogTxt("afGetPrintableTotalRecord(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPrintableTotalRecord(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rintJinkenConfigCount   = CInt(xTempTbl(0,0))
		rintJikantaiConfigCount = CInt(xTempTbl(1,0))
	End Select
	
	afGetPrintableTotalRecord = True
	
End Function


Function afInsertBatchParam(ByVal vstrFileCreateDate, ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vintUriage, ByVal vintShuturyoku, ByVal vintKingakuKbn, ByVal vstrTenpoList, ByVal vintTemplateId)
'************************************************************************
'*	関数名			: Function afInsertBatchParam
'*	機能概要		: WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ登録
'*	引数			: ByVal vstrFileCreateDate : 作成日時(IN)
'*					: ByVal vstrKikanFrom      : 対象期間FROM(IN)
'*					: ByVal vstrKikanTo        : 対象期間TO(IN)
'*					: ByVal vintUriage         : 表示条件(IN)
'*					: ByVal vintShuturyoku     : 出力内容(IN)
'*					: ByVal vintKingakuKbn     : 金額表示区分(IN)
'*					: ByVal vstrTenpoList      : 店舗INDEXリスト(IN)
'*					: ByVal vintTemplateId     : テンプレートID(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertBatchParam = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[通番]"
	xStr = xStr & ",[ﾃﾝﾌﾟﾚｰﾄID]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[対象日]"
	xStr = xStr & ",[対象日2]"
	xStr = xStr & ",[区分1]"
	xStr = xStr & ",[区分2]"
	xStr = xStr & ",[区分3]"
	xStr = xStr & ")"
	If apblnIsTenpo Then
		xStr = xStr & " VALUES ("
		xStr = xStr & " " & afValueForSqlVarchar( apstrSessionId )
		xStr = xStr & "," & afValueForSqlVarchar( vstrFileCreateDate )
		xStr = xStr & "," & afValueForSqlNumeric( 1 )
		xStr = xStr & "," & afValueForSqlNumeric( vintTemplateId )
		xStr = xStr & "," & afValueForSqlNumeric( apstrLogonKigyoCd )
		xStr = xStr & "," & afValueForSqlNumeric( apstrLogonTenpoCd )
		xStr = xStr & "," & afValueForSqlVarchar( vstrKikanFrom )
		xStr = xStr & "," & afValueForSqlVarchar( vstrKikanTo )
		xStr = xStr & "," & afValueForSqlNumeric( vintUriage )
		xStr = xStr & "," & afValueForSqlNumeric( vintShuturyoku )
		xStr = xStr & "," & afValueForSqlNumeric( vintKingakuKbn )
		xStr = xStr & " )"
	Else
		xStr = xStr & "SELECT"
		xStr = xStr & " " & afValueForSqlVarchar( apstrSessionId )
		xStr = xStr & "," & afValueForSqlVarchar( vstrFileCreateDate )
		xStr = xStr & ",row_number() OVER (ORDER BY TMP_店舗.企業CD,TMP_店舗.店舗CD)"
		xStr = xStr & "," & afValueForSqlNumeric( vintTemplateId )
		xStr = xStr & ",TMP_店舗.企業CD"
		xStr = xStr & ",TMP_店舗.店舗CD"
		xStr = xStr & "," & afValueForSqlVarchar( vstrKikanFrom )
		xStr = xStr & "," & afValueForSqlVarchar( vstrKikanTo )
		xStr = xStr & "," & afValueForSqlNumeric( vintUriage )
		xStr = xStr & "," & afValueForSqlNumeric( vintShuturyoku )
		xStr = xStr & "," & afValueForSqlNumeric( vintKingakuKbn )
		xStr = xStr & " FROM"
		xStr = xStr & "("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoList & ")"
	End If
	Call asOutputDebugModeSqlLogTxt("afInsertBatchParam(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertBatchParam(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀに帳票表示設定を追加
	If Not(cfUpdateBatchParamRptDispConf(apstrSessionId, vstrFileCreateDate)) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertBatchParam(default_Control.asp):cfUpdateBatchParamRptDispConf:" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertBatchParam = True
	
End Function


Function afGetReportInfo(ByVal vintTemplateId, ByRef rintReportType, ByRef rstrPreProcedure, ByRef rstrSelectProcedure)
'************************************************************************
'*	関数名			: Function afGetReportInfo
'*	機能概要		: 帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ情報を取得
'*	引数			: ByVal vintTemplateId      : テンプレートID(IN)
'*					: ByRef rintReportType      : 帳票種別(OUT)
'*					: ByRef rstrPreProcedure    : 事前プロシージャ(OUT)
'*					: ByRef rstrSelectProcedure : SELECTプロシージャ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
	
	afGetReportInfo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [帳票種別]"
	xStr = xStr & ",[事前ﾌﾟﾛｸﾞﾗﾑ定義]"
	xStr = xStr & ",[ﾌﾟﾛｸﾞﾗﾑ定義]"
	xStr = xStr & " FROM [MNT_帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ]"
	xStr = xStr & " WHERE [ﾃﾝﾌﾟﾚｰﾄID]=" & vintTemplateId
	Call asOutputDebugModeSqlLogTxt("afGetReportInfo(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetReportInfo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rintReportType = CInt(xTempTbl(0,0))
		If rintReportType < 0 Or rintReportType > 2 Then
			apstrMessage = Replace(MSG_INF006,"{0}","帳票ファイルテンプレートマスタ")
			Exit Function
		End If
		rstrPreProcedure = CStr(xTempTbl(1,0))
		rstrSelectProcedure = CStr(xTempTbl(2,0))
	End Select
	
	afGetReportInfo = True
	
End Function


Function afExecutePreProcedure(ByVal vstrFileCreateDate, ByVal vstrPreProcedure)
'************************************************************************
'*	関数名			: Function afExecutePreProcedure
'*	機能概要		: 事前プロシージャ実行
'*	引数			: ByVal vstrFileCreateDate : 作成日時(IN)
'*					: ByVal vstrPreProcedure   : 事前プロシージャ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xQuery
Dim xRecCnt
	
	afExecutePreProcedure = False
	
On Error Resume Next
	
	'プロシージャを実行
	xQuery = Replace(Replace(vstrPreProcedure, "{0}", apstrSessionId), "{1}", vstrFileCreateDate)
	Call asOutputDebugModeSqlLogTxt("afExecutePreProcedure(default_Control.asp)", xQuery)
	
	objConn.execute xQuery, xRecCnt
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecutePreProcedure(default_Control.asp):" & err.Description & "【SQL】" & xQuery
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afExecutePreProcedure = True
	
End Function


Function afGetProgress(ByVal vstrFileCreateDate, ByRef rcurProgress)
'************************************************************************
'*	関数名			: Function afGetProgress
'*	機能概要		: 処理率取得処理(帳票作成バッチ完了チェック)
'*	引数			: ByVal vstrFileCreateDate : 作成日時(IN)
'*					: ByRef rcurProgress       : 処理率(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xTemp
	
	afGetProgress = False
	
	'SQL文
	xStr = "SELECT [処理率]"
	xStr = xStr & " FROM [W_処理状況]"
	xStr = xStr & " WHERE [SESSIONID]=" & afValueForSqlVarchar( apstrSessionId )
	xStr = xStr & " AND [作成日時]=" & afValueForSqlVarchar( vstrFileCreateDate )
	Call asOutputDebugModeSqlLogTxt("afGetProgress(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xTemp, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetProgress(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rcurProgress = 0
	Case Else
		'SQL_SUCCESS
		rcurProgress = CCur(xTemp)
	End Select
	
	afGetProgress = True
	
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
