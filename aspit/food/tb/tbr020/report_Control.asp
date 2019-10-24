<!-- report_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_Control.asp
'*	機能概要		: 勤怠一覧表：DBアクセス等の関数群
'*	備考			: 
'*	更新履歴		: Rev 12.2.24   No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28   自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10   №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*	                : Rev 16.12.27  人件費合計金額端数処理修正 by tamura
'************************************************************************

Function afGetBushoName(ByVal vstrBushoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetBushoName
'*	機能概要		: 部署名リストの取得処理
'*	引数			: ByVal vstrBushoCd:部署CDのリスト(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx  
    	
	afGetBushoName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " '' AS 部署CD"
	xStr = xStr & ",'選択無し' AS 部署名称"
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT"
	xStr = xStr & " RIGHT('00000000' + CAST(M_部署.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(M_部署.部署CD AS VARCHAR), 4) AS 部署CD"
	xStr = xStr & ",M_部署.部署名称"
	xStr = xStr & " FROM M_部署"
	xStr = xStr & " WHERE EXISTS (SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD = M_部署.企業CD"
	xStr = xStr & ")"
	If vstrBushoCd <> "0" Then

        If InStr(1, vstrBushoCd, ",") = 0 Then
            xstrBushoCd = "'" & vstrBushoCd & "'"
        Else
            xarrBushoCd = Split(vstrBushoCd, ",")
            xstrBushoCd = "'" & xarrBushoCd(0) & "'"
            For xIdx = 1 To Ubound(xarrBushoCd)
                xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
            Next
        End If

		xStr = xStr & " AND RIGHT('00000000' + CAST(M_部署.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(M_部署.部署CD AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " 部署CD"
	Call asOutputDebugModeSqlLogTxt("afGetBushoName(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetBushoName(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetBushoName = True
	
End Function

Function afGetKanriKbnName(ByVal vstrKanriKbn, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKanriKbnName
'*	機能概要		: 管理区分名リストの取得処理
'*	引数			: ByVal strKanriKbn  :管理区分CDのリスト(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetKanriKbnName = False
	
	'SQL文
	xStr = "SELECT "
	xStr = xStr & " M_管理区分.管理区分名称"
	xStr = xStr & " FROM M_管理区分"
	xStr = xStr & " WHERE EXISTS (SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD = M_管理区分.企業CD"
	xStr = xStr & ")"
	If vstrKanriKbn <> "0" Then
		xStr = xStr & " AND RIGHT('00' + CAST(M_管理区分.管理区分CD AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
	End If
	xStr = xStr & " GROUP BY"
	xStr = xStr & " M_管理区分.管理区分CD"
	xStr = xStr & ",M_管理区分.管理区分名称"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " M_管理区分.管理区分CD"
	xStr = xStr & ",M_管理区分.管理区分名称"
	Call asOutputDebugModeSqlLogTxt("afGetKanriKbnName(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKanriKbnName(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKanriKbnName = True
	
End Function

Function afGetJyugyoinInfo(ByVal vstrKigyoCd, ByVal vstrShainCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetJyugyoinInfo
'*	機能概要		: 従業員情報の取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByVal vstrShainCd  :社員CD(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetJyugyoinInfo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 氏名"
	xStr = xStr & ",社員区分"
	xStr = xStr & " FROM M_社員"
	xStr = xStr & " WHERE EXISTS (SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD = M_社員.[企業CD]"
	xStr = xStr & ")"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND 企業CD = " & vstrKigyoCd
	End If
	xStr = xStr & " AND 社員CD = " & vstrShainCd
	Call asOutputDebugModeSqlLogTxt("afGetJyugyoinInfo(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetJyugyoinInfo(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetJyugyoinInfo = True
	
End Function

Function afGetJyugyoinName(ByVal vstrKigyoCd, ByVal vstrShainCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetJyugyoinName
'*	機能概要		: 従業員名の取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByVal vstrShainCd  :社員CD(IN)
'*					: ByRef rValue：氏名(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetJyugyoinName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 氏名"
	xStr = xStr & " FROM M_社員"
	xStr = xStr & " WHERE EXISTS (SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD = M_社員.[企業CD]"
	xStr = xStr & ")"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND 企業CD = " & vstrKigyoCd
	End If
	xStr = xStr & " AND 社員CD = " & vstrShainCd
	xStr = xStr & " ORDER BY (CASE WHEN M_社員.[企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE M_社員.[企業CD] END)"
	Call asOutputDebugModeSqlLogTxt("afGetJyugyoinName(report_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetJyugyoinName(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetJyugyoinName = True
	
End Function

Function afGetJyugyoinNameByTenpo(ByVal vstrTenpoIndex, ByVal vstrShainCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetJyugyoinNameByTenpo
'*	機能概要		: 従業員名の取得処理
'*	引数			: ByVal vstrTenpoIndex :店舗INDEX(IN)
'*					: ByVal vstrShainCd    :社員CD(IN)
'*					: ByRef rValue：氏名(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetJyugyoinNameByTenpo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 氏名"
	xStr = xStr & " FROM M_社員"
	xStr = xStr & " WHERE EXISTS (SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD = M_社員.[企業CD]"
	xStr = xStr & " AND TMP_店舗.表示順 = " & vstrTenpoIndex
	xStr = xStr & ")"
	xStr = xStr & " AND 社員CD = " & vstrShainCd
	Call asOutputDebugModeSqlLogTxt("afGetJyugyoinNameByTenpo(report_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetJyugyoinNameByTenpo(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetJyugyoinNameByTenpo = True
	
End Function

Function afGetKintaiShuseiKbn(ByVal vstrKigyoCd, ByVal vstrTenpoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetKintaiShuseiKbn
'*	機能概要		: 勤怠修正区分の取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByVal vstrTenpoCd  :店舗CD(IN)
'*					: ByRef rValue       :勤怠修正区分(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
	
	afGetKintaiShuseiKbn = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " M_企業修正.勤怠修正区分"
	xStr = xStr & " FROM M_企業修正"
	xStr = xStr & " WHERE EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
	xStr = xStr & "  WHERE M_企業修正.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
	xStr = xStr & "    AND M_店舗.企業CD = " & vstrKigyoCd
	xStr = xStr & "    AND M_店舗.店舗CD = " & vstrTenpoCd
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afGetKintaiShuseiKbn(report_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKintaiShuseiKbn(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = 0
	Case Else
		'SQL_SUCCESS
		rValue = CLng(rValue)
	End Select
	
	afGetKintaiShuseiKbn = True
	
End Function

Function afGetKintaiKihon(ByVal vstrKigyoCd, ByVal vstrTenpoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKintaiKihon
'*	機能概要		: 勤怠基本マスタデータの取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByVal vstrTenpoCd  :店舗CD(IN)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKigyoCd
	
	afGetKintaiKihon = False
	
	If CLng(vstrTenpoCd) = 0 Then
		If apintFcMode = 1 Then
			xStr = "SELECT"
			xStr = xStr & " [企業CD]"
			xStr = xStr & " FROM [M_企業修正]"
			xStr = xStr & " WHERE [企業CD] = " & apstrLogonKigyoCd
			xStr = xStr & " AND ＦＣ店舗設定 = 1"
			Select Case cfGetSearchData(xStr, xKigyoCd, False)
			Case SQL_NG
				apstrMessage = MSG_ERR001
				apstrDetail = "afGetKintaiKihon(report_Control.asp):" & err.Description & "【SQL】" & xStr
				Call asErrorLogTxt(apstrDetail)
				Exit Function
			Case SQL_DATA_NONE
				xKigyoCd = 0
			Case Else
				'SQL_SUCCESS
			End Select
		End If
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 締日"
	xStr = xStr & ",月度ﾌﾗｸﾞ"
	xStr = xStr & ",締日PA"
	xStr = xStr & ",月度ﾌﾗｸﾞPA"
	xStr = xStr & ",出勤時間"
	xStr = xStr & ",WEB修正区分"
	xStr = xStr & ",人件費適用区分"
	xStr = xStr & " FROM M_勤怠基本"
	If CLng(vstrTenpoCd) = 0 Then
		If apintFcMode = 1 And CLng(xKigyoCd) = 0 Then
			xStr = xStr & " WHERE EXISTS ("
			xStr = xStr & " SELECT * FROM ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
			xStr = xStr & ") TMP_店舗"
			xStr = xStr & " LEFT JOIN M_店舗"
			xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
			xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
			xStr = xStr & " AND 表示切替日 >= '" & LEFT(cfSetDatetime(),10) & "'"
			xStr = xStr & " WHERE M_店舗.企業CD=M_勤怠基本.企業CD"
			xStr = xStr & " AND FCｵｰﾅｰ企業CD=" & apstrLogonKigyoCd
			xStr = xStr & ")"
			xStr = xStr & " ORDER BY M_勤怠基本.企業CD"
		Else
			xStr = xStr & " WHERE M_勤怠基本.企業CD = " & vstrKigyoCd
		End If
	Else
		xStr = xStr & " WHERE EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
		xStr = xStr & "  WHERE M_勤怠基本.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
		xStr = xStr & "    AND M_店舗.企業CD = " & vstrKigyoCd
		xStr = xStr & "    AND M_店舗.店舗CD = " & vstrTenpoCd
		xStr = xStr & ")"
	End if
	Call asOutputDebugModeSqlLogTxt("afGetKintaiKihon(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKintaiKihon(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
		apstrDetail = "afGetKintaiKihon(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asOutputDebugModeLogMessage(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKintaiKihon = True
	
End Function


'************************************************************************
'*----- ワーク作成の関数
'************************************************************************

Function afInsertWorkLogic_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrNengappi, ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrBushoCd, _
							   ByVal vintKanriKbnType, ByVal vstrKanriKbn, ByVal vstrKanriKbn1, ByVal vstrKanriKbn2, ByVal vstrKanriKbn3, ByVal vstrShainCd, ByVal vintShainKbn, ByVal vintDakokuSaiHyoji, ByVal vblnOutTaniBusho, ByVal vblnOutTaniKanriKbn)
'************************************************************************
'*	関数名			: Function afInsertWorkLogic_Day
'*	機能概要		: ワーク作成ロジック（日別）
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vstrNengappi    :年月日(IN)
'*					: ByVal vstrKigyoCd     :企業CD(IN)
'*					: ByVal vstrTenpoIndex  :店舗INDEX(IN)
'*					: ByVal vstrBushoCd     :部署CDのリスト(IN)
'*					: ByVal vintKanriKbnType:管理区分条件(0:OR、1:AND)(IN)
'*					: ByVal vstrKanriKbn    :管理区分CDのリスト(IN)
'*					: ByVal vstrKanriKbn1   :管理区分CDの1(IN)
'*					: ByVal vstrKanriKbn2   :管理区分CDの2(IN)
'*					: ByVal vstrKanriKbn3   :管理区分CDの3(IN)
'*					: ByVal vstrShainCd     :社員CD(IN)
'*					: ByVal vintShainKbn    :社員区分(IN)
'*					: ByVal vintDakokuSaiHyoji:打刻差異表示(0:しない、1:する)(IN)
'*					: ByVal vblnOutTaniBusho    :出力単位_部署(IN)
'*					: ByVal vblnOutTaniKanriKbn :出力単位_管理区分(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xKintaiDataListCnt	'勤怠データ数
Dim xOuenInDataListCnt	'応援（入）データ数
Dim xOuenOutDataListCnt	'応援（出）データ数
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM	
	
	afInsertWorkLogic_Day = False
	
	'B_勤怠Fから対象日データを抽出しワークに挿入(勤務実績)
	If Not(afInsertKintaiDataList_Day(vstrSessionId, vstrCreateDate, vstrNengappi, vstrKigyoCd, vstrTenpoIndex, vstrBushoCd, _
			vintKanriKbnType, vstrKanriKbn, vstrKanriKbn1, vstrKanriKbn2, vstrKanriKbn3, vstrShainCd, vintShainKbn, xKintaiDataListCnt)) Then
		Exit Function
	End If
	
	'B_応援Fから対象日データを抽出しワークに挿入(応援者[入])
	If Not(afInsertOuenInDataList_Day(vstrSessionId, vstrCreateDate, vstrNengappi, vstrKigyoCd, vstrTenpoIndex, vstrBushoCd, _
			vintKanriKbnType, vstrKanriKbn, vstrKanriKbn1, vstrKanriKbn2, vstrKanriKbn3, vstrShainCd, vintShainKbn, xOuenInDataListCnt)) Then
		Exit Function
	End If
	
	'B_応援Fから対象日データを抽出しワークに挿入(応援者[出])
	If Not(afInsertOuenOutDataList_Day(vstrSessionId, vstrCreateDate, vstrNengappi, vstrKigyoCd, vstrTenpoIndex, vstrBushoCd, _
			vintKanriKbnType, vstrKanriKbn, vstrKanriKbn1, vstrKanriKbn2, vstrKanriKbn3, vstrShainCd, vintShainKbn, xOuenOutDataListCnt)) Then
		Exit Function
	End If
	If xKintaiDataListCnt + xOuenInDataListCnt + xOuenOutDataListCnt = 0 Then
		'データなし
		apstrMessage = MSG_INF007
		Exit Function
	End If
	
	If xOuenInDataListCnt > 0 And (apintFcMode <> 0) Then
		'FC時、自企業店舗以外からの応援について、氏名、応援元をマスク
		If Not(afUpdateMaskOuenData_Day(vstrSessionId, vstrCreateDate, 1)) Then
			Exit Function
		End If
	End If
	
	If xOuenOutDataListCnt > 0 And (apintFcMode <> 0) Then
		'FC時、自企業店舗以外への応援について、応援先をマスク
		If Not(afUpdateMaskOuenData_Day(vstrSessionId, vstrCreateDate, 2)) Then
			Exit Function
		End If
	End If
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonComType, "WK_店舗計", "企業CD", "店舗CD1" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R , xstrItemTenpoNM, False) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkLogic_Day(report_default.asp):帳票表示設定取得エラー(" & err.Description & ")"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'店舗毎の合計ﾃﾞｰﾀと、企業表示情報をUPDATE
	If Not(afUpdateTotalValue_Day(vstrSessionId, vstrCreateDate, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM)) Then
		Exit Function
	End If
	
	'明細3行区切りラインを出力するためのフラグのUPDATE
	If Not(afUpdateMeisai3KeisenFlg(vstrSessionId, vstrCreateDate, P_CON_SEARCH_JOKEN_HIBETU , vblnOutTaniBusho, vblnOutTaniKanriKbn)) Then
		Exit Function
	End If
	
	'打刻差異表示："する"の場合、修正データの自動生成
	If vintDakokuSaiHyoji = 1 Then
		If Not(afCreateShuseiData(vstrSessionId, vstrCreateDate)) Then
			Exit Function
		End If
	End If
	
	afInsertWorkLogic_Day = True
	
End Function

Function afInsertKintaiDataList_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrNengappi, ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrBushoCd, _
									ByVal vintKanriKbnType, ByVal vstrKanriKbn, ByVal vstrKanriKbn1, ByVal vstrKanriKbn2, ByVal vstrKanriKbn3, ByVal vstrShainCd, ByVal vintShainKbn, _
									ByRef rRecCnt)
'************************************************************************
'*	関数名      : Function afInsertKintaiDataList_Day
'*	機能概要    : B_勤怠Fから対象日データを抽出しワークに挿入(勤務実績)（日別）
'*	引数        : ByVal vstrSessionId   :セッションID(IN)
'*              : ByVal vstrCreateDate  :作成日時(IN)
'*              : ByVal vstrNengappi    :年月日(IN)
'*              : ByVal vstrKigyoCd     :企業CD(IN)
'*              : ByVal vstrTenpoIndex  :店舗INDEX(IN)
'*              : ByVal vstrBushoCd     :部署CDのリスト(IN)
'*              : ByVal vintKanriKbnType:管理区分条件(0:OR、1:AND)(IN)
'*              : ByVal vstrKanriKbn    :管理区分CDのリスト(IN)
'*              : ByVal vstrKanriKbn1   :管理区分CDの1(IN)
'*              : ByVal vstrKanriKbn2   :管理区分CDの2(IN)
'*              : ByVal vstrKanriKbn3   :管理区分CDの3(IN)
'*              : ByVal vstrShainCd     :社員CD(IN)
'*              : ByVal vintShainKbn    :社員区分(IN)
'*              : ByRef rRecCnt:件数(IN)
'*	戻り値      : True:正常時、False:異常時
'*	備考        :
'*	更新履歴    : Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*              : Rev 13.4.18 SVB_勤怠一覧表の"応援終了時間"をキー追加対応 by 鈴木
'*              : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
	
	afInsertKintaiDataList_Day = False
	
'エラー時も次のステップへ進む
On Error Resume Next
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx  
    	
	'SQL文
	xStr = "INSERT INTO [SVB_勤怠一覧表]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[社員CD表示]"
	xStr = xStr & ",[氏名]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[曜日区分]"
	xStr = xStr & ",[曜日]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[店舗CD1]"
	xStr = xStr & ",[店舗名称1]"
	xStr = xStr & ",[店舗CD2]"
	xStr = xStr & ",[店舗CD2表示]"
	xStr = xStr & ",[店舗名称2]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[社員区分名]"
	xStr = xStr & ",[出勤区分]"
	xStr = xStr & ",[出勤区分名]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & ",[休憩1開始時間]"
	xStr = xStr & ",[休憩1終了時間]"
	xStr = xStr & ",[休憩2開始時間]"
	xStr = xStr & ",[休憩2終了時間]"
	xStr = xStr & ",[休憩3開始時間]"
	xStr = xStr & ",[休憩3終了時間]"
	xStr = xStr & ",[実労働時間]"
	xStr = xStr & ",[単価1時間]"
	xStr = xStr & ",[単価2時間]"
	xStr = xStr & ",[単価3時間]"
	xStr = xStr & ",[単価4時間]"
	xStr = xStr & ",[休憩時間]"
	xStr = xStr & ",[残業時間]"
	xStr = xStr & ",[早出時間]"
	xStr = xStr & ",[人件費]"
	xStr = xStr & ",[人件費表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[ｶｳﾝﾄ1]"
	xStr = xStr & ",[ｶｳﾝﾄ2]"
	xStr = xStr & ",[ｶｳﾝﾄ3]"
	xStr = xStr & ",[ｶｳﾝﾄ1名称]"
	xStr = xStr & ",[ｶｳﾝﾄ2名称]"
	xStr = xStr & ",[ｶｳﾝﾄ3名称]"
	xStr = xStr & ",[応援開始時間]"
	xStr = xStr & ",[応援終了時間]"
	xStr = xStr & ",[部署CD]"
	xStr = xStr & ",[部署名称]"
	xStr = xStr & ",[管理区分CD]"
	xStr = xStr & ",[管理区分名称]"
	xStr = xStr & ",[修正ﾌﾗｸﾞ]"
	xStr = xStr & ",[打刻なしﾌﾗｸﾞ]"
	xStr = xStr & ",[交通費]"
	xStr = xStr & ",[打刻出勤時間]"
	xStr = xStr & ",[打刻退勤時間]"
	xStr = xStr & ",[打刻休憩1開始時間]"
	xStr = xStr & ",[打刻休憩1終了時間]"
	xStr = xStr & ",[打刻休憩2開始時間]"
	xStr = xStr & ",[打刻休憩2終了時間]"
	xStr = xStr & ",[打刻休憩3開始時間]"
	xStr = xStr & ",[打刻休憩3終了時間]"
	xStr = xStr & ",[金額計算端数]"
	xStr = xStr & ",[勤務種別]"
	xStr = xStr & ",[部署表示順]"
	xStr = xStr & ",[時間表示方法]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & apstrServerName & "' AS [ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[B_勤怠F].[企業CD] AS [企業CD]"
	xStr = xStr & ",[B_勤怠F].[社員CD] AS [社員CD]"
	xStr = xStr & ",[B_勤怠F].[社員CD] AS [社員CD表示]"
	xStr = xStr & ",[M_社員].[氏名] AS [氏名]"
	xStr = xStr & ",[B_勤怠F].[年月日] AS [年月日]"
	xStr = xStr & ",DATEPART(WEEKDAY, [B_勤怠F].[年月日]) AS [曜日区分]"
	xStr = xStr & ",LEFT(DATENAME(WEEKDAY, [B_勤怠F].[年月日]),1) AS [曜日]"
	xStr = xStr & ",0 AS [応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[B_勤怠F].[店舗CD] AS [店舗CD1]"
	xStr = xStr & ",[M_店舗].[店舗名称] AS [店舗名称1]"
	xStr = xStr & ",[B_勤怠F].[店舗CD] AS [店舗CD2]"
	xStr = xStr & ",'' AS [店舗CD2表示]"
	xStr = xStr & ",'' AS [店舗名称2]"
	xStr = xStr & ",[M_社員].[社員区分] AS [社員区分]"
	xStr = xStr & ",(CASE [M_社員].[社員区分] WHEN 0 THEN '社' WHEN 1 THEN 'Ｐ' ELSE 'Ａ' END) AS [社員区分名]"
	xStr = xStr & ",[B_勤怠F].[勤務区分] AS [出勤区分]"
	xStr = xStr & ",ISNULL(WK_勤務区分_企業別.[名称], WK_勤務区分_共通.[名称]) AS [出勤区分名]"
	xStr = xStr & ",[B_勤怠F].[出勤時間] AS [出勤時間]"
	xStr = xStr & ",[B_勤怠F].[退勤時間] AS [退勤時間]"
	xStr = xStr & ",[B_勤怠F].[休憩1開始時間] AS [休憩1開始時間]"
	xStr = xStr & ",[B_勤怠F].[休憩1終了時間] AS [休憩1終了時間]"
	xStr = xStr & ",[B_勤怠F].[休憩2開始時間] AS [休憩2開始時間]"
	xStr = xStr & ",[B_勤怠F].[休憩2終了時間] AS [休憩2終了時間]"
	xStr = xStr & ",[B_勤怠F].[休憩3開始時間] AS [休憩3開始時間]"
	xStr = xStr & ",[B_勤怠F].[休憩3終了時間] AS [休憩3終了時間]"
	xStr = xStr & ",[B_勤怠F].[実労働時間] AS [実労働時間]"
	xStr = xStr & ",[B_勤怠F].[単価1時間] AS [単価1時間]"
	xStr = xStr & ",[B_勤怠F].[単価2時間] AS [単価2時間]"
	xStr = xStr & ",[B_勤怠F].[単価3時間] AS [単価3時間]"
	xStr = xStr & ",[B_勤怠F].[単価4時間] AS [単価4時間]"
	xStr = xStr & ",[B_勤怠F].[休憩1時間] + [B_勤怠F].[休憩2時間] + [B_勤怠F].[休憩3時間] AS [休憩時間]"
	xStr = xStr & ",[B_勤怠F].[残業時間] AS [残業時間]"
	xStr = xStr & ",[B_勤怠F].[早出時間] AS [早出時間]"
	'人件費…月給人件費考慮
	xStr = xStr & ",CASE WHEN ISNULL(WK_勤務区分_企業別.[種別], WK_勤務区分_共通.[種別]) = 1"
	xStr = xStr & " THEN (CASE [給与区分] WHEN 0 THEN [B_勤怠ｻﾌﾞF].[月給人件費] ELSE 0 END)"
	xStr = xStr & " ELSE "
	xStr = xStr & "(CASE WHEN ISNULL([B_勤怠F].[実労働時間], 0) = 0"
	xStr = xStr & " THEN 0"
	xStr = xStr & " ELSE (CASE [給与区分] WHEN 0 THEN [B_勤怠ｻﾌﾞF].[月給人件費] ELSE [人件費] END)"
	xStr = xStr & " END)"
	xStr = xStr & " END AS [人件費]"
	If apstrLogonComType = CON_HONBU Then
		xStr = xStr & ",1 AS [人件費表示ﾌﾗｸﾞ]"
	Else
		xStr = xStr & ",CASE [M_社員].[給与区分]"
		xStr = xStr & " WHEN 0 THEN [M_勤怠基本].[人件費表示月給者]"
		xStr = xStr & " WHEN 1 THEN [M_勤怠基本].[人件費表示日給者]"
		xStr = xStr & " WHEN 2 THEN [M_勤怠基本].[人件費表示時給者]"
		xStr = xStr & " ELSE 0 END AS [人件費表示ﾌﾗｸﾞ]"
	End If
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ1] AS [ｶｳﾝﾄ1]"
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ2] AS [ｶｳﾝﾄ2]"
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ3] AS [ｶｳﾝﾄ3]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ1名称],'')='' THEN 'ｶｳﾝﾄ1' ELSE [M_勤怠基本].[ｶｳﾝﾄ1名称] END AS [ｶｳﾝﾄ1名称]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ2名称],'')='' THEN 'ｶｳﾝﾄ2' ELSE [M_勤怠基本].[ｶｳﾝﾄ2名称] END AS [ｶｳﾝﾄ2名称]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ3名称],'')='' THEN 'ｶｳﾝﾄ3' ELSE [M_勤怠基本].[ｶｳﾝﾄ3名称] END AS [ｶｳﾝﾄ3名称]"
	xStr = xStr & ",'00:00' AS [応援開始時間]"
	xStr = xStr & ",'00:00' AS [応援終了時間]"
	xStr = xStr & ",[M_部署].[部署CD] AS [部署CD]"
	xStr = xStr & ",[M_部署].[部署名称] AS [部署名称]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分CD], 0) AS [管理区分CD]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分名称], '') AS [管理区分名称]"
	xStr = xStr & ",[B_勤怠修正F].[修正ﾌﾗｸﾞ] AS [修正ﾌﾗｸﾞ]"
	xStr = xStr & ",[B_勤怠修正F].[打刻なしﾌﾗｸﾞ] AS [打刻なしﾌﾗｸﾞ]"
	xStr = xStr & ",[B_勤怠ｻﾌﾞF].[交通費] + ISNULL(応援集計.[応援交通費],0) AS [交通費]"
	xStr = xStr & ",[B_勤怠F].[打刻出勤時間] AS [打刻出勤時間]"
	xStr = xStr & ",[B_勤怠F].[打刻退勤時間] AS [打刻退勤時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩1開始時間] AS [打刻休憩1開始時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩1終了時間] AS [打刻休憩1終了時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩2開始時間] AS [打刻休憩2開始時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩2終了時間] AS [打刻休憩2終了時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩3開始時間] AS [打刻休憩3開始時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩3終了時間] AS [打刻休憩3終了時間]"
	xStr = xStr & ",[M_勤怠基本].[金額計算端数]"
	xStr = xStr & ",WK_勤務区分_企業別.[種別] AS [勤務種別]"
	xStr = xStr & ",CASE WHEN [M_勤怠基本].[部署管理単位]=1 THEN ISNULL([M_店舗部署設定].[部署表示順],9999) ELSE 0 END AS [部署表示順]"
	xStr = xStr & ",[M_勤怠基本].[時間表示方法]"
	xStr = xStr & " FROM [B_勤怠F]"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "   ON [M_店舗].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_店舗].[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "   ON [M_社員].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_社員].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & " LEFT JOIN [M_部署]"
	xStr = xStr & "   ON [M_部署].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_部署].[部署CD] = [B_勤怠F].[部署CD]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分1"
	xStr = xStr & "   ON TMP管理区分1.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分1.[管理区分CD] = [M_社員].[管理区分]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分2"
	xStr = xStr & "   ON TMP管理区分2.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分2.[管理区分CD] = [M_社員].[管理区分2]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分3"
	xStr = xStr & "   ON TMP管理区分3.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分3.[管理区分CD] = [M_社員].[管理区分3]"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], [B_勤怠F].[企業CD])"
	xStr = xStr & " LEFT JOIN M_勤怠基本勤務区分設定 WK_勤務区分_共通"
	xStr = xStr & "   ON WK_勤務区分_共通.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & "  AND WK_勤務区分_共通.[企業CD] = 0"
	xStr = xStr & " LEFT JOIN VM_勤怠基本勤務区分設定 WK_勤務区分_企業別"
	xStr = xStr & "   ON WK_勤務区分_企業別.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & " LEFT JOIN [B_勤怠ｻﾌﾞF]"
	xStr = xStr & "   ON [B_勤怠ｻﾌﾞF].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [B_勤怠ｻﾌﾞF].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & "  AND [B_勤怠ｻﾌﾞF].[年月日] = [B_勤怠F].[年月日]"
	xStr = xStr & " LEFT JOIN ("
	xStr = xStr & " SELECT [企業CD],[社員CD],[年月日],SUM([人件費]) AS [応援人件費],SUM([応援交通費]) AS [応援交通費]"
	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " GROUP BY [企業CD],[社員CD],[年月日]"
	xStr = xStr & ") AS 応援集計"
	xStr = xStr & "   ON 応援集計.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND 応援集計.[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & "  AND 応援集計.[年月日] = [B_勤怠F].[年月日]"
	xStr = xStr & " LEFT JOIN [B_勤怠修正F]"
	xStr = xStr & "   ON [B_勤怠修正F].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [B_勤怠修正F].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & "  AND [B_勤怠修正F].[年月日] = [B_勤怠F].[年月日]"
	xStr = xStr & " LEFT JOIN [M_店舗部署設定]"
	xStr = xStr & "   ON [M_店舗部署設定].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[部署CD] = [B_勤怠F].[部署CD]"
	'WHERE句
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & " SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD=[B_勤怠F].[企業CD]"
	xStr = xStr & "   AND TMP_店舗.店舗CD=[B_勤怠F].[店舗CD]"
	xStr = xStr & "   AND TMP_店舗.表示切替日 >= '" & vstrNengappi & "'"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND TMP_店舗.企業CD = " & vstrKigyoCd
	End If
	If apblnIsTenpo Then
		xStr = xStr & " AND TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & ")"
	If vstrBushoCd <> "0" Then
        If InStr(1, vstrBushoCd, ",") = 0 Then
            xstrBushoCd = "'" & vstrBushoCd & "'"
        Else
            xarrBushoCd = Split(vstrBushoCd, ",")
            xstrBushoCd = "'" & xarrBushoCd(0) & "'"
            For xIdx = 1 To Ubound(xarrBushoCd)
                xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
            Next
        End If

		xStr = xStr & " AND RIGHT('00000000' + CAST([M_部署].[企業CD] AS VARCHAR), 8) + RIGHT('0000' + CAST([M_部署].[部署CD] AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
	End If
	Select Case vintKanriKbnType
	Case 0
		If vstrKanriKbn <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & ")"
		End If
	Case 1
		If vstrKanriKbn1 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & ")"
		End If
		If vstrKanriKbn2 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & ")"
		End If
		If vstrKanriKbn3 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & ")"
		End If
	End Select
	Select Case vintShainKbn
	Case 0
		xStr = xStr & " AND [M_社員].[社員区分] = 0"
	Case 1
		xStr = xStr & " AND [M_社員].[社員区分] <> 0"
	End Select
	If vstrShainCd <> "" Then
		xStr = xStr & " AND [B_勤怠F].[社員CD] = " & vstrShainCd
	End If
	xStr = xStr & " AND [B_勤怠F].[年月日] = '" & vstrNengappi & "'"
	'月給者は公休も表示してみる
	xStr = xStr & " AND ([B_勤怠F].[勤務区分] <> 2 OR [M_社員].[給与区分] = 0)"
	xStr = xStr & ""
	Call asOutputDebugModeSqlLogTxt("afInsertKintaiDataList_Day(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, rRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertKintaiDataList_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertKintaiDataList_Day = True
	
End Function

Function afInsertOuenInDataList_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrNengappi, ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrBushoCd, _
									ByVal vintKanriKbnType, ByVal vstrKanriKbn, ByVal vstrKanriKbn1, ByVal vstrKanriKbn2, ByVal vstrKanriKbn3, ByVal vstrShainCd, ByVal vintShainKbn, _
									ByRef rRecCnt)
'************************************************************************
'*	関数名			: Function afInsertOuenInDataList_Day
'*	機能概要		: B_応援Fから対象日データを抽出しワークに挿入(応援者[入])（日別）
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vstrNengappi    :年月日(IN)
'*					: ByVal vstrKigyoCd     :企業CD(IN)
'*					: ByVal vstrTenpoIndex  :店舗INDEX(IN)
'*					: ByVal vstrBushoCd     :部署CDのリスト(IN)
'*					: ByVal vintKanriKbnType:管理区分条件(0:OR、1:AND)(IN)
'*					: ByVal vstrKanriKbn    :管理区分CDのリスト(IN)
'*					: ByVal vstrKanriKbn1   :管理区分CDの1(IN)
'*					: ByVal vstrKanriKbn2   :管理区分CDの2(IN)
'*					: ByVal vstrKanriKbn3   :管理区分CDの3(IN)
'*					: ByVal vstrShainCd     :社員CD(IN)
'*					: ByVal vintShainKbn    :社員区分(IN)
'*					: ByRef rRecCnt:件数(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx 
    	
	afInsertOuenInDataList_Day = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVB_勤怠一覧表]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[社員CD表示]"
	xStr = xStr & ",[氏名]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[曜日区分]"
	xStr = xStr & ",[曜日]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[店舗CD1]"
	xStr = xStr & ",[店舗名称1]"
	xStr = xStr & ",[店舗CD2]"
	xStr = xStr & ",[店舗CD2表示]"
	xStr = xStr & ",[店舗名称2]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[社員区分名]"
	xStr = xStr & ",[出勤区分]"
	xStr = xStr & ",[出勤区分名]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & ",[応援開始時間]"
	xStr = xStr & ",[応援終了時間]"
	xStr = xStr & ",[応援時間]"
	xStr = xStr & ",[応援単価1時間]"
	xStr = xStr & ",[応援単価2時間]"
	xStr = xStr & ",[応援単価3時間]"
	xStr = xStr & ",[応援単価4時間]"
	xStr = xStr & ",[応援残業時間]"
	xStr = xStr & ",[応援人件費]"
	xStr = xStr & ",[応援交通費]"
	xStr = xStr & ",[人件費表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[部署CD]"
	xStr = xStr & ",[部署名称]"
	xStr = xStr & ",[管理区分CD]"
	xStr = xStr & ",[管理区分名称]"
	xStr = xStr & ",[金額計算端数]"
	xStr = xStr & ",[勤務種別]"
	xStr = xStr & ",[部署表示順]"
	xStr = xStr & ",[時間表示方法]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & apstrServerName & "' AS [ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[B_応援F].[企業CD] AS [企業CD]"
	xStr = xStr & ",[B_応援F].[社員CD] AS [社員CD]"
	xStr = xStr & ",[B_応援F].[社員CD] AS [社員CD表示]"
	xStr = xStr & ",[M_社員].[氏名] AS [氏名]"
	xStr = xStr & ",[B_応援F].[年月日] AS [年月日]"
	xStr = xStr & ",DATEPART(WEEKDAY, [B_応援F].[年月日]) AS [曜日区分]"
	xStr = xStr & ",LEFT(DATENAME(WEEKDAY, [B_応援F].[年月日]),1) AS [曜日]"
	xStr = xStr & ",1 AS [応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[B_応援F].[店舗CD] AS [店舗CD1]"
	xStr = xStr & ",応援先店舗.[店舗名称] AS [店舗名称1]"
	xStr = xStr & ",[B_勤怠F].[店舗CD] AS [店舗CD2]"
	xStr = xStr & ",[B_勤怠F].[店舗CD] AS [店舗CD2表示]"
	xStr = xStr & ",': '+応援元店舗.[店舗名称] AS [店舗名称2]"
	xStr = xStr & ",[M_社員].[社員区分] AS [社員区分]"
	xStr = xStr & ",(CASE [M_社員].[社員区分] WHEN 0 THEN '社' WHEN 1 THEN 'Ｐ' ELSE 'Ａ' END) AS [社員区分名]"
	xStr = xStr & ",[B_勤怠F].[勤務区分] AS [出勤区分]"
	xStr = xStr & ",ISNULL(WK_勤務区分_企業別.[名称], WK_勤務区分_共通.[名称]) AS [出勤区分名]"
	xStr = xStr & ",[B_勤怠F].[出勤時間] AS [出勤時間]"
	xStr = xStr & ",[B_勤怠F].[退勤時間] AS [退勤時間]"
	xStr = xStr & ",ISNULL([B_応援F].[応援開始時間],'  :  ') AS [応援開始時間]"
	xStr = xStr & ",ISNULL([B_応援F].[応援終了時間],'  :  ') AS [応援終了時間]"
	xStr = xStr & ",[B_応援F].[実労働時間] AS [応援時間]"
	xStr = xStr & ",[B_応援F].[単価1時間] AS [応援単価1時間]"
	xStr = xStr & ",[B_応援F].[単価2時間] AS [応援単価2時間]"
	xStr = xStr & ",[B_応援F].[単価3時間] AS [応援単価3時間]"
	xStr = xStr & ",[B_応援F].[単価4時間] AS [応援単価4時間]"
	xStr = xStr & ",[B_応援F].[残業時間] AS [応援残業時間]"
	xStr = xStr & ",[B_応援F].[人件費] AS [応援人件費]"
	xStr = xStr & ",CASE WHEN [B_応援F].[交通費支払元] = 0 THEN 0 ELSE [B_応援F].[応援交通費] END AS [応援交通費]"
	If apstrLogonComType = CON_HONBU Then
		xStr = xStr & ",1 AS [人件費表示ﾌﾗｸﾞ]"
	Else
		xStr = xStr & ",CASE [M_社員].[給与区分]"
		xStr = xStr & " WHEN 0 THEN [M_勤怠基本].[人件費表示月給者]"
		xStr = xStr & " WHEN 1 THEN [M_勤怠基本].[人件費表示日給者]"
		xStr = xStr & " WHEN 2 THEN [M_勤怠基本].[人件費表示時給者]"
		xStr = xStr & " ELSE 0 END AS [人件費表示ﾌﾗｸﾞ]"
	End If
	xStr = xStr & ",[M_部署].[部署CD] AS [部署CD]"
	xStr = xStr & ",[M_部署].[部署名称] AS [部署名称]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分CD], 0) AS [管理区分CD]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分名称], '') AS [管理区分名称]"
	xStr = xStr & ",[M_勤怠基本].[金額計算端数]"
	xStr = xStr & ",WK_勤務区分_企業別.[種別] AS [勤務種別]"
	xStr = xStr & ",CASE WHEN [M_勤怠基本].[部署管理単位]=1 THEN ISNULL([M_店舗部署設定].[部署表示順],9999) ELSE 0 END AS [部署表示順]"
	xStr = xStr & ",[M_勤怠基本].[時間表示方法]"
	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " INNER JOIN [M_店舗] AS 応援先店舗"
	xStr = xStr & "   ON 応援先店舗.[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND 応援先店舗.[店舗CD] = [B_応援F].[店舗CD]"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "   ON [M_社員].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND [M_社員].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " LEFT JOIN [B_勤怠F]"
	xStr = xStr & "   ON [B_勤怠F].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND [B_勤怠F].[年月日] = [B_応援F].[年月日]"
	xStr = xStr & "  AND [B_勤怠F].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " LEFT JOIN [M_店舗] AS 応援元店舗"
	xStr = xStr & "   ON 応援元店舗.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND 応援元店舗.[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_部署]"
	xStr = xStr & "   ON [M_部署].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND [M_部署].[部署CD] = [B_応援F].[部署CD]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分1"
	xStr = xStr & "   ON TMP管理区分1.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分1.[管理区分CD] = [M_社員].[管理区分]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分2"
	xStr = xStr & "   ON TMP管理区分2.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分2.[管理区分CD] = [M_社員].[管理区分2]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分3"
	xStr = xStr & "   ON TMP管理区分3.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分3.[管理区分CD] = [M_社員].[管理区分3]"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = 応援先店舗.[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], [B_応援F].[企業CD])"
	xStr = xStr & " LEFT JOIN M_勤怠基本勤務区分設定 WK_勤務区分_共通"
	xStr = xStr & "   ON WK_勤務区分_共通.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & "  AND WK_勤務区分_共通.[企業CD] = 0"
	xStr = xStr & " LEFT JOIN VM_勤怠基本勤務区分設定 WK_勤務区分_企業別"
	xStr = xStr & "   ON WK_勤務区分_企業別.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & " LEFT JOIN [M_店舗部署設定]"
	xStr = xStr & "   ON [M_店舗部署設定].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[店舗CD] = [B_応援F].[店舗CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[部署CD] = [B_応援F].[部署CD]"
	'WHERE句
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & " SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD=[B_応援F].[企業CD]"	'★★★
	xStr = xStr & "   AND TMP_店舗.店舗CD=[B_応援F].[店舗CD]"	'★★★
	xStr = xStr & "   AND TMP_店舗.表示切替日 >= '" & vstrNengappi & "'"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND TMP_店舗.企業CD = " & vstrKigyoCd
	End If
	If apblnIsTenpo Then
		xStr = xStr & " AND TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & ")"
	If vstrBushoCd <> "0" Then
        If InStr(1, vstrBushoCd, ",") = 0 Then
            xstrBushoCd = "'" & vstrBushoCd & "'"
        Else
            xarrBushoCd = Split(vstrBushoCd, ",")
            xstrBushoCd = "'" & xarrBushoCd(0) & "'"
            For xIdx = 1 To Ubound(xarrBushoCd)
                xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
            Next
        End If 

		xStr = xStr & " AND RIGHT('00000000' + CAST([M_部署].[企業CD] AS VARCHAR), 8) + RIGHT('0000' + CAST([M_部署].[部署CD] AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
	End If
	Select Case vintKanriKbnType
	Case 0
		If vstrKanriKbn <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & ")"
		End If
	Case 1
		If vstrKanriKbn1 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & ")"
		End If
		If vstrKanriKbn2 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & ")"
		End If
		If vstrKanriKbn3 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & ")"
		End If
	End Select
	Select Case vintShainKbn
	Case 0
		xStr = xStr & " AND [M_社員].[社員区分] = 0"
	Case 1
		xStr = xStr & " AND [M_社員].[社員区分] <> 0"
	End Select
	If vstrShainCd <> "" Then
		xStr = xStr & " AND [B_応援F].[社員CD] = " & vstrShainCd
	End If
	xStr = xStr & " AND [B_応援F].[年月日] = '" & vstrNengappi & "'"
	xStr = xStr & ""
	Call asOutputDebugModeSqlLogTxt("afInsertOuenInDataList_Day(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, rRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertOuenInDataList_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertOuenInDataList_Day = True
	
End Function

Function afInsertOuenOutDataList_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrNengappi, ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrBushoCd, _
									 ByVal vintKanriKbnType, ByVal vstrKanriKbn, ByVal vstrKanriKbn1, ByVal vstrKanriKbn2, ByVal vstrKanriKbn3, ByVal vstrShainCd, ByVal vintShainKbn, _
									 ByRef rRecCnt)
'************************************************************************
'*	関数名			: Function afInsertOuenOutDataList_Day
'*	機能概要		: B_応援Fから対象日データを抽出しワークに挿入(応援者[出])（日別）
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vstrNengappi    :年月日(IN)
'*					: ByVal vstrKigyoCd     :企業CD(IN)
'*					: ByVal vstrTenpoIndex  :店舗INDEX(IN)
'*					: ByVal vstrBushoCd     :部署CDのリスト(IN)
'*					: ByVal vintKanriKbnType:管理区分条件(0:OR、1:AND)(IN)
'*					: ByVal vstrKanriKbn    :管理区分CDのリスト(IN)
'*					: ByVal vstrKanriKbn1   :管理区分CDの1(IN)
'*					: ByVal vstrKanriKbn2   :管理区分CDの2(IN)
'*					: ByVal vstrKanriKbn3   :管理区分CDの3(IN)
'*					: ByVal vstrShainCd     :社員CD(IN)
'*					: ByVal vintShainKbn    :社員区分(IN)
'*					: ByRef rRecCnt:件数(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx
    	
	afInsertOuenOutDataList_Day = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVB_勤怠一覧表]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[社員CD表示]"
	xStr = xStr & ",[氏名]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[曜日区分]"
	xStr = xStr & ",[曜日]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[店舗CD1]"
	xStr = xStr & ",[店舗名称1]"
	xStr = xStr & ",[店舗CD2]"
	xStr = xStr & ",[店舗CD2表示]"
	xStr = xStr & ",[店舗名称2]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[社員区分名]"
	xStr = xStr & ",[出勤区分]"
	xStr = xStr & ",[出勤区分名]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & ",[応援開始時間]"
	xStr = xStr & ",[応援終了時間]"
	xStr = xStr & ",[応援時間]"
	xStr = xStr & ",[応援単価1時間]"
	xStr = xStr & ",[応援単価2時間]"
	xStr = xStr & ",[応援単価3時間]"
	xStr = xStr & ",[応援単価4時間]"
	xStr = xStr & ",[応援残業時間]"
	xStr = xStr & ",[応援人件費]"
	xStr = xStr & ",[応援交通費]"
	xStr = xStr & ",[人件費表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[部署CD]"
	xStr = xStr & ",[部署名称]"
	xStr = xStr & ",[管理区分CD]"
	xStr = xStr & ",[管理区分名称]"
	xStr = xStr & ",[金額計算端数]"
	xStr = xStr & ",[勤務種別]"
	xStr = xStr & ",[部署表示順]"
	xStr = xStr & ",[時間表示方法]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & apstrServerName & "' AS [ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[B_応援F].[企業CD] AS [企業CD]"
	xStr = xStr & ",[B_応援F].[社員CD] AS [社員CD]"
	xStr = xStr & ",[B_応援F].[社員CD] AS [社員CD表示]"
	xStr = xStr & ",[M_社員].[氏名] AS [氏名]"
	xStr = xStr & ",[B_応援F].[年月日] AS [年月日]"
	xStr = xStr & ",DATEPART(WEEKDAY, [B_応援F].[年月日]) AS [曜日区分]"
	xStr = xStr & ",LEFT(DATENAME(WEEKDAY, [B_応援F].[年月日]),1) AS [曜日]"
	xStr = xStr & ",2 AS [応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[B_勤怠F].[店舗CD] AS [店舗CD1]"
	xStr = xStr & ",応援元店舗.[店舗名称] AS [店舗名称1]"
	xStr = xStr & ",[B_応援F].[店舗CD] AS [店舗CD2]"
	xStr = xStr & ",[B_応援F].[店舗CD] AS [店舗CD2表示]"
	xStr = xStr & ",': '+応援先店舗.[店舗名称] AS [店舗名称2]"
	xStr = xStr & ",[M_社員].[社員区分] AS [社員区分]"
	xStr = xStr & ",(CASE [M_社員].[社員区分] WHEN 0 THEN '社' WHEN 1 THEN 'Ｐ' ELSE 'Ａ' END) AS [社員区分名]"
	xStr = xStr & ",[B_勤怠F].[勤務区分] AS [出勤区分]"
	xStr = xStr & ",ISNULL(WK_勤務区分_企業別.[名称], WK_勤務区分_共通.[名称]) AS [出勤区分名]"
	xStr = xStr & ",[B_勤怠F].[出勤時間] AS [出勤時間]"
	xStr = xStr & ",[B_勤怠F].[退勤時間] AS [退勤時間]"
	xStr = xStr & ",ISNULL([B_応援F].[応援開始時間],'  :  ') AS [応援開始時間]"
	xStr = xStr & ",ISNULL([B_応援F].[応援終了時間],'  :  ') AS [応援終了時間]"
	xStr = xStr & ",[B_応援F].[実労働時間] AS [応援時間]"
	xStr = xStr & ",[B_応援F].[単価1時間] AS [応援単価1時間]"
	xStr = xStr & ",[B_応援F].[単価2時間] AS [応援単価2時間]"
	xStr = xStr & ",[B_応援F].[単価3時間] AS [応援単価3時間]"
	xStr = xStr & ",[B_応援F].[単価4時間] AS [応援単価4時間]"
	xStr = xStr & ",[B_応援F].[残業時間] AS [応援残業時間]"
	xStr = xStr & ",[B_応援F].[人件費] AS [応援人件費]"
	xStr = xStr & ",CASE WHEN [B_応援F].[交通費支払元] = 0 THEN 0 ELSE [B_応援F].[応援交通費] END AS [応援交通費]"
	If apstrLogonComType = CON_HONBU Then
		xStr = xStr & ",1 AS [人件費表示ﾌﾗｸﾞ]"
	Else
		xStr = xStr & ",CASE [M_社員].[給与区分]"
		xStr = xStr & " WHEN 0 THEN [M_勤怠基本].[人件費表示月給者]"
		xStr = xStr & " WHEN 1 THEN [M_勤怠基本].[人件費表示日給者]"
		xStr = xStr & " WHEN 2 THEN [M_勤怠基本].[人件費表示時給者]"
		xStr = xStr & " ELSE 0 END AS [人件費表示ﾌﾗｸﾞ]"
	End If
	xStr = xStr & ",[M_部署].[部署CD] AS [部署CD]"
	xStr = xStr & ",[M_部署].[部署名称] AS [部署名称]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分CD], 0) AS [管理区分CD]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分名称], '') AS [管理区分名称]"
	xStr = xStr & ",[M_勤怠基本].[金額計算端数]"
	xStr = xStr & ",WK_勤務区分_企業別.[種別] AS [勤務種別]"
	xStr = xStr & ",CASE WHEN [M_勤怠基本].[部署管理単位]=1 THEN ISNULL([M_店舗部署設定].[部署表示順],9999) ELSE 0 END AS [部署表示順]"
	xStr = xStr & ",[M_勤怠基本].[時間表示方法]"
	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " INNER JOIN [M_店舗] AS 応援先店舗"
	xStr = xStr & "   ON 応援先店舗.[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND 応援先店舗.[店舗CD] = [B_応援F].[店舗CD]"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "   ON [M_社員].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND [M_社員].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " LEFT JOIN [B_勤怠F]"
	xStr = xStr & "   ON [B_勤怠F].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & "  AND [B_勤怠F].[年月日] = [B_応援F].[年月日]"
	xStr = xStr & "  AND [B_勤怠F].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " LEFT JOIN [M_店舗] AS 応援元店舗"
	xStr = xStr & "   ON 応援元店舗.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND 応援元店舗.[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_部署]"
	xStr = xStr & "   ON [M_部署].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_部署].[部署CD] = [B_勤怠F].[部署CD]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分1"
	xStr = xStr & "   ON TMP管理区分1.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分1.[管理区分CD] = [M_社員].[管理区分]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分2"
	xStr = xStr & "   ON TMP管理区分2.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分2.[管理区分CD] = [M_社員].[管理区分2]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分3"
	xStr = xStr & "   ON TMP管理区分3.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分3.[管理区分CD] = [M_社員].[管理区分3]"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = 応援元店舗.[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], [B_勤怠F].[企業CD])"
	xStr = xStr & " LEFT JOIN M_勤怠基本勤務区分設定 WK_勤務区分_共通"
	xStr = xStr & "   ON WK_勤務区分_共通.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & "  AND WK_勤務区分_共通.[企業CD] = 0"
	xStr = xStr & " LEFT JOIN VM_勤怠基本勤務区分設定 WK_勤務区分_企業別"
	xStr = xStr & "   ON WK_勤務区分_企業別.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & " LEFT JOIN [M_店舗部署設定]"
	xStr = xStr & "   ON [M_店舗部署設定].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[部署CD] = [B_勤怠F].[部署CD]"
	'WHERE句
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & " SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD=[B_勤怠F].[企業CD]"	'★★★
	xStr = xStr & "   AND TMP_店舗.店舗CD=[B_勤怠F].[店舗CD]"	'★★★
	xStr = xStr & "   AND TMP_店舗.表示切替日 >= '" & vstrNengappi & "'"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND TMP_店舗.企業CD = " & vstrKigyoCd
	End If
	If apblnIsTenpo Then
		xStr = xStr & " AND TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & ")"
	If vstrBushoCd <> "0" Then
        If InStr(1, vstrBushoCd, ",") = 0 Then
            xstrBushoCd = "'" & vstrBushoCd & "'"
        Else
            xarrBushoCd = Split(vstrBushoCd, ",")
            xstrBushoCd = "'" & xarrBushoCd(0) & "'"
            For xIdx = 1 To Ubound(xarrBushoCd)
                xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
            Next
        End If

		xStr = xStr & " AND RIGHT('00000000' + CAST([M_部署].[企業CD] AS VARCHAR), 8) + RIGHT('0000' + CAST([M_部署].[部署CD] AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
	End If
	Select Case vintKanriKbnType
	Case 0
		If vstrKanriKbn <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & ")"
		End If
	Case 1
		If vstrKanriKbn1 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & ")"
		End If
		If vstrKanriKbn2 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & ")"
		End If
		If vstrKanriKbn3 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & ")"
		End If
	End Select
	Select Case vintShainKbn
	Case 0
		xStr = xStr & " AND [M_社員].[社員区分] = 0"
	Case 1
		xStr = xStr & " AND [M_社員].[社員区分] <> 0"
	End Select
	If vstrShainCd <> "" Then
		xStr = xStr & " AND [B_応援F].[社員CD] = " & vstrShainCd
	End If
	xStr = xStr & " AND [B_応援F].[年月日] = '" & vstrNengappi & "'"
	xStr = xStr & ""
	Call asOutputDebugModeSqlLogTxt("afInsertOuenOutDataList_Day(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, rRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertOuenOutDataList_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertOuenOutDataList_Day = True
	
End Function

Function afUpdateMaskOuenData_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintOuenFlag)
'************************************************************************
'*	関数名			: Function afUpdateMaskOuenData_Day
'*	機能概要		: FC時、自企業店舗以外の応援について、店舗CD表示、店舗名称(、社員CD表示、氏名)をマスク
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vintOuenFlag    :1:応援入、2:応援出(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateMaskOuenData_Day = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [SVB_勤怠一覧表] SET"
	xStr = xStr & " [店舗CD2表示] = '****'"			'<店舗CD2表示, varchar(5),>
	xStr = xStr & ",[店舗名称2] = ': その他店舗'"	'<店舗名称2, varchar(100),>
	If vintOuenFlag = 1 Then
		xStr = xStr & ",[社員CD表示] = '****'"			'<社員CD表示, varchar(8),>
		xStr = xStr & ",[氏名] = '＊＊＊＊＊＊＊＊'"	'<氏名, varchar(20),>
	End If
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	xStr = xStr & " AND [応援ﾌﾗｸﾞ] = " & vintOuenFlag
	xStr = xStr & " AND NOT EXISTS ("
	xStr = xStr & " SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD=[SVB_勤怠一覧表].[企業CD]"
	xStr = xStr & "   AND TMP_店舗.店舗CD=[SVB_勤怠一覧表].[店舗CD2]"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afUpdateMaskOuenData_Day(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateMaskOuenData_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateMaskOuenData_Day = True
	
End Function

Function afUpdateTotalValue_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrJoinSql, ByVal vstrItemKigyoCD_L, ByVal vstrItemKigyoNM_L, ByVal vstrItemKigyoNM_R, ByVal vstrItemTenpoNM)
'************************************************************************
'*	関数名			: Function afUpdateTotalValue_Day
'*	機能概要		: 店舗毎の合計ﾃﾞｰﾀと、企業表示情報をUPDATE
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vstrJoinSql
'*					: ByVal vstrItemKigyoCD_L
'*					: ByVal vstrItemKigyoNM_L
'*					: ByVal vstrItemKigyoNM_R
'*					: ByVal vstrItemTenpoNM
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24   No.303 新勤怠管理 by 吉村
'*	更新履歴		: Rev 14.8.21   延べ人数合計項目の追加 by 藤本
'*	更新履歴		: Rev 15.8.5    応援出人数が正しく表示されない不具合対応 by 西野
'*	                : Rev 15.8.28   自動チェックツールの判定箇所を修正 by 力久
'*	                : Rev 16.12.27  人件費合計金額端数処理修正 by tamura
'************************************************************************
Dim xRecCnt
	
	afUpdateTotalValue_Day = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [SVB_勤怠一覧表] SET"
	xStr = xStr & " [勤怠時間店舗計] = ISNULL(勤怠時間,0)"
	xStr = xStr & ",[応援入時間店舗計] = ISNULL(応援入時間,0)"
	xStr = xStr & ",[応援出時間店舗計] = ISNULL(応援出時間,0)"
	xStr = xStr & ",[実働時間店舗計] = ISNULL(勤怠時間,0)+ISNULL(応援入時間,0)-ISNULL(応援出時間,0)"
	xStr = xStr & ",[勤怠人件費店舗計] = CASE WHEN 金額計算端数 = 0 THEN CEILING(ISNULL(勤怠人件費,0)) ELSE CASE WHEN 金額計算端数 = 1 THEN FLOOR(ISNULL(勤怠人件費,0)) ELSE ROUND(ISNULL(勤怠人件費,0),0) END END"
	xStr = xStr & ",[応援入人件費店舗計] = CASE WHEN 金額計算端数 = 0 THEN CEILING(ISNULL(応援入人件費,0)) ELSE CASE WHEN 金額計算端数 = 1 THEN FLOOR(ISNULL(応援入人件費,0)) ELSE ROUND(ISNULL(応援入人件費,0),0) END END"
	xStr = xStr & ",[応援出人件費店舗計] = CASE WHEN 金額計算端数 = 0 THEN CEILING(ISNULL(応援出人件費,0)) ELSE CASE WHEN 金額計算端数 = 1 THEN FLOOR(ISNULL(応援出人件費,0)) ELSE ROUND(ISNULL(応援出人件費,0),0) END END"
	xStr = xStr & ",[実働人件費店舗計] = CASE WHEN 金額計算端数 = 0 THEN CEILING(ISNULL(勤怠人件費,0)) ELSE CASE WHEN 金額計算端数 = 1 THEN FLOOR(ISNULL(勤怠人件費,0)) ELSE ROUND(ISNULL(勤怠人件費,0),0) END END"
	xStr = xStr & " + CASE WHEN 金額計算端数 = 0 THEN CEILING(ISNULL(応援入人件費,0)) ELSE CASE WHEN 金額計算端数 = 1 THEN FLOOR(ISNULL(応援入人件費,0)) ELSE ROUND(ISNULL(応援入人件費,0),0) END END"
	xStr = xStr & " - CASE WHEN 金額計算端数 = 0 THEN CEILING(ISNULL(応援出人件費,0)) ELSE CASE WHEN 金額計算端数 = 1 THEN FLOOR(ISNULL(応援出人件費,0)) ELSE ROUND(ISNULL(応援出人件費,0),0) END END"
	xStr = xStr & ",[勤怠出勤人数店舗計] = ISNULL(勤怠人数,0)"
	xStr = xStr & ",[応援入出勤人数店舗計] = ISNULL(応援入人数,0)"
	xStr = xStr & ",[応援出出勤人数店舗計] = ISNULL(応援出FULL人数,0)"
	xStr = xStr & ",[実働出勤人数店舗計] = ISNULL(勤怠人数,0)+ISNULL(応援入人数,0)-ISNULL(応援出FULL人数,0)"
	xStr = xStr & ",[企業CDL] = " & vstrItemKigyoCD_L
	xStr = xStr & ",[企業名称L] = " & vstrItemKigyoNM_L
	If apintFcMode = 2 Then
		xStr = xStr & ",[企業名称R] = CASE WHEN WK_店舗計.企業CD = " & apstrLogonKigyoCd & " THEN '' ELSE (" & vstrItemKigyoNM_R & ") END"
	Else
		xStr = xStr & ",[企業名称R] = " & vstrItemKigyoNM_R
	End If
	xStr = xStr & ",[店舗名称1] = " & vstrItemTenpoNM
	xStr = xStr & ",[ｴﾗｰ] = CASE WHEN [応援ﾌﾗｸﾞ] = 0"
	xStr = xStr & " THEN (CASE WHEN [出勤区分] <= 1 AND [実労働時間] = 0 THEN '*' ELSE '' END)"
	xStr = xStr & " ELSE (CASE WHEN ([出勤区分] <= 1 AND [応援時間] = 0) OR [出勤区分] > 1 THEN '*' ELSE '' END)"
	xStr = xStr & " END"
	xStr = xStr & " FROM [SVB_勤怠一覧表] "
	xStr = xStr & "   LEFT JOIN ( "
	xStr = xStr & " SELECT"
	xStr = xStr & " 企業CD"
	xStr = xStr & ",店舗CD1"
	xStr = xStr & ",SUM(実労働時間) AS 勤怠時間"
	xStr = xStr & ",SUM(CASE WHEN [応援ﾌﾗｸﾞ] = 1 THEN [応援時間] ELSE 0 END) AS 応援入時間"
	xStr = xStr & ",SUM(CASE WHEN [応援ﾌﾗｸﾞ] = 2 THEN [応援時間] ELSE 0 END) AS 応援出時間"
	If apblnIsTenpo Then
		'店舗の場合はマスク分は合計対象外
		xStr = xStr & ",SUM(CASE WHEN [人件費表示ﾌﾗｸﾞ] = 1 THEN [人件費] ELSE 0 END) AS 勤怠人件費"
		xStr = xStr & ",SUM(CASE WHEN [人件費表示ﾌﾗｸﾞ] = 1 AND [応援ﾌﾗｸﾞ] = 1 THEN [応援人件費] ELSE 0 END) AS 応援入人件費"
		xStr = xStr & ",SUM(CASE WHEN [人件費表示ﾌﾗｸﾞ] = 1 AND [応援ﾌﾗｸﾞ] = 2 THEN [応援人件費] ELSE 0 END) AS 応援出人件費"
	Else
		xStr = xStr & ",SUM([人件費]) AS 勤怠人件費"
		xStr = xStr & ",SUM(CASE WHEN [応援ﾌﾗｸﾞ] = 1 THEN [応援人件費] ELSE 0 END) AS 応援入人件費"
		xStr = xStr & ",SUM(CASE WHEN [応援ﾌﾗｸﾞ] = 2 THEN [応援人件費] ELSE 0 END) AS 応援出人件費"
	End If
	xStr = xStr & ",SUM(CASE WHEN [応援ﾌﾗｸﾞ] = 0 AND [勤務種別] = 0 THEN 1 ELSE 0 END ) AS 勤怠人数 "
	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " 企業CD"
	xStr = xStr & ",店舗CD1"
	xStr = xStr & ") AS WK_店舗計"
	xStr = xStr & " ON WK_店舗計.企業CD = [SVB_勤怠一覧表].企業CD "
	xStr = xStr & " AND WK_店舗計.店舗CD1 = [SVB_勤怠一覧表].店舗CD1 "
	xStr = xStr & "LEFT JOIN ( "
	xStr = xStr & "SELECT 企業CD,店舗CD1,SUM(応援出FULL) AS 応援出FULL人数 , SUM(応援入ﾌﾗｸﾞ) AS 応援入人数"
	xStr = xStr & " FROM ("
	xStr = xStr & " SELECT"
	xStr = xStr & " [SVB_勤怠一覧表].企業CD"
	xStr = xStr & "  ,  [SVB_勤怠一覧表].店舗CD1 "
	xStr = xStr & "  ,  [SVB_勤怠一覧表].社員CD"
	xStr = xStr & "      , CASE "
	xStr = xStr & "        WHEN ( "
	xStr = xStr & "           (ROUND(SUM(CASE WHEN [SVB_勤怠一覧表].応援ﾌﾗｸﾞ=0 THEN 実労働時間 ELSE 0 END),3) = ROUND(SUM(CASE WHEN [SVB_勤怠一覧表].応援ﾌﾗｸﾞ=2 THEN [応援時間] ELSE 0 END),3) AND SUM(実労働時間) <> 0) "
    xStr = xStr & "             OR MAX(自店舗判断.自店舗応援ﾌﾗｸﾞ) = 1 "
	xStr = xStr & "        ) "
	xStr = xStr & "        THEN 1 "
	xStr = xStr & "        ELSE 0 "
	xStr = xStr & "        END AS 応援出FULL "
	xStr = xStr & "      , MAX( "
	xStr = xStr & "          CASE " 
	xStr = xStr & "          WHEN "
	xStr = xStr & "           応援入判断ﾌﾗｸﾞ = 1 "
	xStr = xStr & "          THEN 1 ELSE 0 "
	xStr = xStr & "          END "
	xStr = xStr & "        ) AS 応援入ﾌﾗｸﾞ "
	xStr = xStr & "    FROM [SVB_勤怠一覧表] "
	xStr = xStr & "    LEFT JOIN ( "
	xStr = xStr & "       SELECT "
	xStr = xStr & "       企業CD "
	xStr = xStr & "       , 店舗CD1 "
	xStr = xStr & "       , 店舗CD2 "
	xStr = xStr & "       , 社員CD "
	xStr = xStr & "       , 応援ﾌﾗｸﾞ "
	xStr = xStr & "       , CASE "
	xStr = xStr & "          WHEN  店舗CD1 = 店舗CD2 AND 応援ﾌﾗｸﾞ = 2"
	xStr = xStr & "          THEN 1 "
	xStr = xStr & "          ELSE 0 "
	xStr = xStr & "          END  AS 自店舗応援ﾌﾗｸﾞ "
	xStr = xStr & "       , CASE "
	xStr = xStr & "          WHEN 応援ﾌﾗｸﾞ = 1 "
	xStr = xStr & "          THEN 1 "
	xStr = xStr & "          ELSE 0 "
	xStr = xStr & "          END AS 応援入判断ﾌﾗｸﾞ "
	xStr = xStr & "       FROM [SVB_勤怠一覧表] "
	xStr = xStr & "       WHERE "
	xStr = xStr & "          [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & "          AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & "          AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	xStr = xStr & "          AND [勤務種別] = 0 "
	xStr = xStr & "       GROUP BY "
	xStr = xStr & "          企業CD,店舗CD1,応援ﾌﾗｸﾞ,店舗CD2,社員CD "
	xStr = xStr & "       ) AS 自店舗判断 "
	xStr = xStr & "         ON 自店舗判断.企業CD = [SVB_勤怠一覧表].企業CD "
	xStr = xStr & "         AND 自店舗判断.店舗CD1 = [SVB_勤怠一覧表].店舗CD1"
	xStr = xStr & "         AND 自店舗判断.店舗CD2 = [SVB_勤怠一覧表].店舗CD2"
	xStr = xStr & "         AND 自店舗判断.社員CD = [SVB_勤怠一覧表].社員CD"
	xStr = xStr & "         AND 自店舗判断.応援ﾌﾗｸﾞ = [SVB_勤怠一覧表].応援ﾌﾗｸﾞ "
	xStr = xStr & "    WHERE "
	xStr = xStr & "           [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & "       AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & "       AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	xStr = xStr & "       AND [勤務種別] = 0 "
	xStr = xStr & "   GROUP BY "
	xStr = xStr & "      [SVB_勤怠一覧表].企業CD "
	xStr = xStr & "      , [SVB_勤怠一覧表].店舗CD1 "
	xStr = xStr & "      , [SVB_勤怠一覧表].社員CD "
	xStr = xStr & "  ) AS WK_出勤人数1"
	xStr = xStr & " GROUP BY "
	xStr = xStr & "企業CD "
	xStr = xStr & ", 店舗CD1"
	xStr = xStr & ") AS WK_出勤人数"
	xStr = xStr & "    ON WK_出勤人数.企業CD = [SVB_勤怠一覧表].企業CD "
	xStr = xStr & "    AND WK_出勤人数.店舗CD1 = [SVB_勤怠一覧表].店舗CD1 "
	xStr = xStr & vstrJoinSql
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	xStr = xStr & " AND [SVB_勤怠一覧表].[企業CD] = WK_店舗計.企業CD"
	xStr = xStr & " AND [SVB_勤怠一覧表].[店舗CD1] = WK_店舗計.店舗CD1"
	Call asOutputDebugModeSqlLogTxt("afUpdateTotalValue_Day(report_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateTotalValue_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateTotalValue_Day = True
	
End Function



Function afUpdateMeisai3KeisenFlg(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintSearchJyoken, ByVal vblnOutTaniBusho, ByVal vblnOutTaniKanriKbn)
'************************************************************************
'*	関数名			: Function afUpdateMeisai3KeisenFlg
'*	機能概要		: 明細PDFに3行ずつの罫線を入れるために使用するﾌﾗｸﾞのUPDATE
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vintSearchJyoken:検索条件(0:日別、1:従業員別、2:警告者)
'*					: ByVal vblnOutTaniBusho    :出力単位_部署(IN)
'*					: ByVal vblnOutTaniKanriKbn :出力単位_管理区分(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.8.21 新規作成 by 藤本
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

Dim xRecCnt
	
	afUpdateMeisai3KeisenFlg = False
	
'エラー時も次のステップへ進む
On Error Resume Next


	xStr = "UPDATE [SVB_勤怠一覧表] SET"
	xStr = xStr & " [明細罫線出力ﾌﾗｸﾞ] = CASE WHEN TMP.明細カウント % 3 = 0 THEN 1 ELSE 0 END " 
	xStr = xStr & " FROM ( "
	xStr = xStr & " SELECT"
	xStr = xStr & "      SESSIONID"
	xStr = xStr & "      , 作成日時"
	xStr = xStr & "      , ｻｰﾊﾞｰ名"
	xStr = xStr & "      , 企業CD"
	xStr = xStr & "      , 店舗CD1"
	xStr = xStr & "      , 社員CD"
	xStr = xStr & "      , 年月日"
	xStr = xStr & "      , 応援ﾌﾗｸﾞ"
	xStr = xStr & "      , 店舗CD2"
	xStr = xStr & "      , ROW_NUMBER() OVER (" 
	xStr = xStr & "         PARTITION BY SESSIONID"
	xStr = xStr & "                     , 作成日時"
	xStr = xStr & "                     , ｻｰﾊﾞｰ名"
	xStr = xStr & "                     , 企業CD"
	xStr = xStr & "                     , 店舗CD1"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	If vblnOutTaniBusho Then
		xStr = xStr & ",[部署CD]"
	End If
	If vblnOutTaniKanriKbn Then
		xStr = xStr & ",[管理区分CD]"
	End If
	'日別以外であれば、従業員単位
	If vintSearchJyoken <> P_CON_SEARCH_JOKEN_HIBETU Then
		xStr = xStr & "                 , 社員CD "	
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " CASE WHEN [企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE [企業CD] END"
	xStr = xStr & ",[店舗CD1]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	If vblnOutTaniBusho Then
		xStr = xStr & ",[部署表示順]"
		xStr = xStr & ",[部署CD]"
	End If
	If vblnOutTaniKanriKbn Then
		xStr = xStr & ",[管理区分CD]"
	End If
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[店舗CD2]"
	xStr = xStr & ",[応援開始時間]"
	xStr = xStr & "         ) AS 明細カウント "
	xStr = xStr & "   FROM SVB_勤怠一覧表"
	xStr = xStr & "   WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & "   AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " WHERE TMP.SESSIONID = SVB_勤怠一覧表.SESSIONID"
	xStr = xStr & " AND TMP.作成日時 = SVB_勤怠一覧表.作成日時"
	xStr = xStr & " AND TMP.ｻｰﾊﾞｰ名 = SVB_勤怠一覧表.ｻｰﾊﾞｰ名"
	xStr = xStr & " AND TMP.企業CD = SVB_勤怠一覧表.企業CD"
	xStr = xStr & " AND TMP.店舗CD1 = SVB_勤怠一覧表.店舗CD1"
	xStr = xStr & " AND TMP.店舗CD2 = SVB_勤怠一覧表.店舗CD2"
	xStr = xStr & " AND TMP.社員CD = SVB_勤怠一覧表.社員CD"
	xStr = xStr & " AND TMP.年月日 = SVB_勤怠一覧表.年月日"
	xStr = xStr & " AND TMP.応援ﾌﾗｸﾞ = SVB_勤怠一覧表.応援ﾌﾗｸﾞ"
	
	Call asOutputDebugModeSqlLogTxt("afUpdateTotalValue_Day(report_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateTotalValue_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If

	afUpdateMeisai3KeisenFlg = True

End Function


Function afInsertWorkLogic_Jyugyoin(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vblnIsGatsudo, ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrHeitenKitenDay, _
									ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vintHyojiShozoku, _
									ByVal vintKanriKbnType, ByVal vstrKanriKbn, ByVal vstrKanriKbn1, ByVal vstrKanriKbn2, ByVal vstrKanriKbn3, _
									ByVal vstrShainCd, ByVal vintShainKbn, ByVal vintDakokuSaiHyoji)
'************************************************************************
'*	関数名			: Function afInsertWorkLogic_Jyugyoin
'*	機能概要		: ワーク作成ロジック（従業員別）
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vblnIsGatsudo     :月度の場合True(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrBushoCd       :部署CDのリスト(IN)
'*					: ByVal vintHyojiShozoku  :表示所属(0:現所属、1:入力実績)(IN)
'*					: ByVal vintKanriKbnType  :管理区分条件(0:OR、1:AND)(IN)
'*					: ByVal vstrKanriKbn      :管理区分CDのリスト(IN)
'*					: ByVal vstrKanriKbn1     :管理区分CDの1(IN)
'*					: ByVal vstrKanriKbn2     :管理区分CDの2(IN)
'*					: ByVal vstrKanriKbn3     :管理区分CDの3(IN)
'*					: ByVal vstrShainCd       :社員CD(IN)
'*					: ByVal vintDakokuSaiHyoji:打刻差異表示(0:しない、1:する)(IN)
'*					: ByVal vintShainKbn      :社員区分(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM	
	
	afInsertWorkLogic_Jyugyoin = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonComType, "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM, False) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkLogic_Jyugyoin(report_default.asp):帳票表示設定取得エラー(" & err.Description & ")"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'B_勤怠Fから対象月度データを抽出しワークに挿入
	If Not(afInsertKintaiDataList_Jyugyoin(vstrSessionId, vstrCreateDate, vblnIsGatsudo, vstrKikanFrom, vstrKikanTo, vstrHeitenKitenDay, _
			vstrKigyoCd, vstrTenpoIndex, vstrBushoCd, vintHyojiShozoku, _
			vintKanriKbnType, vstrKanriKbn, vstrKanriKbn1, vstrKanriKbn2, vstrKanriKbn3, vstrShainCd, vintShainKbn, _
			xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM, False)) Then
		Exit Function
	End If
	
	'月度の空行作成
	If Not(afInsertWorkBlank_Jyugyoin(vstrSessionId, vstrCreateDate, cfIIf(vblnIsGatsudo, vstrKikanFrom, ""))) Then
		Exit Function
	End If
	
	'打刻差異表示："する"の場合、修正データの自動生成
	If vintDakokuSaiHyoji = 1 Then
		If Not(afCreateShuseiData(vstrSessionId, vstrCreateDate)) Then
			Exit Function
		End If
	End If
	
	'明細3行区切りラインを出力するためのフラグのUPDATE
	If Not(afUpdateMeisai3KeisenFlg(vstrSessionId, vstrCreateDate, P_CON_SEARCH_JOKEN_JUGYOIN , False, False)) Then
		Exit Function
	End If
	
	afInsertWorkLogic_Jyugyoin = True
	
End Function

Function afInsertKintaiDataList_Jyugyoin(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vblnIsGatsudo, ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrHeitenKitenDay, _
										 ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vintHyojiShozoku, _
										 ByVal vintKanriKbnType, ByVal vstrKanriKbn, ByVal vstrKanriKbn1, ByVal vstrKanriKbn2, ByVal vstrKanriKbn3, ByVal vstrShainCd, ByVal vintShainKbn, _
										 ByVal vstrJoinSql, ByVal vstrItemKigyoCD_L, ByVal vstrItemKigyoNM_L, ByVal vstrItemKigyoNM_R, ByVal vstrItemTenpoNM, _
										 ByVal vblnIsWarning)
'************************************************************************
'*	関数名			: Function afInsertKintaiDataList_Jyugyoin
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fの追加処理(現在の勤怠データ)（従業員別）
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vblnIsGatsudo     :月度の場合True(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrBushoCd       :部署CDのリスト(IN)
'*					: ByVal vintHyojiShozoku  :表示所属(0:現所属、1:入力実績)(IN)
'*					: ByVal vintKanriKbnType  :管理区分条件(0:OR、1:AND)(IN)
'*					: ByVal vstrKanriKbn      :管理区分CDのリスト(IN)
'*					: ByVal vstrKanriKbn1     :管理区分CDの1(IN)
'*					: ByVal vstrKanriKbn2     :管理区分CDの2(IN)
'*					: ByVal vstrKanriKbn3     :管理区分CDの3(IN)
'*					: ByVal vstrShainCd       :社員CD(IN)
'*					: ByVal vintShainKbn      :社員区分(IN)
'*					: ByVal vstrJoinSql
'*					: ByVal vstrItemKigyoCD_L
'*					: ByVal vstrItemKigyoNM_L
'*					: ByVal vstrItemKigyoNM_R
'*					: ByVal vblnIsWarning
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xRecCnt
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx	

	afInsertKintaiDataList_Jyugyoin = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVB_勤怠一覧表]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[企業名称R]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[氏名]"
	If vblnIsGatsudo Then
		xStr = xStr & ",[月度]"
	End If
	xStr = xStr & ",[期間]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[曜日区分]"
	xStr = xStr & ",[曜日]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[店舗CD1]"
	xStr = xStr & ",[店舗名称1]"
	xStr = xStr & ",[店舗CD2]"
	xStr = xStr & ",[店舗名称2]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[社員区分名]"
	xStr = xStr & ",[出勤区分]"
	xStr = xStr & ",[出勤区分名]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & ",[休憩1開始時間]"
	xStr = xStr & ",[休憩1終了時間]"
	xStr = xStr & ",[休憩2開始時間]"
	xStr = xStr & ",[休憩2終了時間]"
	xStr = xStr & ",[休憩3開始時間]"
	xStr = xStr & ",[休憩3終了時間]"
	xStr = xStr & ",[実労働時間]"
	xStr = xStr & ",[単価1時間]"
	xStr = xStr & ",[単価2時間]"
	xStr = xStr & ",[単価3時間]"
	xStr = xStr & ",[単価4時間]"
	xStr = xStr & ",[休憩時間]"
	xStr = xStr & ",[残業時間]"
	xStr = xStr & ",[早出時間]"
	xStr = xStr & ",[人件費]"
	xStr = xStr & ",[人件費表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[ｶｳﾝﾄ1]"
	xStr = xStr & ",[ｶｳﾝﾄ2]"
	xStr = xStr & ",[ｶｳﾝﾄ3]"
	xStr = xStr & ",[ｶｳﾝﾄ1名称]"
	xStr = xStr & ",[ｶｳﾝﾄ2名称]"
	xStr = xStr & ",[ｶｳﾝﾄ3名称]"
	xStr = xStr & ",[応援開始時間]"
	xStr = xStr & ",[応援終了時間]"
	xStr = xStr & ",[部署CD]"
	xStr = xStr & ",[部署名称]"
	xStr = xStr & ",[管理区分CD]"
	xStr = xStr & ",[管理区分名称]"
	xStr = xStr & ",[ｴﾗｰ]"
	xStr = xStr & ",[修正ﾌﾗｸﾞ]"
	xStr = xStr & ",[打刻なしﾌﾗｸﾞ]"
	xStr = xStr & ",[交通費]"
	xStr = xStr & ",[打刻出勤時間]"
	xStr = xStr & ",[打刻退勤時間]"
	xStr = xStr & ",[打刻休憩1開始時間]"
	xStr = xStr & ",[打刻休憩1終了時間]"
	xStr = xStr & ",[打刻休憩2開始時間]"
	xStr = xStr & ",[打刻休憩2終了時間]"
	xStr = xStr & ",[打刻休憩3開始時間]"
	xStr = xStr & ",[打刻休憩3終了時間]"
	xStr = xStr & ",[金額計算端数]"
	xStr = xStr & ",[勤務種別]"
	xStr = xStr & ",[部署表示順]"
	xStr = xStr & ",[時間表示方法]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & apstrServerName & "' AS [ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[B_勤怠F].[企業CD] AS [企業CD]"
	xStr = xStr & "," & vstrItemKigyoCD_L & " AS [企業CDL]"
	xStr = xStr & "," & vstrItemKigyoNM_L & " AS [企業名称L]"
	If apintFcMode = 2 Then
		xStr = xStr & ",CASE WHEN [B_勤怠F].[企業CD] = " & apstrLogonKigyoCd & " THEN '' ELSE " & vstrItemKigyoNM_R & " END AS [企業名称R]"
	Else
		xStr = xStr & "," & vstrItemKigyoNM_R & " AS [企業名称R]"
	End If
	xStr = xStr & ",[B_勤怠F].[社員CD] AS [社員CD]"
	xStr = xStr & ",[M_社員].[氏名] AS [氏名]"
	If vblnIsGatsudo Then
		xStr = xStr & ",'" & vstrKikanFrom & "' AS [月度]"
		xStr = xStr & ",CASE WHEN M_社員.社員区分 = 0"
		xStr = xStr & " THEN dbo.fn_GetGetsudoHanni2('" & vstrKikanFrom & "', [M_勤怠基本].[締日], [M_勤怠基本].[月度ﾌﾗｸﾞ])"
		xStr = xStr & " ELSE dbo.fn_GetGetsudoHanni2('" & vstrKikanFrom & "', [M_勤怠基本].[締日PA], [M_勤怠基本].[月度ﾌﾗｸﾞPA])"
		xStr = xStr & " END AS [期間]"
	Else
		xStr = xStr & ",'" & vstrKikanFrom & vstrKikanTo & "' AS [期間]"
	End If
	xStr = xStr & ",[B_勤怠F].[年月日] AS [年月日]"
	xStr = xStr & ",DATEPART(WEEKDAY, [B_勤怠F].[年月日]) AS [曜日区分]"
	xStr = xStr & ",LEFT(DATENAME(WEEKDAY, [B_勤怠F].[年月日]),1) AS [曜日]"
	xStr = xStr & ",0 AS [応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[M_店舗].[店舗CD] AS [店舗CD1]"
	xStr = xStr & "," & vstrItemTenpoNM & " AS [店舗名称1]"
	xStr = xStr & ",0 AS [店舗CD2]"
	xStr = xStr & ",'' AS [店舗名称2]"
	xStr = xStr & ",[M_社員].[社員区分] AS [社員区分]"
	xStr = xStr & ",(CASE [M_社員].[社員区分] WHEN 0 THEN '社' WHEN 1 THEN 'Ｐ' ELSE 'Ａ' END) AS [社員区分名]"
	xStr = xStr & ",[B_勤怠F].[勤務区分] AS [出勤区分]"
	xStr = xStr & ",ISNULL(WK_勤務区分_企業別.[名称], WK_勤務区分_共通.[名称]) AS [出勤区分名]"
	xStr = xStr & ",[B_勤怠F].[出勤時間] AS [出勤時間]"
	xStr = xStr & ",[B_勤怠F].[退勤時間] AS [退勤時間]"
	xStr = xStr & ",[B_勤怠F].[休憩1開始時間] AS [休憩1開始時間]"
	xStr = xStr & ",[B_勤怠F].[休憩1終了時間] AS [休憩1終了時間]"
	xStr = xStr & ",[B_勤怠F].[休憩2開始時間] AS [休憩2開始時間]"
	xStr = xStr & ",[B_勤怠F].[休憩2終了時間] AS [休憩2終了時間]"
	xStr = xStr & ",[B_勤怠F].[休憩3開始時間] AS [休憩3開始時間]"
	xStr = xStr & ",[B_勤怠F].[休憩3終了時間] AS [休憩3終了時間]"
	xStr = xStr & ",[B_勤怠F].[実労働時間] AS [実労働時間]"
	xStr = xStr & ",[B_勤怠F].[単価1時間] AS [単価1時間]"
	xStr = xStr & ",[B_勤怠F].[単価2時間] AS [単価2時間]"
	xStr = xStr & ",[B_勤怠F].[単価3時間] AS [単価3時間]"
	xStr = xStr & ",[B_勤怠F].[単価4時間] AS [単価4時間]"
	xStr = xStr & ",[B_勤怠F].[休憩1時間] + [B_勤怠F].[休憩2時間] + [B_勤怠F].[休憩3時間] AS [休憩時間]"
	xStr = xStr & ",[B_勤怠F].[残業時間] AS [残業時間]"
	xStr = xStr & ",[B_勤怠F].[早出時間] AS [早出時間]"
	'人件費…月給人件費考慮
	xStr = xStr & ",CASE WHEN ISNULL(WK_勤務区分_企業別.[種別], WK_勤務区分_共通.[種別]) = 1"
	xStr = xStr & " THEN (CASE [給与区分] WHEN 0 THEN [B_勤怠ｻﾌﾞF].[月給人件費] ELSE 0 END)"
	xStr = xStr & " ELSE "
	xStr = xStr & "(CASE WHEN ISNULL([B_勤怠F].[実労働時間], 0) = 0"
	xStr = xStr & " THEN 0"
	xStr = xStr & " ELSE (CASE [給与区分] WHEN 0 THEN [B_勤怠ｻﾌﾞF].[月給人件費] ELSE [人件費] END)"
	xStr = xStr & " END)"
	xStr = xStr & " END AS [人件費]"
	If apstrLogonComType = CON_HONBU Then
		xStr = xStr & ",1 AS [人件費表示ﾌﾗｸﾞ]"
	Else
		xStr = xStr & ",CASE [M_社員].[給与区分]"
		xStr = xStr & " WHEN 0 THEN [M_勤怠基本].[人件費表示月給者]"
		xStr = xStr & " WHEN 1 THEN [M_勤怠基本].[人件費表示日給者]"
		xStr = xStr & " WHEN 2 THEN [M_勤怠基本].[人件費表示時給者]"
		xStr = xStr & " ELSE 0 END AS [人件費表示ﾌﾗｸﾞ]"
	End If
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ1] AS [ｶｳﾝﾄ1]"
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ2] AS [ｶｳﾝﾄ2]"
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ3] AS [ｶｳﾝﾄ3]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ1名称],'')='' THEN 'ｶｳﾝﾄ1' ELSE [M_勤怠基本].[ｶｳﾝﾄ1名称] END AS [ｶｳﾝﾄ1名称]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ2名称],'')='' THEN 'ｶｳﾝﾄ2' ELSE [M_勤怠基本].[ｶｳﾝﾄ2名称] END AS [ｶｳﾝﾄ2名称]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ3名称],'')='' THEN 'ｶｳﾝﾄ3' ELSE [M_勤怠基本].[ｶｳﾝﾄ3名称] END AS [ｶｳﾝﾄ3名称]"
	xStr = xStr & ",'  :  ' AS [応援開始時間]"
	xStr = xStr & ",'  :  ' AS [応援終了時間]"
	xStr = xStr & ",[M_部署].[部署CD] AS [部署CD]"
	xStr = xStr & ",[M_部署].[部署名称] AS [部署名称]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分CD], 0) AS [管理区分CD]"
	xStr = xStr & ",ISNULL(TMP管理区分1.[管理区分名称], '') AS [管理区分名称]"
	xStr = xStr & ",CASE WHEN ISNULL(WK_勤務区分_企業別.[種別], WK_勤務区分_共通.[種別]) = 0"
	xStr = xStr & " THEN (CASE WHEN [B_勤怠F].[実労働時間] = 0 THEN '*' ELSE '' END)"
	xStr = xStr & " ELSE (CASE WHEN [B_勤怠F].[実労働時間]<> 0 THEN '*' ELSE '' END)"
	xStr = xStr & " END AS [ｴﾗｰ]"
	xStr = xStr & ",[B_勤怠修正F].[修正ﾌﾗｸﾞ] AS [修正ﾌﾗｸﾞ]"
	xStr = xStr & ",[B_勤怠修正F].[打刻なしﾌﾗｸﾞ] AS [打刻なしﾌﾗｸﾞ]"
	xStr = xStr & ",[B_勤怠ｻﾌﾞF].[交通費] + ISNULL(応援集計.[応援交通費],0) AS [交通費]"
	xStr = xStr & ",[B_勤怠F].[打刻出勤時間] AS [打刻出勤時間]"
	xStr = xStr & ",[B_勤怠F].[打刻退勤時間] AS [打刻退勤時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩1開始時間] AS [打刻休憩1開始時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩1終了時間] AS [打刻休憩1終了時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩2開始時間] AS [打刻休憩2開始時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩2終了時間] AS [打刻休憩2終了時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩3開始時間] AS [打刻休憩3開始時間]"
	xStr = xStr & ",[B_勤怠F].[打刻休憩3終了時間] AS [打刻休憩3終了時間]"
	xStr = xStr & ",[M_勤怠基本].[金額計算端数]"
	xStr = xStr & ",ISNULL(WK_勤務区分_企業別.[種別], WK_勤務区分_共通.[種別])"
	xStr = xStr & ",CASE WHEN [M_勤怠基本].[部署管理単位]=1 THEN ISNULL([M_店舗部署設定].[部署表示順],9999) ELSE 0 END AS [部署表示順]"
	xStr = xStr & ",[M_勤怠基本].[時間表示方法]"
	xStr = xStr & " FROM [B_勤怠F]"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "   ON [M_社員].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_社員].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	If vintHyojiShozoku = 1 Then
		xStr = xStr & "   ON [M_店舗].[企業CD] = [B_勤怠F].[企業CD]"
		xStr = xStr & "  AND [M_店舗].[店舗CD] = [B_勤怠F].[店舗CD]"
	Else
		xStr = xStr & "   ON [M_店舗].[企業CD] = [M_社員].[企業CD]"
		xStr = xStr & "  AND [M_店舗].[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] > CONVERT(VARCHAR,GETDATE(),111) THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
	End If
	xStr = xStr & " LEFT JOIN [M_部署]"
	If vintHyojiShozoku = 1 Then
		xStr = xStr & "   ON [M_部署].[企業CD] = [B_勤怠F].[企業CD]"
		xStr = xStr & "  AND [M_部署].[部署CD] = [B_勤怠F].[部署CD]"
	Else
		xStr = xStr & "   ON [M_部署].[企業CD] = [M_社員].[企業CD]"
		xStr = xStr & "  AND [M_部署].[部署CD] = CASE WHEN [M_社員].[新店舗開始日] > CONVERT(VARCHAR,GETDATE(),111) THEN [M_社員].[部署CD] ELSE [M_社員].[新部署CD] END"
	End If
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分1"
	xStr = xStr & "   ON TMP管理区分1.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分1.[管理区分CD] = [M_社員].[管理区分]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分2"
	xStr = xStr & "   ON TMP管理区分2.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分2.[管理区分CD] = [M_社員].[管理区分2]"
	xStr = xStr & " LEFT JOIN [M_管理区分] AS TMP管理区分3"
	xStr = xStr & "   ON TMP管理区分3.[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & "  AND TMP管理区分3.[管理区分CD] = [M_社員].[管理区分3]"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], [B_勤怠F].[企業CD])"
	xStr = xStr & " LEFT JOIN M_勤怠基本勤務区分設定 WK_勤務区分_共通"
	xStr = xStr & "   ON WK_勤務区分_共通.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & "  AND WK_勤務区分_共通.[企業CD] = 0"
	xStr = xStr & " LEFT JOIN VM_勤怠基本勤務区分設定 WK_勤務区分_企業別"
	xStr = xStr & "   ON WK_勤務区分_企業別.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & "  AND WK_勤務区分_企業別.[区分]   = ISNULL([B_勤怠F].[勤務区分], 2)"
	xStr = xStr & " LEFT JOIN [B_勤怠ｻﾌﾞF]"
	xStr = xStr & "   ON [B_勤怠ｻﾌﾞF].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [B_勤怠ｻﾌﾞF].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & "  AND [B_勤怠ｻﾌﾞF].[年月日] = [B_勤怠F].[年月日]"
	xStr = xStr & " LEFT JOIN ("
	xStr = xStr & " SELECT [企業CD],[社員CD],[年月日],SUM([人件費]) AS [応援人件費],SUM([応援交通費]) AS [応援交通費]"
	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " GROUP BY [企業CD],[社員CD],[年月日]"
	xStr = xStr & ") AS 応援集計"
	xStr = xStr & "   ON 応援集計.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND 応援集計.[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & "  AND 応援集計.[年月日] = [B_勤怠F].[年月日]"
	xStr = xStr & " LEFT JOIN [B_勤怠修正F]"
	xStr = xStr & "   ON [B_勤怠修正F].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [B_勤怠修正F].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & "  AND [B_勤怠修正F].[年月日] = [B_勤怠F].[年月日]"
	xStr = xStr & " LEFT JOIN [M_店舗部署設定]"
	xStr = xStr & "   ON [M_店舗部署設定].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & "  AND [M_店舗部署設定].[部署CD] = [B_勤怠F].[部署CD]"
	xStr = xStr & " " & vstrJoinSql
	'WHERE句
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & " SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD=[M_店舗].[企業CD]"
	xStr = xStr & "   AND TMP_店舗.店舗CD=[M_店舗].[店舗CD]"
	xStr = xStr & "   AND TMP_店舗.表示切替日 >= '" & vstrHeitenKitenDay & "'"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND TMP_店舗.企業CD = " & vstrKigyoCd
	End If
	If apblnIsTenpo Then
		xStr = xStr & " AND TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & ")"
	If vstrBushoCd <> "0" Then
        If InStr(1, vstrBushoCd, ",") = 0 Then
            xstrBushoCd = "'" & vstrBushoCd & "'"
        Else
            xarrBushoCd = Split(vstrBushoCd, ",")
            xstrBushoCd = "'" & xarrBushoCd(0) & "'"
            For xIdx = 1 To Ubound(xarrBushoCd)
                xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
            Next
        End If
		xStr = xStr & " AND RIGHT('00000000' + CAST([M_部署].[企業CD] AS VARCHAR), 8) + RIGHT('0000' + CAST([M_部署].[部署CD] AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
	End If
	Select Case vintKanriKbnType
	Case 0
		If vstrKanriKbn <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) IN (" & vstrKanriKbn & ")"
			xStr = xStr & ")"
		End If
	Case 1
		If vstrKanriKbn1 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn1
			xStr = xStr & ")"
		End If
		If vstrKanriKbn2 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn2
			xStr = xStr & ")"
		End If
		If vstrKanriKbn3 <> "0" Then
			xStr = xStr & " AND (RIGHT('00' + CAST(TMP管理区分1.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分2.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & "  OR  RIGHT('00' + CAST(TMP管理区分3.[管理区分CD] AS VARCHAR), 2) = " & vstrKanriKbn3
			xStr = xStr & ")"
		End If
	End Select
	Select Case vintShainKbn
	Case 0
		xStr = xStr & " AND [M_社員].[社員区分] = 0"
	Case 1
		xStr = xStr & " AND [M_社員].[社員区分] <> 0"
	End Select
	If vstrShainCd <> "" Then
		xStr = xStr & " AND [B_勤怠F].[社員CD] = " & vstrShainCd
	End If
	If vblnIsGatsudo Then
		xStr = xStr & " AND CASE WHEN [M_社員].[社員区分] = 0"
		xStr = xStr & " THEN dbo.fn_GetGetsudo([B_勤怠F].[年月日], [M_勤怠基本].[締日], [M_勤怠基本].[月度ﾌﾗｸﾞ])"
		xStr = xStr & " ELSE dbo.fn_GetGetsudo([B_勤怠F].[年月日], [M_勤怠基本].[締日PA], [M_勤怠基本].[月度ﾌﾗｸﾞPA])"
		xStr = xStr & " END = '" & vstrKikanFrom & "'"
	Else
		xStr = xStr & " AND [B_勤怠F].[年月日] BETWEEN '" & vstrKikanFrom & "' AND '" & vstrKikanTo & "'"
	End If
	If vblnIsWarning Then
		xStr = xStr & " AND EXISTS ("
		xStr = xStr & " SELECT * FROM [B_警告状態_勤怠]"
		xStr = xStr & " WHERE [B_警告状態_勤怠].[企業CD] = [B_勤怠F].[企業CD]"
		xStr = xStr & "   AND [B_警告状態_勤怠].[社員CD] = [B_勤怠F].[社員CD]"
		xStr = xStr & "   AND [B_警告状態_勤怠].[年月日] BETWEEN '" & vstrKikanFrom & "' AND '" & vstrKikanTo & "'"
		xStr = xStr & ")"
	End If
	Call asOutputDebugModeSqlLogTxt("afInsertKintaiDataList_Jyugyoin(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertKintaiDataList_Jyugyoin(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'データなし
		apstrMessage = MSG_INF007
		Exit Function
	End If
	
	afInsertKintaiDataList_Jyugyoin = True
	
End Function

Function afInsertWorkBlank_Jyugyoin(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrGatsudo)
'************************************************************************
'*	関数名			: Function afInsertWorkBlank_Jyugyoin
'*	機能概要		: 月度の空行作成（従業員別）
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vstrGatsudo     :月度(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.7.16 実績の店舗と所属の店舗が一致しない場合に公休日が表示されなくなる不具合対応 by 高木
'************************************************************************
Dim xlngKigyoCd
Dim xlngKigyoCdL
Dim xstrKigyoNmL
Dim xstrKigyoNmR
Dim xlngShainCd
Dim xstrShainNm
Dim xstrKikanFrom
Dim xstrKikanTo
Dim xstrKikan
Dim xintTenpoCd
Dim xstrTenpoNm
Dim xintShainKbn
Dim xstrShainKbnNm
Dim xintBushoCd
Dim xstrBushoNm
Dim xintKanriKbnCd
Dim xstrKanriKbnNm
Dim xstrTempDate
Dim xSqlYMD
Dim xRecCnt
Dim xintSyozokuTenpoCd
	
	afInsertWorkBlank_Jyugyoin = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " SVB_勤怠一覧表.企業CD"
	xStr = xStr & ",SVB_勤怠一覧表.企業名称L"
	xStr = xStr & ",ISNULL(CONVERT(varchar,SVB_勤怠一覧表.企業CDL),'null') AS 企業CDL"
	xStr = xStr & ",SVB_勤怠一覧表.企業名称R"
	xStr = xStr & ",SVB_勤怠一覧表.社員CD"
	xStr = xStr & ",SVB_勤怠一覧表.氏名"
	xStr = xStr & ",SVB_勤怠一覧表.期間"
	xStr = xStr & ",SVB_勤怠一覧表.店舗CD1"
	xStr = xStr & ",SVB_勤怠一覧表.店舗名称1"
	xStr = xStr & ",ISNULL(SVB_勤怠一覧表.社員区分,0) AS 社員区分"
	xStr = xStr & ",SVB_勤怠一覧表.社員区分名"
	xStr = xStr & ",SVB_勤怠一覧表.部署CD"
	xStr = xStr & ",SVB_勤怠一覧表.部署名称"
	xStr = xStr & ",SVB_勤怠一覧表.管理区分CD"
	xStr = xStr & ",SVB_勤怠一覧表.管理区分名称"
	xStr = xStr & ",SVB_勤怠一覧表.年月日"
	xStr = xStr & ",CASE WHEN SVB_勤怠一覧表.年月日 < M_社員.新店舗開始日 THEN M_社員.店舗CD ELSE M_社員.新店舗CD END 年月日時点の所属店舗CD"
	xStr = xStr & " FROM SVB_勤怠一覧表"
	xStr = xStr & " LEFT JOIN M_社員"
	xStr = xStr & "   ON SVB_勤怠一覧表.企業CD = M_社員.企業CD"
	xStr = xStr & "  AND SVB_勤怠一覧表.社員CD = M_社員.社員CD"
	xStr = xStr & " WHERE SVB_勤怠一覧表.SESSIONID = '" & vstrSessionId & "'"
	xStr = xStr & "   AND SVB_勤怠一覧表.作成日時 = '" & vstrCreateDate & "'"
	xStr = xStr & "   AND SVB_勤怠一覧表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " SVB_勤怠一覧表.企業CD"
	xStr = xStr & ",SVB_勤怠一覧表.店舗CD1"
	xStr = xStr & ",SVB_勤怠一覧表.社員CD"
	xStr = xStr & ",SVB_勤怠一覧表.年月日"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkBlank_Jyugyoin(report_Control.asp)", xStr)
	
	objRs.Open xStr, objConn
	
	'変数に格納
	xlngKigyoCd		 = objRs("企業CD")
	xlngKigyoCdL	 = objRs("企業CDL")
	xstrKigyoNmL	 = objRs("企業名称L")
	xstrKigyoNmR	 = objRs("企業名称R")
	xlngShainCd		 = objRs("社員CD")
	xstrShainNm		 = objRs("氏名")
	xstrKikanFrom	 = cDate(left(objRs("期間"),10))
	xstrKikanTo		 = cDate(mid(objRs("期間"),11,10))
	xstrKikan		 = xstrKikanFrom & xstrKikanTo
	xintTenpoCd		 = objRs("店舗CD1")
	xstrTenpoNm		 = objRs("店舗名称1")
	xintShainKbn	 = objRs("社員区分")
	xstrShainKbnNm	 = objRs("社員区分名")
	xintBushoCd		 = objRs("部署CD")
	xstrBushoNm		 = objRs("部署名称")
	xintKanriKbnCd	 = objRs("管理区分CD")
	xstrKanriKbnNm	 = objRs("管理区分名称")
	xstrTempDate	 = xstrKikanFrom
	xintSyozokuTenpoCd = objRs("年月日時点の所属店舗CD")
	
	Do Until objRs.EOF
		'企業or店舗or社員ブレイク
		If  CStr(xlngKigyoCd) <> CStr(objRs("企業CD")) OR _
			CStr(xintTenpoCd) <> CStr(objRs("店舗CD1")) OR _
			CStr(xlngShainCd) <> CStr(objRs("社員CD")) Then
			
			Do Until Format(xstrTempDate,"yyyymmdd") > Format(xstrKikanTo,"yyyymmdd")
				If xSqlYMD = "" Then
					xSqlYMD = "SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
				Else
					xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
				End If
				'1日加算
				xstrTempDate = DateAdd("d",1,xstrTempDate)
			Loop
			
			'空行一括作成
			If Not afInsertWorkBlank_ALL(vstrSessionId, vstrCreateDate, xlngKigyoCd, xlngKigyoCdL, xstrKigyoNmL, xstrKigyoNmR, xlngShainCd, xstrShainNm, vstrGatsudo, xstrKikan, xintTenpoCd, xstrTenpoNm, xintShainKbn, xstrShainKbnNm, xintBushoCd, xstrBushoNm, xintKanriKbnCd, xstrKanriKbnNm, xSqlYMD, xintSyozokuTenpoCd) Then
				Exit Function
			End If
			
			'変数に格納
			xlngKigyoCd		 = objRs("企業CD")
			xlngKigyoCdL	 = objRs("企業CDL")
			xstrKigyoNmL	 = objRs("企業名称L")
			xstrKigyoNmR	 = objRs("企業名称R")
			xlngShainCd		 = objRs("社員CD")
			xstrShainNm		 = objRs("氏名")
			xstrKikanFrom	 = cDate(left(objRs("期間"),10))
			xstrKikanTo		 = cDate(mid(objRs("期間"),11,10))
			xstrKikan		 = xstrKikanFrom & xstrKikanTo
			xintTenpoCd		 = objRs("店舗CD1")
			xstrTenpoNm		 = objRs("店舗名称1")
			xintShainKbn	 = objRs("社員区分")
			xstrShainKbnNm	 = objRs("社員区分名")
			xintBushoCd		 = objRs("部署CD")
			xstrBushoNm		 = objRs("部署名称")
			xintKanriKbnCd	 = objRs("管理区分CD")
			xstrKanriKbnNm	 = objRs("管理区分名称")
			xstrTempDate	 = xstrKikanFrom
			xSqlYMD=""
			xintSyozokuTenpoCd = objRs("年月日時点の所属店舗CD")
		End If
			
		'日付ブレイク
		Do Until Format(xstrTempDate,"yyyymmdd") >= Format(objRs("年月日"),"yyyymmdd")
			If xSqlYMD = "" Then
				xSqlYMD = "SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
			Else
				xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
			End If
			'1日加算
			xstrTempDate = DateAdd("d",1,xstrTempDate)
		Loop
		'1日加算
		xstrTempDate = DateAdd("d",1,xstrTempDate)
		
		objRs.MoveNext
	Loop
	'終了処理
	Do Until Format(xstrTempDate,"yyyymmdd") > Format(xstrKikanTo,"yyyymmdd")
		If xSqlYMD = "" Then
			xSqlYMD = "SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
		Else
			xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
		End If
		'1日加算
		xstrTempDate = DateAdd("d",1,xstrTempDate)
	Loop
	'空行一括作成
	If Not afInsertWorkBlank_ALL(vstrSessionId, vstrCreateDate, xlngKigyoCd, xlngKigyoCdL, xstrKigyoNmL, xstrKigyoNmR, xlngShainCd, xstrShainNm, vstrGatsudo, xstrKikan, xintTenpoCd, xstrTenpoNm, xintShainKbn, xstrShainKbnNm, xintBushoCd, xstrBushoNm, xintKanriKbnCd, xstrKanriKbnNm, xSqlYMD, xintSyozokuTenpoCd) Then
		Exit Function
	End If
	
	objRs.Close
	
	afInsertWorkBlank_Jyugyoin = True
	
End Function

Function afInsertWorkBlank_ALL(ByVal vstrSessionId, ByVal vstrCreateDate, _
							   ByVal vlngKigyoCd, ByVal vlngKigyoCdL, ByVal vstrKigyoNmL, ByVal vstrKigyoNmR, ByVal vlngShainCd, ByVal vstrShainNm, ByVal vstrGatsudo, ByVal vstrKikan, _
							   ByVal vintTenpoCd, ByVal vstrTenpoNm, ByVal vintShainKbn, ByVal vstrShainKbnNm, ByVal vintBushoCd, ByVal vstrBushoNm, ByVal vintKanriKbnCd, ByVal vstrKanriKbnNm, _
							   ByVal vSqlYMD, ByVal vintSyozokuTenpoCd)
'************************************************************************
'*	関数名			: Function afInsertWorkBlank_ALL
'*	機能概要		: ワーク作成（空行）
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vlngKigyoCd     :企業CD(IN)
'*					: ByVal vlngKigyoCdL    :企業CDL(IN)
'*					: ByVal vstrKigyoNmL    :企業名称L(IN)
'*					: ByVal vstrKigyoNmR    :企業名称R(IN)
'*					: ByVal vlngShainCd     :社員CD(IN)
'*					: ByVal vstrShainNm     :氏名(IN)
'*					: ByVal vstrGatsudo     :月度(IN)
'*					: ByVal vstrKikan       :期間(IN)
'*					: ByVal vintTenpoCd     :店舗CD1(IN)
'*					: ByVal vstrTenpoNm     :店舗名称1(IN)
'*					: ByVal vintShainKbn    :社員区分(IN)
'*					: ByVal vstrShainKbnNm  :社員区分名(IN)
'*					: ByVal vintBushoCd     :部署CD(IN)
'*					: ByVal vstrBushoNm     :部署名称(IN)
'*					: ByVal vintKanriKbnCd  :管理区分CD(IN)
'*					: ByVal vstrKanriKbnNm  :管理区分名称(IN)
'*					: ByVal vSqlYMD         :空行登録対象の日付抽出用SQL(IN)
'*					: ByVal vintSyozokuTenpoCd  :年月日時点の所属店舗CD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.7.16 実績の店舗と所属の店舗が一致しない場合に公休日が表示されなくなる不具合対応 by 高木
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xRecCnt
	
	afInsertWorkBlank_ALL = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	If vSqlYMD = "" Then
		afInsertWorkBlank_ALL = True
		Exit Function
	End If
	
	'--------------------------------------------------------------------
	'ワークに空行(公休)を挿入
	'--------------------------------------------------------------------
	xStr = "INSERT INTO [SVB_勤怠一覧表]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[企業名称R]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[氏名]"
	xStr = xStr & ",[月度]"
	xStr = xStr & ",[期間]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[曜日区分]"
	xStr = xStr & ",[曜日]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[店舗CD1]"
	xStr = xStr & ",[店舗名称1]"
	xStr = xStr & ",[店舗CD2]"
	xStr = xStr & ",[店舗名称2]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[社員区分名]"
	xStr = xStr & ",[出勤区分]"
	xStr = xStr & ",[出勤区分名]"
	xStr = xStr & ",[人件費表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[ｶｳﾝﾄ1名称]"
	xStr = xStr & ",[ｶｳﾝﾄ2名称]"
	xStr = xStr & ",[ｶｳﾝﾄ3名称]"
	xStr = xStr & ",[応援開始時間]"
	xStr = xStr & ",[応援終了時間]"
	xStr = xStr & ",[部署CD]"
	xStr = xStr & ",[部署名称]"
	xStr = xStr & ",[管理区分CD]"
	xStr = xStr & ",[管理区分名称]"
	xStr = xStr & ",[時間表示方法]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & apstrServerName & "' AS [ｻｰﾊﾞｰ名]"
	xStr = xStr & "," & vlngKigyoCd & " AS [企業CD]"
	xStr = xStr & "," & vlngKigyoCdL & " AS [企業CDL]"
	xStr = xStr & ",'" & vstrKigyoNmL & "' AS [企業名称L]"
	xStr = xStr & ",'" & vstrKigyoNmR & "' AS [企業名称R]"
	xStr = xStr & "," & vlngShainCd & " AS [社員CD]"
	xStr = xStr & ",'" & vstrShainNm & "' AS [氏名]"
	xStr = xStr & ",'" & vstrGatsudo & "' AS [月度]"
	xStr = xStr & ",'" & vstrKikan & "' AS [期間]"
	xStr = xStr & ",WK空行年月日.年月日 AS [年月日]"
	xStr = xStr & ",DATEPART(WEEKDAY,WK空行年月日.年月日) AS [曜日区分]"
	xStr = xStr & ",LEFT(DATENAME(WEEKDAY,WK空行年月日.年月日),1) AS [曜日]"
	xStr = xStr & ",0 AS [応援ﾌﾗｸﾞ]"
	xStr = xStr & "," & vintTenpoCd & " AS [店舗CD1]"
	xStr = xStr & ",'" & vstrTenpoNm & "' AS [店舗名称1]"
	xStr = xStr & ",0 AS [店舗CD2]"
	xStr = xStr & ",'' AS [店舗名称2]"
	xStr = xStr & "," & vintShainKbn & " AS [社員区分]"
	xStr = xStr & ",'" & vstrShainKbnNm & "' AS [社員区分名]"
	xStr = xStr & ",2 AS [出勤区分]"
	xStr = xStr & ",'公休' AS [出勤区分名]"
	If apstrLogonComType = CON_HONBU Then
		xStr = xStr & ",1 AS [人件費表示ﾌﾗｸﾞ]"
	Else
		xStr = xStr & ",CASE [M_社員].[給与区分]"
		xStr = xStr & " WHEN 0 THEN [M_勤怠基本].[人件費表示月給者]"
		xStr = xStr & " WHEN 1 THEN [M_勤怠基本].[人件費表示日給者]"
		xStr = xStr & " WHEN 2 THEN [M_勤怠基本].[人件費表示時給者]"
		xStr = xStr & " ELSE 0 END AS [人件費表示ﾌﾗｸﾞ]"
	End If
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ1名称],'')='' THEN 'ｶｳﾝﾄ1' ELSE [M_勤怠基本].[ｶｳﾝﾄ1名称] END AS [ｶｳﾝﾄ1名称]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ2名称],'')='' THEN 'ｶｳﾝﾄ2' ELSE [M_勤怠基本].[ｶｳﾝﾄ2名称] END AS [ｶｳﾝﾄ2名称]"
	xStr = xStr & ",CASE WHEN ISNULL([M_勤怠基本].[ｶｳﾝﾄ3名称],'')='' THEN 'ｶｳﾝﾄ3' ELSE [M_勤怠基本].[ｶｳﾝﾄ3名称] END AS [ｶｳﾝﾄ3名称]"
	xStr = xStr & ",'  :  ' AS [応援開始時間]"
	xStr = xStr & ",'  :  ' AS [応援終了時間]"
	xStr = xStr & "," & vintBushoCd & " AS [部署CD]"
	xStr = xStr & ",'" & vstrBushoNm & "' AS [部署名称]"
	xStr = xStr & "," & vintKanriKbnCd & " AS [管理区分CD]"
	xStr = xStr & ",'" & vstrKanriKbnNm & "' AS [管理区分名称]"
	xStr = xStr & ",[M_勤怠基本].[時間表示方法]"
	xStr = xStr & " FROM (" & vSqlYMD & ") AS WK空行年月日"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "   ON [M_社員].[企業CD] = " & vlngKigyoCd
	xStr = xStr & "  AND [M_社員].[社員CD] = " & vlngShainCd
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "   ON [M_店舗].[企業CD] = " & vlngKigyoCd
	xStr = xStr & "  AND [M_店舗].[店舗CD] = " & vintTenpoCd
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], " & vlngKigyoCd & ")"
	If CLng(vintTenpoCd) = CLng(vintSyozokuTenpoCd) Then
        '※実績の店舗と所属の店舗が一致しない場合、対象月度期間内で所属店舗が変わっていてもそれぞれの店舗でFrom～Toで空白行を作成する
    	xStr = xStr & " WHERE [M_店舗].[店舗CD] = CASE WHEN WK空行年月日.年月日 < [M_社員].[新店舗開始日] THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
	End If
    Call asOutputDebugModeSqlLogTxt("afInsertWorkBlank_ALL(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkBlank_ALL(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkBlank_ALL = True
	
End Function

Function afCreateShuseiData(ByVal vstrSessionId, ByVal vstrCreateDate)
'************************************************************************
'*	関数名			: Function asCreateShuseiData
'*	機能概要		: 修正データ作成(B_勤怠修正Fがない場合、自動作成)
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xRoundKbn(1, 7)	'丸め区分((0,*):丸め単位 (1,*):丸め区分[0:切上,1:切捨])
Dim xMarume
Dim xShuseiFlg
Dim xDakokuNashiFlg
Dim xRecCnt
Dim xIdx
Dim xIdx2
	
	afCreateShuseiData = False
	
	'SQL文
	xStr = "SELECT B_勤怠F.企業CD,B_勤怠F.社員CD,B_勤怠F.年月日 "
	xStr = xStr & " ,B_勤怠F.打刻出勤時間,B_勤怠F.打刻退勤時間"
	xStr = xStr & " ,B_勤怠F.打刻休憩1開始時間,B_勤怠F.打刻休憩1終了時間"
	xStr = xStr & " ,B_勤怠F.打刻休憩2開始時間,B_勤怠F.打刻休憩2終了時間"
	xStr = xStr & " ,B_勤怠F.打刻休憩3開始時間,B_勤怠F.打刻休憩3終了時間"
	xStr = xStr & " ,B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	xStr = xStr & " ,B_勤怠F.休憩1開始時間,B_勤怠F.休憩1終了時間"
	xStr = xStr & " ,B_勤怠F.休憩2開始時間,B_勤怠F.休憩2終了時間"
	xStr = xStr & " ,B_勤怠F.休憩3開始時間,B_勤怠F.休憩3終了時間"
	xStr = xStr & " ,[M_勤怠基本].出勤時間,[M_勤怠基本].休憩時間"
	xStr = xStr & " FROM SVB_勤怠一覧表"
	xStr = xStr & " INNER JOIN B_勤怠F"
	xStr = xStr & "   ON SVB_勤怠一覧表.企業CD = B_勤怠F.企業CD"
	xStr = xStr & "  AND SVB_勤怠一覧表.社員CD = B_勤怠F.社員CD"
	xStr = xStr & "  AND SVB_勤怠一覧表.年月日 = B_勤怠F.年月日"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & "   ON [M_店舗].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_店舗].[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], [SVB_勤怠一覧表].[企業CD])"
	xStr = xStr & " WHERE SVB_勤怠一覧表.SESSIONID = '" & vstrSessionId & "'"
	xStr = xStr & "   AND SVB_勤怠一覧表.作成日時 = '" & vstrCreateDate & "'"
	xStr = xStr & "   AND SVB_勤怠一覧表.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xStr = xStr & "   AND SVB_勤怠一覧表.修正ﾌﾗｸﾞ IS NULL"
	Call asOutputDebugModeSqlLogTxt("afCreateShuseiData(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKanriKbnName(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 to UBound(xListTbl, 2)
			'入力データを配列にセット
			xRoundKbn(0, 0) = CLng(xListTbl(19, xIdx))  '出勤
			xRoundKbn(1, 0) = 0                          '切上げ
			xRoundKbn(0, 1) = CLng(xListTbl(19, xIdx))  '退勤
			xRoundKbn(1, 1) = 1                          '切捨て
			xRoundKbn(0, 2) = CLng(xListTbl(20, xIdx))  '休憩1開始
			xRoundKbn(1, 2) = 1                          '切捨て
			xRoundKbn(0, 3) = CLng(xListTbl(20, xIdx))  '休憩1終了
			xRoundKbn(1, 3) = 0                          '切上げ
			xRoundKbn(0, 4) = CLng(xListTbl(20, xIdx))  '休憩2開始
			xRoundKbn(1, 4) = 1                          '切捨て
			xRoundKbn(0, 5) = CLng(xListTbl(20, xIdx))  '休憩2終了
			xRoundKbn(1, 5) = 0                          '切上げ	
			xRoundKbn(0, 6) = CLng(xListTbl(20, xIdx))  '休憩3開始
			xRoundKbn(1, 6) = 1                          '切捨て
			xRoundKbn(0, 7) = CLng(xListTbl(20, xIdx))  '休憩3終了
			xRoundKbn(1, 7) = 0                          '切上げ
			
			xShuseiFlg = 0
			xDakokuNashiFlg = 0
			For xIdx2 = 0 To 7
				If Not(IsNull(xListTbl(xIdx2+3,xIdx)) Or xListTbl(xIdx2+3,xIdx) = "") Then
					'打刻時間の丸め処理
					xMarume = cfRoundTime(Right(xListTbl(xIdx2+3,xIdx),5), xRoundKbn(0, xIdx2), xRoundKbn(1, xIdx2))
					'打刻時間と入力時間のチェック処理
					Call cfChangeTime(xMarume, xListTbl(xIdx2+11,xIdx),xShuseiFlg,xDakokuNashiFlg)
				End If
			Next
			
			'更新ﾃﾞｰﾀを登録
			If Not (afInsertKintaiShusei(xListTbl(0,xIdx), xListTbl(1,xIdx), xListTbl(2,xIdx), xShuseiFlg, xDakokuNashiFlg)) Then
				Exit Function
			End If
		next
	End Select
	
	'WKに修正ﾌﾗｸﾞ,打刻なしﾌﾗｸﾞを反映
	If xListCnt>0 Then
		If Not (afUpdateShuseiFlgDakokuNashiFlg(vstrSessionId, vstrCreateDate)) Then
			Exit Function
		End If
	End If
	
	afCreateShuseiData = True
	
End Function

Function afInsertKintaiShusei(ByVal vstrKigyoCd, ByVal vstrShainCd, ByVal vstrNengappi, ByVal vintShuseiFlg, ByVal vintDakokuNashiFlg)
'************************************************************************
'*	関数名			: Function afInsertKintaiShusei
'*	機能概要		: 勤怠修正データ登録
'*	引数			: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrShainCd       :社員CD(IN)
'*					: ByVal vstrNengappi      :年月日(IN)
'*					: ByVal vintShuseiFlg     :修正ﾌﾗｸﾞ
'*					: ByVal vintDakokuNashiFlg:打刻なしﾌﾗｸﾞ
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertKintaiShusei = True
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [B_勤怠修正F]"
	xStr = xStr & "(企業CD"
	xStr = xStr & ",社員CD"
	xStr = xStr & ",年月日"
	xStr = xStr & ",修正ﾌﾗｸﾞ"
	xStr = xStr & ",打刻なしﾌﾗｸﾞ"
	xStr = xStr & ",ﾕｰｻﾞID"
	xStr = xStr & ",更新日付"
	xStr = xStr & ")"
	xStr = xStr & " VALUES "
	xStr = xStr & "(" & vstrKigyoCd					'<企業CD, numeric(8,0),>
	xStr = xStr & "," & vstrShainCd					'<社員CD, numeric(8,0),>
	xStr = xStr & ",'" & vstrNengappi & "'"			'<年月日, varchar(10),>
	xStr = xStr & "," & vintShuseiFlg				'<修正ﾌﾗｸﾞ, numeric(1,0),>
	xStr = xStr & "," & vintDakokuNashiFlg			'<打刻なしﾌﾗｸﾞ, numeric(1,0),>
	xStr = xStr & ",'" & apstrLogonUserId & "'"		'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDatetime & "')"		'<更新日付, varchar(19),>
	Call asOutputDebugModeSqlLogTxt("afInsertKintaiShusei(report_Control.asp)", xStr)
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertKintaiShusei(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertKintaiShusei = True
	
End Function

Function afUpdateShuseiFlgDakokuNashiFlg(ByVal vstrSessionId, ByVal vstrCreateDate)
'************************************************************************
'*	関数名			: Function afUpdateShuseiFlgDakokuNashiFlg
'*	機能概要		: SVB_勤怠一覧表に修正ﾌﾗｸﾞ,打刻なしﾌﾗｸﾞを反映
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateShuseiFlgDakokuNashiFlg = True
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [SVB_勤怠一覧表] SET"
	xStr = xStr & " 修正ﾌﾗｸﾞ = [B_勤怠修正F].[修正ﾌﾗｸﾞ]"
	xStr = xStr & ",打刻なしﾌﾗｸﾞ = [B_勤怠修正F].[打刻なしﾌﾗｸﾞ]"
	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	xStr = xStr & " LEFT JOIN [B_勤怠修正F]"
	xStr = xStr & "  ON [SVB_勤怠一覧表].企業CD = [B_勤怠修正F].企業CD"
	xStr = xStr & " AND [SVB_勤怠一覧表].社員CD = [B_勤怠修正F].社員CD"
	xStr = xStr & " AND [SVB_勤怠一覧表].年月日 = [B_勤怠修正F].年月日"
	xStr = xStr & " WHERE [SVB_勤怠一覧表].SESSIONID = '" & vstrSessionId & "'"
	xStr = xStr & " AND [SVB_勤怠一覧表].作成日時 = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [SVB_勤怠一覧表].ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xStr = xStr & " AND [SVB_勤怠一覧表].修正ﾌﾗｸﾞ IS NULL"
	Call asOutputDebugModeSqlLogTxt("afUpdateShuseiFlgDakokuNashiFlg(report_Control.asp)", xStr)
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateShuseiFlgDakokuNashiFlg(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateShuseiFlgDakokuNashiFlg = True
	
End Function

Function afInsertWorkLogic_Warning(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vblnIsGatsudo, ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrHeitenKitenDay, _
									ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vintHyojiShozoku, _
									ByVal vintKanriKbnType, ByVal vstrKanriKbn, ByVal vstrKanriKbn1, ByVal vstrKanriKbn2, ByVal vstrKanriKbn3, _
									ByVal vstrShainCd, ByVal vintShainKbn, ByVal vintDakokuSaiHyoji)
'************************************************************************
'*	関数名			: Function afInsertWorkLogic_Warning
'*	機能概要		: ワーク作成ロジック（警告者）
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vblnIsGatsudo     :月度の場合True(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrBushoCd       :部署CDのリスト(IN)
'*					: ByVal vintHyojiShozoku  :表示所属(0:現所属、1:入力実績)(IN)
'*					: ByVal vintKanriKbnType  :管理区分条件(0:OR、1:AND)(IN)
'*					: ByVal vstrKanriKbn      :管理区分CDのリスト(IN)
'*					: ByVal vstrKanriKbn1     :管理区分CDの1(IN)
'*					: ByVal vstrKanriKbn2     :管理区分CDの2(IN)
'*					: ByVal vstrKanriKbn3     :管理区分CDの3(IN)
'*					: ByVal vstrShainCd       :社員CD(IN)
'*					: ByVal vintShainKbn      :社員区分(IN)
'*					: ByVal vintDakokuSaiHyoji:打刻差異表示(0:しない、1:する)(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM	
	
	
	afInsertWorkLogic_Warning = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonComType, "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM, False) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkLogic_Warning(report_default.asp):帳票表示設定取得エラー(" & err.Description & ")"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'B_勤怠Fから対象月度データを抽出しワークに挿入(警告ありの社員のみ)
	If Not(afInsertKintaiDataList_Jyugyoin(vstrSessionId, vstrCreateDate, vblnIsGatsudo, vstrKikanFrom, vstrKikanTo, vstrHeitenKitenDay, _
			vstrKigyoCd, vstrTenpoIndex, vstrBushoCd, vintHyojiShozoku, _
			vintKanriKbnType, vstrKanriKbn, vstrKanriKbn1, vstrKanriKbn2, vstrKanriKbn3, vstrShainCd, vintShainKbn, _
			xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM, True)) Then
		Exit Function
	End If
	
	'月度の空行作成
	If Not(afInsertWorkBlank_Jyugyoin(vstrSessionId, vstrCreateDate, cfIIf(vblnIsGatsudo, vstrKikanFrom, ""))) Then
		Exit Function
	End If
	
	'打刻差異表示："する"の場合、修正データの自動生成
	If vintDakokuSaiHyoji = 1 Then
		If Not(afCreateShuseiData(vstrSessionId, vstrCreateDate)) Then
			Exit Function
		End If
	End If
	
	'無警告行の抹消
	If Not(afDeleteKintaiDataList_NoWarning(vstrSessionId, vstrCreateDate)) Then
		Exit Function
	End If
	
	'明細3行区切りラインを出力するためのフラグのUPDATE
	If Not(afUpdateMeisai3KeisenFlg(vstrSessionId, vstrCreateDate, P_CON_SEARCH_JOKEN_KEIKOKUSHA , False, False)) Then
		Exit Function
	End If
	
	afInsertWorkLogic_Warning = True
	
End Function

Function afDeleteKintaiDataList_NoWarning(ByVal vstrSessionId, ByVal vstrCreateDate)
'************************************************************************
'*	関数名			: Function afDeleteKintaiDataList_NoWarning
'*	機能概要		: SVB_勤怠一覧表から無警告行を抹消
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteKintaiDataList_NoWarning = True
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [SVB_勤怠一覧表]"
	xStr = xStr & " WHERE [SVB_勤怠一覧表].SESSIONID = '" & vstrSessionId & "'"
	xStr = xStr & " AND [SVB_勤怠一覧表].作成日時 = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [SVB_勤怠一覧表].ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xStr = xStr & " AND NOT EXISTS"
	xStr = xStr & "(SELECT * FROM [SVB_勤怠一覧表] AS TMP"
	xStr = xStr & " WHERE TMP.[SESSIONID] = [SVB_勤怠一覧表].[SESSIONID]"
	xStr = xStr & " AND TMP.[作成日時] = [SVB_勤怠一覧表].[作成日時]"
	xStr = xStr & " AND TMP.[ｻｰﾊﾞｰ名] = [SVB_勤怠一覧表].[ｻｰﾊﾞｰ名]"
	xStr = xStr & " AND TMP.[企業CD] = [SVB_勤怠一覧表].[企業CD]"
	xStr = xStr & " AND TMP.[店舗CD1] = [SVB_勤怠一覧表].[店舗CD1]"
	xStr = xStr & " AND TMP.[社員CD] = [SVB_勤怠一覧表].[社員CD]"
	xStr = xStr & " AND EXISTS"
	xStr = xStr & "(SELECT * FROM [B_警告状態_勤怠]"
	xStr = xStr & " WHERE [B_警告状態_勤怠].[企業CD] = TMP.[企業CD]"
	xStr = xStr & " AND [B_警告状態_勤怠].[社員CD] = TMP.[社員CD]"
	xStr = xStr & " AND [B_警告状態_勤怠].[年月日] = TMP.[年月日]"
	xStr = xStr & ")"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afDeleteKintaiDataList_NoWarning(report_Control.asp)", xStr)
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteKintaiDataList_NoWarning(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteKintaiDataList_NoWarning = True
	
End Function

'************************************************************************
'*----- ワーク作成前提の関数
'************************************************************************

Function afGetTenpoNameDefault(ByVal vstrSessionId, ByVal vstrCreateDate, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTenpoNameDefault
'*	機能概要		: 店舗名初期値の取得処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByRef rValue：店舗名初期値(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
	
	afGetTenpoNameDefault = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 表示順"
	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	xStr = xStr & " INNER JOIN ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & "  ON TMP_店舗.企業CD = [SVB_勤怠一覧表].[企業CD]"
	xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠一覧表].[店舗CD1]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	If apblnIsTenpo Then
		xStr = xStr & " AND TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	End IF
	xStr = xStr & " ORDER BY"
	xStr = xStr & " TMP_店舗.表示順"
	Call asOutputDebugModeSqlLogTxt("afGetTenpoNameDefault(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTenpoNameDefault(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
		If rValue <> "" Then
			For xIdx = 0 To UBound(xListTbl, 2)
				If CStr(rValue) = CStr(xListTbl(0,xIdx)) Then
					afGetTenpoNameDefault = True
					Exit Function
				End If
			Next
		End If
		rValue = xListTbl(0, 0)
	End Select
	
	afGetTenpoNameDefault = True
	
End Function

Function afGetBushoNameDefault(ByVal vstrSessionId, ByVal vstrCreateDate, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetBushoNameDefault
'*	機能概要		: 部署名初期値の取得処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByRef rValue：部署名初期値(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetBushoNameDefault = False
	
	'SQL文
	xStr = "SELECT TOP 1"
	xStr = xStr & " RIGHT('0000' + CAST(部署CD AS VARCHAR), 4)"
	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " 部署CD"
	xStr = xStr & ",部署名称"
	Call asOutputDebugModeSqlLogTxt("afGetBushoNameDefault(report_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetBushoNameDefault(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetBushoNameDefault = True
	
End Function

Function afGetPageInfoList(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintReportType, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetPageInfoList
'*	機能概要		: ページ情報リストの取得処理
'*	引数			: ByVal vstrSessionId    :セッションID(IN)
'*					: ByVal vstrCreateDate   :作成日時(IN)
'*					: ByVal vintReportType   :帳票タイプ(1:日別、2:従業員別)(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetPageInfoList = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	If apblnIsTenpo Then
		xStr = xStr & " 0 AS 店舗INDEX"
	Else
		xStr = xStr & " TMP_店舗.表示順 AS 店舗INDEX"
	End IF
	xStr = xStr & cfIIf(vintReportType = 1, ",'' AS 社員CD", ",社員CD")
	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	If Not(apblnIsTenpo) Then
		xStr = xStr & " INNER JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") AS TMP_店舗"
		xStr = xStr & "  ON TMP_店舗.企業CD = [SVB_勤怠一覧表].[企業CD]"
		xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠一覧表].[店舗CD1]"
	End IF
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	If apblnIsTenpo Then
		If vintReportType = 1 Then
			xStr = xStr & " ORDER BY 社員CD"
		End IF
	Else
		xStr = xStr & " ORDER BY"
		xStr = xStr & " TMP_店舗.表示順"
		xStr = xStr & cfIIf(vintReportType = 1, "", ",社員CD")
	End IF
	Call asOutputDebugModeSqlLogTxt("afGetPageInfoList(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPageInfoList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetPageInfoList = True
	
End Function

Function afGetJyugyoinNameList(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetJyugyoinNameList
'*	機能概要		: 従業員リストの取得処理
'*	引数			: ByVal vstrSessionId    :セッションID(IN)
'*					: ByVal vstrCreateDate   :作成日時(IN)
'*					: ByVal vstrTenpoIndex   :店舗INDEX(IN)
'*					: ByVal vstrBushoCd      :部署CD(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xOwnerKigyoCd
	
	afGetJyugyoinNameList = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " [SVB_勤怠一覧表].[社員CD]"
	xStr = xStr & ",[SVB_勤怠一覧表].[氏名]"
	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	xStr = xStr & " INNER JOIN ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & "  ON TMP_店舗.企業CD = [SVB_勤怠一覧表].[企業CD]"
	xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠一覧表].[店舗CD1]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	If Not(apblnIsTenpo) Then
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	If vstrBushoCd <> "" And vstrBushoCd <> "0" Then
		xStr = xStr & " AND RIGHT('0000' + CAST([SVB_勤怠一覧表].部署CD AS VARCHAR), 4) = '" & vstrBushoCd & "'"
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [SVB_勤怠一覧表].[社員CD]"
	Call asOutputDebugModeSqlLogTxt("afGetJyugyoinNameList(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetJyugyoinNameList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetJyugyoinNameList = True
	
End Function

Function afGetMeisaiDataList_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintDakokuSaiHyoji, ByVal vintDakokuNashiHyoji, ByVal vblnOutTaniBusho, ByVal vblnOutTaniKanriKbn, _
                                 ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vintOuenFlag, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetMeisaiDataList_Day
'*	機能概要		: 明細データリストの取得処理（日別）
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vintDakokuSaiHyoji  :打刻差異表示(IN)
'*					: ByVal vintDakokuNashiHyoji:打刻なし表示(IN)
'*					: ByVal vblnOutTaniBusho    :出力単位_部署(IN)
'*					: ByVal vblnOutTaniKanriKbn :出力単位_管理区分(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrBushoCd         :部署CD(IN)
'*					: ByVal vintOuenFlag        :応援ﾌﾗｸﾞ(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetMeisaiDataList_Day = False
	
	'SQL文
	xStr = afGetMeisaiSelectSql_Day(vstrSessionId, vstrCreateDate, vintDakokuSaiHyoji, vintDakokuNashiHyoji, vblnOutTaniBusho, vblnOutTaniKanriKbn, vstrTenpoIndex, vstrBushoCd, vintOuenFlag, False)
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiDataList_Day(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiDataList_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMeisaiDataList_Day = True
	
End Function

Function afGetMeisaiDataList_Jyugyoin(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintDakokuSaiHyoji, ByVal vintDakokuNashiHyoji, ByVal vblnIsGatsudo, _
                                      ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vstrShainCd, ByVal vblnIsWarning, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetMeisaiDataList_Jyugyoin
'*	機能概要		: 明細データリストの取得処理（従業員別）
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vintDakokuSaiHyoji  :打刻差異表示(IN)
'*					: ByVal vintDakokuNashiHyoji:打刻なし表示(IN)
'*					: ByVal vblnIsGatsudo       :月度の場合True(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrBushoCd         :部署CDのリスト(IN)
'*					: ByVal vstrShainCd         :社員CD(IN)
'*					: ByVal vblnIsWarning       :警告者の場合True(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetMeisaiDataList_Jyugyoin = False
	
	'SQL文
	xStr = afGetMeisaiSelectSql_Jyugyoin(vstrSessionId, vstrCreateDate, vintDakokuSaiHyoji, vintDakokuNashiHyoji, vblnIsGatsudo, _
										 vstrTenpoIndex, vstrBushoCd, vstrShainCd, False, vblnIsWarning)
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiDataList_Jyugyoin(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiDataList_Jyugyoin(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMeisaiDataList_Jyugyoin = True
	
End Function

Function afGetReportSelectSql_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintDakokuSaiHyoji, ByVal vintDakokuNashiHyoji, ByVal vblnOutTaniBusho, ByVal vblnOutTaniKanriKbn, _
                                  ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByRef rReportSelectSql)
'************************************************************************
'*	関数名			: Function afGetReportSelectSql_Day
'*	機能概要		: ワーク抽出ＳＱＬ構築とデータの存在チェック処理（日別）
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vintDakokuSaiHyoji  :打刻差異表示(IN)
'*					: ByVal vintDakokuNashiHyoji:打刻なし表示(IN)
'*					: ByVal vblnOutTaniBusho    :出力単位_部署(IN)
'*					: ByVal vblnOutTaniKanriKbn :出力単位_管理区分(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrBushoCd         :部署CD(IN)
'*					: ByRef rReportSelectSql：ワーク抽出ＳＱＬ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetReportSelectSql_Day = False
	
	'印刷対象指定
	If Not(afUpdateForReport(vstrSessionId, vstrCreateDate, vstrTenpoIndex, vstrBushoCd, "")) Then
		Exit Function
	End If
	
	'SQL文
	xStr = afGetMeisaiSelectSql_Day(vstrSessionId, vstrCreateDate, vintDakokuSaiHyoji, vintDakokuNashiHyoji, vblnOutTaniBusho, vblnOutTaniKanriKbn, vstrTenpoIndex, vstrBushoCd, -1, True)
	Call asOutputDebugModeSqlLogTxt("afGetReportSelectSql_Day(report_Control.asp)", xStr)
	
	Select Case csIsReportDataExist(xStr, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetReportSelectSql_Day(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Function
	Case Else
		'SQL_SUCCESS
		rReportSelectSql = xStr
	End Select
	
	afGetReportSelectSql_Day = True
	
End Function

Function afGetReportSelectSql_Jyugyoin(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintDakokuSaiHyoji, ByVal vintDakokuNashiHyoji, ByVal vblnIsGatsudo, _
                                       ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vstrShainCd, ByRef rReportSelectSql)
'************************************************************************
'*	関数名			: Function afGetReportSelectSql_Jyugyoin
'*	機能概要		: ワーク抽出ＳＱＬ構築とデータの存在チェック処理（従業員別）
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vintDakokuSaiHyoji  :打刻差異表示(IN)
'*					: ByVal vintDakokuNashiHyoji:打刻なし表示(IN)
'*					: ByVal vblnIsGatsudo       :月度の場合True(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrBushoCd         :部署CD(IN)
'*					: ByVal vstrShainCd         :社員CD(IN)
'*					: ByRef rReportSelectSql：ワーク抽出ＳＱＬ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
	
	afGetReportSelectSql_Jyugyoin = False
	
	'印刷対象指定
	If Not(afUpdateForReport(vstrSessionId, vstrCreateDate, vstrTenpoIndex, vstrBushoCd, vstrShainCd)) Then
		Exit Function
	End If
	
	'SQL文
	xStr = afGetMeisaiSelectSql_Jyugyoin(vstrSessionId, vstrCreateDate, vintDakokuSaiHyoji, vintDakokuNashiHyoji, vblnIsGatsudo, _
										 vstrTenpoIndex, vstrBushoCd, vstrShainCd, True, False)
	Call asOutputDebugModeSqlLogTxt("afGetReportSelectSql_Jyugyoin(report_Control.asp)", xStr)
	
	Select Case csIsReportDataExist(xStr, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetReportSelectSql_Jyugyoin(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Function
	Case Else
		'SQL_SUCCESS
		rReportSelectSql = xStr
	End Select
	
	afGetReportSelectSql_Jyugyoin = True
	
End Function


Function afUpdateForReport(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vstrShainCd)
'************************************************************************
'*	関数名			: Function afUpdateForReport
'*	機能概要		: [SVB_勤怠一覧表].[帳票出力ﾌﾗｸﾞ]の更新
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrBushoCd         :部署CD(IN)
'*					: ByVal vstrShainCd         :社員CD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xRecCnt
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx
    	
	afUpdateForReport = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'まずリセット
	If (Not(apblnIsTenpo) And vstrTenpoIndex <> "0") Or (vstrBushoCd <> "" And vstrBushoCd <> "0") Or vstrShainCd <> "" Then
		'SQL文
		xStr = "UPDATE [SVB_勤怠一覧表] SET"
		xStr = xStr & " [帳票出力ﾌﾗｸﾞ] = 0"
		xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
		xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
		xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
		Call asOutputDebugModeSqlLogTxt("afUpdateForReport(report_Control.asp):Reset", xStr)
		
		'UPDATE実行
		objConn.execute xStr, xRecCnt
		
		If err<>0 Then
			'DBエラー発生時
			apstrMessage = MSG_ERR001
			apstrDetail = "afUpdateForReport(report_Control.asp):Reset:" & err.Description & "【SQL】" & xStr
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		End If
	End If
	
	
	'SQL文
	xStr = "UPDATE [SVB_勤怠一覧表] SET"
	xStr = xStr & " [帳票出力ﾌﾗｸﾞ] = 1"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	If Not(apblnIsTenpo) Then
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND EXISTS (SELECT * FROM ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
			xStr = xStr & ") AS TMP_店舗"
			xStr = xStr & " WHERE TMP_店舗.企業CD = [SVB_勤怠一覧表].[企業CD]"
			xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠一覧表].[店舗CD1]"
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
			xStr = xStr & ")"
		End IF
	End If
	If vstrBushoCd <> "" And vstrBushoCd <> "0" Then
        If InStr(1, vstrBushoCd, ",") = 0 Then
            xstrBushoCd = "'" & vstrBushoCd & "'"
        Else
            xarrBushoCd = Split(vstrBushoCd, ",")
            xstrBushoCd = "'" & xarrBushoCd(0) & "'"
            For xIdx = 1 To Ubound(xarrBushoCd)
                xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
            Next
        End If

		xStr = xStr & " AND RIGHT('00000000' + CAST([SVB_勤怠一覧表].[企業CD] AS VARCHAR), 8) + RIGHT('0000' + CAST([SVB_勤怠一覧表].部署CD AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
	End If
	If vstrShainCd <> "" Then
		xStr = xStr & " AND [SVB_勤怠一覧表].[社員CD] = " & vstrShainCd
	End If
	Call asOutputDebugModeSqlLogTxt("afUpdateForReport(report_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateForReport(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateForReport = True
	
End Function




Function afGetMeisaiSelectSql_Day(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintDakokuSaiHyoji, ByVal vintDakokuNashiHyoji, ByVal vblnOutTaniBusho, _
                                  ByVal vblnOutTaniKanriKbn, ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vintOuenFlag, ByVal vblnForPrint)
'************************************************************************
'*	関数名			: Function afGetMeisaiSelectSql_Day
'*	機能概要		: 日別用SQLの取得
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vintDakokuSaiHyoji  :打刻差異表示(IN)
'*					: ByVal vintDakokuNashiHyoji:打刻なし表示(IN)
'*					: ByVal vblnOutTaniBusho    :出力単位_部署(IN)
'*					: ByVal vblnOutTaniKanriKbn :出力単位_管理区分(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrBushoCd         :部署CD(IN)
'*					: ByVal vintOuenFlag        :応援ﾌﾗｸﾞ(IN)
'*	戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*	更新履歴		: Rev 15.8.5  帳票の罫線が正しく表示されない不具合対応 by 西野
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx


	xStr = "SELECT"
    If vblnForPrint Then
	    xStr = xStr & " *"
    Else
        xStr = xStr & afGetSVB_KintaiItiranHyo_AllKoumokuSelect()
	End If
	xStr = xStr & ",RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD1),4) AS 改ページキー"
	xStr = xStr & ",SUBSTRING(年月日,1,4)+'年'+ SUBSTRING(年月日,6,2)+'月'+SUBSTRING(年月日,9,2)+'日('+曜日+')' AS 対象日"
	xStr = xStr & "," & vintDakokuSaiHyoji & " AS 打刻差異表示"
	xStr = xStr & "," & vintDakokuNashiHyoji & " AS 打刻なし表示"
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[実労働時間]","実労働時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価1時間]","単価1時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価2時間]","単価2時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価3時間]","単価3時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価4時間]","単価4時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[休憩時間]","休憩時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[残業時間]","残業時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[早出時間]","早出時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援時間]","応援時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援単価1時間]","応援単価1時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援単価2時間]","応援単価2時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援単価3時間]","応援単価3時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援単価4時間]","応援単価4時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援残業時間]","応援残業時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[勤怠時間店舗計]","勤怠時間店舗計_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援入時間店舗計]","応援入時間店舗計_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[応援出時間店舗計]","応援出時間店舗計_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[実働時間店舗計]","実働時間店舗計_60進")
	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	If vblnForPrint Then
		xStr = xStr & " AND [帳票出力ﾌﾗｸﾞ] = 1"
	Else
		If Not(apblnIsTenpo) Then
			If vstrTenpoIndex <> "0" Then
				xStr = xStr & " AND EXISTS (SELECT * FROM ("
				xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
				xStr = xStr & ") AS TMP_店舗"
				xStr = xStr & " WHERE TMP_店舗.企業CD = [SVB_勤怠一覧表].[企業CD]"
				xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠一覧表].[店舗CD1]"
				xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
				xStr = xStr & ")"
			End IF
		End If


		If vstrBushoCd <> "" And vstrBushoCd <> "0" Then
            
            If InStr(1, vstrBushoCd, ",") = 0 Then
                xstrBushoCd = "'" & vstrBushoCd & "'"
            Else
                xarrBushoCd = Split(vstrBushoCd, ",")
                xstrBushoCd = "'" & xarrBushoCd(0) & "'"
                For xIdx = 1 To Ubound(xarrBushoCd)
                    xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
                Next
            End If

			xStr = xStr & " AND RIGHT('00000000' + CAST([SVB_勤怠一覧表].[企業CD] AS VARCHAR), 8) + RIGHT('0000' + CAST([SVB_勤怠一覧表].部署CD AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
		End If
		If vintOuenFlag >= 0 Then
			xStr = xStr & " AND [応援ﾌﾗｸﾞ] = " & vintOuenFlag
		End If
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " CASE WHEN [企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE [企業CD] END"
	xStr = xStr & ",[店舗CD1]"
	If vblnOutTaniBusho Then
		xStr = xStr & ",[部署表示順]"
		xStr = xStr & ",[部署CD]"
	End If
	If vblnOutTaniKanriKbn Then
		xStr = xStr & ",[管理区分CD]"
	End If
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[社員CD]"
    xStr = xStr & ",[店舗CD2]"
	xStr = xStr & ",[応援開始時間]"
	afGetMeisaiSelectSql_Day = xStr
	
End Function

Function afGetMeisaiSelectSql_Jyugyoin(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintDakokuSaiHyoji, ByVal vintDakokuNashiHyoji, ByVal vblnIsGatsudo, _
                                       ByVal vstrTenpoIndex, ByVal vstrBushoCd, ByVal vstrShainCd, ByVal vblnForPrint, ByVal vblnIsWarning)
'************************************************************************
'*	関数名			: Function afGetMeisaiSelectSql_Jyugyoin
'*	機能概要		: 従業員別用SQLの取得
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vintDakokuSaiHyoji  :打刻差異表示(IN)
'*					: ByVal vintDakokuNashiHyoji:打刻なし表示(IN)
'*					: ByVal vblnIsGatsudo       :月度の場合True(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrBushoCd         :部署CD(IN)
'*					: ByVal vstrShainCd         :社員CD(IN)
'*					: ByVal vblnForPrint        :帳票用の場合true(IN)
'*					: ByVal vblnIsWarning       :警告者の場合True(IN)
'*	戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xarrBushoCd
Dim xstrBushoCd
Dim xIdx 
    	
	xStr = "SELECT"
    If vblnForPrint Then
	    xStr = xStr & " SVB_勤怠一覧表.*"
    Else
        xStr = xStr & afGetSVB_KintaiItiranHyo_AllKoumokuSelect()
	End If
	xStr = xStr & ",RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD1),4)+RIGHT('0000000'+convert(varchar,社員CD),8) AS 改ページキー"
	If vblnIsGatsudo Then
		xStr = xStr & ",LEFT(月度,4)+'年'+SUBSTRING(月度,6,2)+'月度　　'"
		xStr = xStr & "+'['+LEFT(期間,4)+'年'+SUBSTRING(期間,6,2)+'月'+SUBSTRING(期間,9,2)+'日～'"
		xStr = xStr & "+SUBSTRING(期間,11,4)+'年'+SUBSTRING(期間,16,2)+'月'+SUBSTRING(期間,19,2)+'日]' AS 年月度"
	Else
		xStr = xStr & ",LEFT(期間,4)+'年'+SUBSTRING(期間,6,2)+'月'+SUBSTRING(期間,9,2)+'日～'"
		xStr = xStr & "+SUBSTRING(期間,11,4)+'年'+SUBSTRING(期間,16,2)+'月'+SUBSTRING(期間,19,2)+'日' AS 年月度"
	End If
	xStr = xStr & "," & vintDakokuSaiHyoji & " AS 打刻差異表示"
	xStr = xStr & "," & vintDakokuNashiHyoji & " AS 打刻なし表示"
	If Not(vblnForPrint) Then
		xStr = xStr & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [SVB_勤怠一覧表].[年月日])"
		xStr = xStr & " THEN 'colorHoliday'"
		xStr = xStr & " ELSE 'colorWeekday' + CAST(DATEPART(w, CAST([SVB_勤怠一覧表].[年月日] AS DATETIME)) AS VARCHAR)"
		xStr = xStr & " END AS cssclass"
	End If
	If vblnIsWarning Then
		xStr = xStr & ",CASE WHEN EXISTS "
		xStr = xStr & "(SELECT * FROM [B_警告状態_勤怠]"
		xStr = xStr & " WHERE [B_警告状態_勤怠].[企業CD] = [SVB_勤怠一覧表].[企業CD]"
		xStr = xStr & " AND [B_警告状態_勤怠].[社員CD] = [SVB_勤怠一覧表].[社員CD]"
		xStr = xStr & " AND [B_警告状態_勤怠].[年月日] = [SVB_勤怠一覧表].[年月日]"
		xStr = xStr & ") THEN '有' ELSE '' END AS 警告有無"
	End If
    '【曜日区分】0：平日、1：土曜、2：日曜・祝祭日
	xStr = xStr & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = SVB_勤怠一覧表.[年月日])"
	xStr = xStr & "      THEN '2'"
	xStr = xStr & "      WHEN CAST(DATEPART(w, CAST(SVB_勤怠一覧表.[年月日] AS DATETIME)) AS VARCHAR) = '1'"
	xStr = xStr & "      THEN '2'"
	xStr = xStr & "      WHEN CAST(DATEPART(w, CAST(SVB_勤怠一覧表.[年月日] AS DATETIME)) AS VARCHAR) = '7'"
	xStr = xStr & "      THEN '1'"
	xStr = xStr & "      ELSE '0'"
	xStr = xStr & " END AS 曜日区分"

	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[実労働時間]","実労働時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価1時間]","単価1時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価2時間]","単価2時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価3時間]","単価3時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[単価4時間]","単価4時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[休憩時間]","休憩時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[残業時間]","残業時間_60進")
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("[SVB_勤怠一覧表].[早出時間]","早出時間_60進")

	xStr = xStr & " FROM [SVB_勤怠一覧表]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & apstrServerName & "'"
	If vblnForPrint Then
		xStr = xStr & " AND [帳票出力ﾌﾗｸﾞ] = 1"
	Else
		xStr = xStr & " AND EXISTS (SELECT * FROM ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") AS TMP_店舗"
		xStr = xStr & " WHERE TMP_店舗.企業CD = [SVB_勤怠一覧表].[企業CD]"
		xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠一覧表].[店舗CD1]"
		If Not(apblnIsTenpo) Then
			If vstrTenpoIndex <> "0" Then
				xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
			End IF
		End If
		xStr = xStr & ")"
		If vstrBushoCd <> "" And vstrBushoCd <> "0" Then

            If InStr(1, vstrBushoCd, ",") = 0 Then
                xstrBushoCd = "'" & vstrBushoCd & "'"
            Else
                xarrBushoCd = Split(vstrBushoCd, ",")
                xstrBushoCd = "'" & xarrBushoCd(0) & "'"
                For xIdx = 1 To Ubound(xarrBushoCd)
                    xstrBushoCd = xstrBushoCd & ",'" & xarrBushoCd(xIdx) & "'"
                Next
            End If

			xStr = xStr & " AND RIGHT('00000000' + CAST([SVB_勤怠一覧表].[企業CD] AS VARCHAR), 8) + RIGHT('0000' + CAST([SVB_勤怠一覧表].部署CD AS VARCHAR), 4) IN (" & xstrBushoCd & ")"
		End If
		If vstrShainCd <> "" Then
			xStr = xStr & " AND [SVB_勤怠一覧表].[社員CD] = " & vstrShainCd
		End If
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " CASE WHEN [企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE [企業CD] END"
	xStr = xStr & ",[店舗CD1]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[年月日]"
	afGetMeisaiSelectSql_Jyugyoin = xStr
	
End Function


Function afGetSVB_KintaiItiranHyo_AllKoumokuSelect()
'************************************************************************
'*	関数名			: Function afGetSVB_KintaiItiranHyo_AllKoumokuSelect
'*	機能概要		: SVB_勤怠一覧表のｻｰﾊﾞｰ名項目以外の全項目を取得する
'*	引数			: 無し
'*	戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xStr

    afGetSVB_KintaiItiranHyo_AllKoumokuSelect = ""

    xStr = ""
    xStr = xStr & "    SVB_勤怠一覧表.SESSIONID "
    xStr = xStr & "  , SVB_勤怠一覧表.作成日時 "
    xStr = xStr & "  , SVB_勤怠一覧表.企業CD "
    xStr = xStr & "  , SVB_勤怠一覧表.企業CDL "
    xStr = xStr & "  , SVB_勤怠一覧表.企業名称L "
    xStr = xStr & "  , SVB_勤怠一覧表.企業名称R "
    xStr = xStr & "  , SVB_勤怠一覧表.社員CD "
    xStr = xStr & "  , SVB_勤怠一覧表.社員CD表示 "
    xStr = xStr & "  , SVB_勤怠一覧表.氏名 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｶﾅ氏名 "
    xStr = xStr & "  , SVB_勤怠一覧表.月度 "
    xStr = xStr & "  , SVB_勤怠一覧表.期間 "
    xStr = xStr & "  , SVB_勤怠一覧表.年月日 "
    xStr = xStr & "  , SVB_勤怠一覧表.曜日区分 "
    xStr = xStr & "  , SVB_勤怠一覧表.曜日 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援ﾌﾗｸﾞ "
    xStr = xStr & "  , SVB_勤怠一覧表.店舗CD1 "
    xStr = xStr & "  , SVB_勤怠一覧表.店舗名称1 "
    xStr = xStr & "  , SVB_勤怠一覧表.店舗CD2 "
    xStr = xStr & "  , SVB_勤怠一覧表.店舗CD2表示 "
    xStr = xStr & "  , SVB_勤怠一覧表.店舗名称2 "
    xStr = xStr & "  , SVB_勤怠一覧表.社員区分 "
    xStr = xStr & "  , SVB_勤怠一覧表.社員区分名 "
    xStr = xStr & "  , SVB_勤怠一覧表.出勤区分 "
    xStr = xStr & "  , SVB_勤怠一覧表.出勤区分名 "
    xStr = xStr & "  , SVB_勤怠一覧表.出勤時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.退勤時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.休憩1開始時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.休憩1終了時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.休憩2開始時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.休憩2終了時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.休憩3開始時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.休憩3終了時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.実労働時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.単価1時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.単価2時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.単価3時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.単価4時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.休憩時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.残業時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.早出時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.人件費 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｶｳﾝﾄ1 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｶｳﾝﾄ2 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｶｳﾝﾄ3 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｶｳﾝﾄ1名称 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｶｳﾝﾄ2名称 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｶｳﾝﾄ3名称 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援開始時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援終了時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援単価1時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援単価2時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援単価3時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援単価4時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援残業時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援人件費 "
    xStr = xStr & "  , SVB_勤怠一覧表.部署CD "
    xStr = xStr & "  , SVB_勤怠一覧表.部署名称 "
    xStr = xStr & "  , SVB_勤怠一覧表.管理区分CD "
    xStr = xStr & "  , SVB_勤怠一覧表.管理区分名称 "
    xStr = xStr & "  , SVB_勤怠一覧表.勤怠時間店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援入時間店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援出時間店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.実働時間店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.勤怠人件費店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援入人件費店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援出人件費店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.実働人件費店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.ｴﾗｰ "
    xStr = xStr & "  , SVB_勤怠一覧表.修正ﾌﾗｸﾞ "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻なしﾌﾗｸﾞ "
    xStr = xStr & "  , SVB_勤怠一覧表.交通費 "
    xStr = xStr & "  , SVB_勤怠一覧表.人件費表示ﾌﾗｸﾞ "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻出勤時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻退勤時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻休憩1開始時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻休憩1終了時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻休憩2開始時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻休憩2終了時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻休憩3開始時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.打刻休憩3終了時間 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援交通費 "
    xStr = xStr & "  , SVB_勤怠一覧表.帳票出力ﾌﾗｸﾞ "
    xStr = xStr & "  , SVB_勤怠一覧表.金額計算端数 "
    xStr = xStr & "  , SVB_勤怠一覧表.明細罫線出力ﾌﾗｸﾞ "
    xStr = xStr & "  , SVB_勤怠一覧表.勤務種別 "
    xStr = xStr & "  , SVB_勤怠一覧表.勤怠出勤人数店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援入出勤人数店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.応援出出勤人数店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.実働出勤人数店舗計 "
    xStr = xStr & "  , SVB_勤怠一覧表.部署表示順 "
    xStr = xStr & "  , SVB_勤怠一覧表.時間表示方法 "

    afGetSVB_KintaiItiranHyo_AllKoumokuSelect = xStr

End Function
%>
