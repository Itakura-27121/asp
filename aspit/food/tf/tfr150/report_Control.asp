<!-- report_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_Control.asp
'*	機能概要		: 小口現金支出一覧表：DBアクセス等の関数群
'*	備考			: 
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'*					: Rev 18.11.7  【保守対応】誤記訂正 by tamura
'*					: Rev 24.11.27  V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************

Function afGetKihonMaster(ByVal vstrKigyoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKihonMaster
'*	機能概要		: 小口現金基本マスタデータの取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	afGetKihonMaster = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [締日]"
	xStr = xStr & ",[月度ﾌﾗｸﾞ]"
	xStr = xStr & " FROM [M_小口現金基本]"
	xStr = xStr & " WHERE [企業CD] = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKihonMaster(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKihonMaster(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = Replace(MSG_INF005, "{0}", "小口現金基本")
		apstrDetail = "afGetKihonMaster(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asOutputDebugModeLogMessage(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKihonMaster = True
	
End Function

Function afGetKamokuList(ByVal vstrKigyoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKamokuList
'*	機能概要		: 科目リストデータの取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	afGetKamokuList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [科目CD]"
	xStr = xStr & ",CAST([科目CD] AS VARCHAR) + ':' + [科目名称]"
	xStr = xStr & " FROM [M_小口現金科目]"
	'WHERE句
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & " SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD = [M_小口現金科目].[企業CD]"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND TMP_店舗.企業CD = " & vstrKigyoCd
	End If
	xStr = xStr & ")"
	xStr = xStr & " AND [小口区分] = 1"
	xStr = xStr & " GROUP BY [科目CD],[科目名称]"
	xStr = xStr & " ORDER BY [科目CD],[科目名称]"
	Call asOutputDebugModeSqlLogTxt("afGetKamokuList(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKamokuList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = Replace(MSG_INF005, "{0}", "小口現金科目")
		apstrDetail = "afGetKamokuList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asOutputDebugModeLogMessage(apstrDetail)
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKamokuList = True
	
End Function


'************************************************************************
'*----- ワーク作成の関数
'************************************************************************

Function afInsertWorkData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintKikanJyoken, ByVal vstrKikanFrom, ByVal vstrKikanTo, _
						  ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrKamokuCd, ByVal vintMeisaiShutsuryoku, ByVal vintShutsuryokuNaiyou)
'************************************************************************
'*	関数名			: Function afInsertWorkData
'*	機能概要		: ワーク作成ロジック
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vintKikanJyoken   :対象期間(0:単日指定/1:範囲指定)(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrKamokuCd      :企業CD(IN)
'*					: ByVal vintMeisaiShutsuryoku :明細出力(0:無/1:有)(IN)
'*					: ByVal vintShutsuryokuNaiyou :出力内容(1:店舗明細/2:総合計/3:店舗明細＋総合計)(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'*					: Rev 18.11.7  【保守対応】誤記訂正 by tamura
'************************************************************************
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM	
Dim xstrKikan
	
	afInsertWorkData = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonComType, "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM, False) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkData(report_default.asp):帳票表示設定取得エラー(" & err.Description & ")"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
 	Call asOutputDebugModeLogMessage("afSearchReportData(report_search_Ajax.asp) 帳票表示設定:xstrJoinSql=" & xstrJoinSql & vbCrLf & _
									 ",xstrItemKigyoCD_L=" & xstrItemKigyoCD_L & ",xstrItemKigyoNM_L=" & xstrItemKigyoNM_L & _
									 ",xstrItemKigyoNM_R=" & xstrItemKigyoNM_R & ",xstrItemTenpoNM=" & xstrItemTenpoNM)
	
	'対象期間を整形
	xstrKikan = MID(vstrKikanFrom, 1, 4) & "年" & MID(vstrKikanFrom, 6, 2) & "月" & MID(vstrKikanFrom, 9, 2) & "日（" & WEEKDAYNAME(WEEKDAY(vstrKikanFrom),true) & "）"
	If vintKikanJyoken = 1 Then
		xstrKikan = xstrKikan & "～" & MID(vstrKikanTo, 1, 4) & "年" & MID(vstrKikanTo, 6, 2) & "月" & MID(vstrKikanTo, 9, 2) & "日（" & WEEKDAYNAME(WEEKDAY(vstrKikanTo),true) & "）"
	End If
	
	'対象データを抽出し、ワーク(SVF_小口現金支出一覧表)にInsert
	If Not(afInsertWorkDataMain(vstrSessionId, vstrCreateDate, vintKikanJyoken, vstrKikanFrom, vstrKikanTo, _
							    vstrKigyoCd, vstrTenpoIndex, vstrKamokuCd, vintMeisaiShutsuryoku, xstrKikan, _
							    xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM)) Then
		Exit Function
	End If
	If vintShutsuryokuNaiyou = 2 Or vintShutsuryokuNaiyou = 3 Then
		'ワークをもとに、総合計をワーク(SVF_小口現金支出一覧表)にInsert
		If Not(afInsertWorkDataTotal(vstrSessionId, vstrCreateDate, vintKikanJyoken, vstrKikanFrom, vstrKikanTo, _
								     vstrKigyoCd, vstrTenpoIndex, vstrKamokuCd, vintMeisaiShutsuryoku, xstrKikan, _
								     xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM)) Then
			Exit Function
		End If
	End If
	
	
	afInsertWorkData = True
	
End Function

Function afInsertWorkDataMain(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintKikanJyoken, ByVal vstrKikanFrom, ByVal vstrKikanTo, _
							  ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrKamokuCd, ByVal vintMeisaiShutsuryoku, ByVal vstrKikan, _
							  ByVal vstrJoinSql, ByVal vstrItemKigyoCD_L, ByVal vstrItemKigyoNM_L, ByVal vstrItemKigyoNM_R, ByVal vstrItemTenpoNM)
'************************************************************************
'*	関数名			: Function afInsertWorkDataMain
'*	機能概要		: F_小口現金出金F、M_小口現金科目、M_店舗から対象データを抽出し、ワーク(SVF_小口現金支出一覧表)にInsert
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vintKikanJyoken   :対象期間(0:単日指定/1:範囲指定)(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrKamokuCd      :企業CD(IN)
'*					: ByVal vintMeisaiShutsuryoku :明細出力(0:無/1:有)(IN)
'*					: ByVal vstrKikan         :対象期間(IN)
'*					: ByVal vstrJoinSql
'*					: ByVal vstrItemKigyoCD_L
'*					: ByVal vstrItemKigyoNM_L
'*					: ByVal vstrItemKigyoNM_R
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'*	　　　　		: Rev 24.11.27  V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xRecCnt
	
	afInsertWorkDataMain = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVF_小口現金支出一覧表] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[企業名称R]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[科目CD]"
	xStr = xStr & ",[科目名称]"
	xStr = xStr & ",[伝票番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[品目]"
	xStr = xStr & ",[購入金額]"
	xStr = xStr & ",[消費税率区分]"
	xStr = xStr & ",[明細出力]"
	xStr = xStr & ",[対象期間]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",[F_小口現金出金F].[企業CD]"
	If apintFcMode = 2 Then
		xStr = xStr & ",CASE WHEN [F_小口現金出金F].[企業CD] = " & apstrLogonKigyoCd & " THEN '' ELSE " & vstrItemKigyoNM_R & " END AS [企業名称R]"
	Else
		xStr = xStr & "," & vstrItemKigyoNM_R & " AS [企業名称R]"
	End If
	xStr = xStr & "," & vstrItemKigyoCD_L & " AS [企業CDL]"
	xStr = xStr & "," & vstrItemKigyoNM_L & " AS [企業名称L]"
	xStr = xStr & ",[F_小口現金出金F].[店舗CD]"
	xStr = xStr & "," & vstrItemTenpoNM & "	 AS [店舗名称]"
	xStr = xStr & ",[F_小口現金出金F].[年月日]"
	xStr = xStr & ",[F_小口現金出金F].[科目CD]"
	xStr = xStr & ",[M_小口現金科目].[科目名称]"
	If vintMeisaiShutsuryoku = 0 Then
		xStr = xStr & ",0 AS [伝票番号]"
		xStr = xStr & ",0 AS [行番号]"
		xStr = xStr & ",'' AS [品目]"
		xStr = xStr & ",SUM([F_小口現金出金F].[金額]) AS [購入金額]"
		xStr = xStr & ",0 AS [消費税率区分]"
	Else
		xStr = xStr & ",[F_小口現金出金F].[伝票番号]"
		xStr = xStr & ",[F_小口現金出金F].[行番号]"
		xStr = xStr & ",[F_小口現金出金F].[品目]"
		xStr = xStr & ",[F_小口現金出金F].[金額] AS [購入金額]"
		xStr = xStr & ",[F_小口現金出金F].[消費税率区分]"
	End If
	xStr = xStr & "," & vintMeisaiShutsuryoku & " AS [明細出力]"
	xStr = xStr & ",'" & vstrKikan & "' AS [対象期間]"
	xStr = xStr & " FROM [F_小口現金出金F]"
	xStr = xStr & " LEFT JOIN [M_小口現金科目]"
	xStr = xStr & "  ON [M_小口現金科目].[企業CD] = [F_小口現金出金F].[企業CD]"
	xStr = xStr & " AND [M_小口現金科目].[科目CD] = [F_小口現金出金F].[科目CD]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & "   ON [M_店舗].[企業CD] = [F_小口現金出金F].[企業CD]"
	xStr = xStr & "  AND [M_店舗].[店舗CD] = [F_小口現金出金F].[店舗CD]"
	xStr = xStr & " " & vstrJoinSql
	'WHERE句
	If vintKikanJyoken = 0 Then
		xStr = xStr & " WHERE [F_小口現金出金F].[年月日] = '" & vstrKikanFrom & "'"
	Else
		xStr = xStr & " WHERE [F_小口現金出金F].[年月日] BETWEEN '" & vstrKikanFrom & "' AND '" & vstrKikanTo & "'"
	End If
	xStr = xStr & " AND [F_小口現金出金F].[行番号] > 0"
	If apblnIsTenpo Then
		xStr = xStr & " AND [F_小口現金出金F].[企業CD] = " & apstrLogonKigyoCd
		xStr = xStr & " AND [F_小口現金出金F].[店舗CD] = " & apstrLogonTenpoCd
	Else
		xStr = xStr & " AND EXISTS ("
		xStr = xStr & " SELECT * FROM ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
		xStr = xStr & ") TMP_店舗"
		xStr = xStr & " WHERE TMP_店舗.企業CD = [F_小口現金出金F].[企業CD]"
		xStr = xStr & " AND TMP_店舗.店舗CD = [F_小口現金出金F].[店舗CD]"
		If vstrKigyoCd <> "0" Then
			xStr = xStr & " AND TMP_店舗.企業CD = " & vstrKigyoCd
		End If
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End If
		xStr = xStr & ")"
	End If
	If vstrKamokuCd <> "0" Then
		xStr = xStr & " AND [F_小口現金出金F].[科目CD] IN (" & vstrKamokuCd & ")"
	End If
	If vintMeisaiShutsuryoku = 0 Then
		xStr = xStr & " GROUP BY"
		xStr = xStr & " [F_小口現金出金F].[企業CD]"
		If apintFcMode = 2 Then
			xStr = xStr & ",CASE WHEN [F_小口現金出金F].[企業CD] = " & apstrLogonKigyoCd & " THEN '' ELSE " & vstrItemKigyoNM_R & " END"
		Else
			If vstrItemKigyoNM_R <> "NULL" Then
				xStr = xStr & "," & vstrItemKigyoNM_R
			End If
		End If
		If vstrItemKigyoCD_L <> "NULL" Then
			xStr = xStr & "," & vstrItemKigyoCD_L
		End If
		If vstrItemKigyoNM_L <> "NULL" Then
			xStr = xStr & "," & vstrItemKigyoNM_L
		End If
		xStr = xStr & ",[F_小口現金出金F].[店舗CD]"
		If vstrItemTenpoNM <> "NULL" Then
			xStr = xStr & "," & vstrItemTenpoNM
		End If
		xStr = xStr & ",[F_小口現金出金F].[年月日]"
		xStr = xStr & ",[F_小口現金出金F].[科目CD]"
		xStr = xStr & ",[M_小口現金科目].[科目名称]"
	End If
	Call asOutputDebugModeSqlLogTxt("afInsertWorkDataMain(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkDataMain(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'データなし
		apstrMessage = MSG_INF007
		Exit Function
	End If
	
	afInsertWorkDataMain = True
	
End Function

Function afInsertWorkDataTotal(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vintKikanJyoken, ByVal vstrKikanFrom, ByVal vstrKikanTo, _
							   ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vstrKamokuCd, ByVal vintMeisaiShutsuryoku, ByVal vstrKikan, _
							   ByVal vstrJoinSql, ByVal vstrItemKigyoCD_L, ByVal vstrItemKigyoNM_L, ByVal vstrItemKigyoNM_R, ByVal vstrItemTenpoNM)
'************************************************************************
'*	関数名			: Function afInsertWorkDataTotal
'*	機能概要		: ワークをもとに、総合計をワーク(SVF_小口現金支出一覧表)にInsert
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vintKikanJyoken   :対象期間(0:単日指定/1:範囲指定)(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrKamokuCd      :企業CD(IN)
'*					: ByVal vintMeisaiShutsuryoku :明細出力(0:無/1:有)(IN)
'*					: ByVal vstrKikan         :対象期間(IN)
'*					: ByVal vstrJoinSql
'*					: ByVal vstrItemKigyoCD_L
'*					: ByVal vstrItemKigyoNM_L
'*					: ByVal vstrItemKigyoNM_R
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'*	　　　　		: Rev 24.11.27  V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
Dim xRecCnt
	
	afInsertWorkDataTotal = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVF_小口現金支出一覧表] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[企業名称R]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[科目CD]"
	xStr = xStr & ",[科目名称]"
	xStr = xStr & ",[伝票番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[品目]"
	xStr = xStr & ",[購入金額]"
	xStr = xStr & ",[明細出力]"
	xStr = xStr & ",[対象期間]"
	xStr = xStr & ",[消費税率区分]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",99999999 AS [企業CD]"
	xStr = xStr & ",NULL AS [企業名称R]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",99999 AS [店舗CD]"
	xStr = xStr & ",NULL AS [店舗名称]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[科目CD]"
	xStr = xStr & ",[科目名称]"
	xStr = xStr & ",SEQ_NO AS [伝票番号]"
	xStr = xStr & ",0 AS [行番号]"
	xStr = xStr & ",[品目]"
	xStr = xStr & ",[購入金額]"
	xStr = xStr & ",[明細出力]"
	xStr = xStr & ",[対象期間]"
	xStr = xStr & ",[消費税率区分]"
	xStr = xStr & " FROM "
	xStr = xStr & "("
	xStr = xStr & "SELECT"
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[科目CD]"
	xStr = xStr & ",[科目名称]"
	xStr = xStr & ",[品目]"
	xStr = xStr & ",SUM([購入金額]) AS [購入金額]"
	xStr = xStr & ",[明細出力]"
	xStr = xStr & ",[対象期間]"
	xStr = xStr & ",RANK() OVER (ORDER BY [年月日],[科目CD],[科目名称],[品目]) AS SEQ_NO"
	xStr = xStr & ",[消費税率区分]"
	xStr = xStr & " FROM [SVF_小口現金支出一覧表]"
	'WHERE句
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " GROUP BY"
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[科目CD]"
	xStr = xStr & ",[科目名称]"
	xStr = xStr & ",[品目]"
	xStr = xStr & ",[明細出力]"
	xStr = xStr & ",[対象期間]"
	xStr = xStr & ",[消費税率区分]"
	xStr = xStr & ") AS TMP"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkDataTotal(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkDataTotal(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'データなし
		apstrMessage = MSG_INF007
		Exit Function
	End If
	
	afInsertWorkDataTotal = True
	
End Function



'************************************************************************
'*----- ワーク作成前提の関数
'************************************************************************

Function afGetWorkTenpoNameList(ByVal vstrSessionId, ByVal vstrCreateDate, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkTenpoNameList
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	afGetWorkTenpoNameList = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " TMP_店舗.表示順"
	xStr = xStr & ",M_店舗.店舗名称"
	xStr = xStr & " FROM [SVF_小口現金支出一覧表]"
	xStr = xStr & " INNER JOIN ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & "  ON TMP_店舗.企業CD = [SVF_小口現金支出一覧表].[企業CD]"
	xStr = xStr & " AND TMP_店舗.店舗CD = [SVF_小口現金支出一覧表].[店舗CD]"
	xStr = xStr & " LEFT JOIN M_店舗"
	xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " TMP_店舗.表示順"
	Call asOutputDebugModeSqlLogTxt("afGetWorkTenpoNameList(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkTenpoNameList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetWorkTenpoNameList = True
	
End Function


Function afGetMeisaiDataList(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrTenpoIndex, ByVal vintShutsuryokuNaiyou, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetMeisaiDataList
'*	機能概要		: 明細データリストの取得処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vintShutsuryokuNaiyou :出力内容(1:店舗明細/2:総合計/3:店舗明細＋総合計)(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	afGetMeisaiDataList = False
	
	'SQL文
	xStr = afGetMeisaiSelectSql(vstrSessionId, vstrCreateDate, vstrTenpoIndex, vintShutsuryokuNaiyou, False)
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiDataList(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiDataList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMeisaiDataList = True
	
End Function

Function afGetReportSelectSql(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrTenpoIndex, ByVal vintShutsuryokuNaiyou, ByRef rReportSelectSql)
'************************************************************************
'*	関数名			: Function afGetReportSelectSql
'*	機能概要		: ワーク抽出ＳＱＬ構築とデータの存在チェック処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vintShutsuryokuNaiyou :出力内容(1:店舗明細/2:総合計/3:店舗明細＋総合計)(IN)
'*					: ByRef rReportSelectSql：ワーク抽出ＳＱＬ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	afGetReportSelectSql = False
	
'	もしSQLの長さが理由でSVF出力できないならば印刷対象指定を追加
'	If Not(apblnIsTenpo) Then
'		If vstrTenpoIndex <> "" And vstrTenpoIndex <> "0" Then
'			'印刷対象指定
'			If Not(afUpdateForReport(vstrSessionId, vstrCreateDate, vstrTenpoIndex)) Then
'				Exit Function
'			End If
'		End If
'	End If
	
	'SQL文
	xStr = afGetMeisaiSelectSql(vstrSessionId, vstrCreateDate, vstrTenpoIndex, vintShutsuryokuNaiyou, True)
	Call asOutputDebugModeSqlLogTxt("afGetReportSelectSql(report_Control.asp)", xStr)
	
	Select Case csIsReportDataExist(xStr, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetReportSelectSql(report_Control.asp):" & err.Description & "【SQL】" & xStr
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

'	もしSQLの長さが理由でSVF出力できないならば印刷対象指定を追加
'Function afUpdateForReport(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrTenpoIndex)
''************************************************************************
''*	関数名			: Function afUpdateForReport
''*	機能概要		: [SVF_小口現金支出一覧表].[帳票出力ﾌﾗｸﾞ]の更新
''*	引数			: ByVal vstrSessionId       :セッションID(IN)
''*					: ByVal vstrCreateDate      :作成日時(IN)
''*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
''*	戻り値			: True:正常時、False:異常時
''*	備考			:
''*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
''************************************************************************
'Dim xRecCnt
'	
'	afUpdateForReport = False
'	
''エラー時も次のステップへ進む
'On Error Resume Next
'	
'	'まずリセット
'	If (Not(apblnIsTenpo) And vstrTenpoIndex <> "0") Then
'		'SQL文
'		xStr = "UPDATE [SVF_小口現金支出一覧表] SET"
'		xStr = xStr & " [帳票出力ﾌﾗｸﾞ] = 0"
'		xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
'		xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
'		Call asOutputDebugModeSqlLogTxt("afUpdateForReport(report_Control.asp):Reset", xStr)
'		
'		'UPDATE実行
'		objConn.execute xStr, xRecCnt
'		
'		If err<>0 Then
'			'DBエラー発生時
'			apstrMessage = MSG_ERR001
'			apstrDetail = "afUpdateForReport(report_Control.asp):Reset:" & err.Description & "【SQL】" & xStr
'			Call asErrorLogTxt(apstrDetail)
'			Exit Function
'		End If
'	End If
'	
'	
'	'SQL文
'	xStr = "UPDATE [SVF_小口現金支出一覧表] SET"
'	xStr = xStr & " [帳票出力ﾌﾗｸﾞ] = 1"
'	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
'	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
'	If Not(apblnIsTenpo) Then
'		If vstrTenpoIndex <> "" And vstrTenpoIndex <> "0" Then
'			xStr = xStr & " AND EXISTS (SELECT * FROM ("
'			xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
'			xStr = xStr & ") AS TMP_店舗"
'			xStr = xStr & " WHERE TMP_店舗.企業CD = [SVF_小口現金支出一覧表].[企業CD]"
'			xStr = xStr & " AND TMP_店舗.店舗CD = [SVF_小口現金支出一覧表].[店舗CD]"
'			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
'			xStr = xStr & ")"
'		End IF
'	End If
'	Call asOutputDebugModeSqlLogTxt("afUpdateForReport(report_Control.asp)", xStr)
'	
'	'UPDATE実行
'	objConn.execute xStr, xRecCnt
'	
'	If err<>0 Then
'		'DBエラー発生時
'		apstrMessage = MSG_ERR001
'		apstrDetail = "afUpdateForReport(report_Control.asp):" & err.Description & "【SQL】" & xStr
'		Call asErrorLogTxt(apstrDetail)
'		Exit Function
'	End If
'	
'	afUpdateForReport = True
'	
'End Function

Function afGetMeisaiSelectSql(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrTenpoIndex, ByVal vintShutsuryokuNaiyou, ByVal vblnForPrint)
'************************************************************************
'*	関数名			: Function afGetMeisaiSelectSql
'*	機能概要		: 明細データリストの取得SQLの取得
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vintShutsuryokuNaiyou :出力内容(1:店舗明細/2:総合計/3:店舗明細＋総合計)(IN)
'*					: ByVal vblnForPrint        :帳票用の場合true(IN)
'*	戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
	
	
	Call asOutputDebugModeLogMessage("afGetMeisaiSelectSql(report_Control.asp):vstrTenpoIndex=" & vstrTenpoIndex & ",vintShutsuryokuNaiyou=" & vintShutsuryokuNaiyou & ",vblnForPrint=" & vblnForPrint)
	
	xStr = "SELECT"
	xStr = xStr & " PDF.*"
	If vblnForPrint Then
		xStr = xStr & ",Right('0000000' + Convert(Varchar, 企業CD) ,8) + Right('0000' + Convert(Varchar, 店舗CD), 5) AS 改ページキー"
	End If
	xStr = xStr & " FROM [SVF_小口現金支出一覧表] AS PDF"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	If vintShutsuryokuNaiyou = 2 Or vstrTenpoIndex = "99999" Then
		xStr = xStr & " AND PDF.[店舗CD] = 99999"
	Else
		If Not(apblnIsTenpo) Then
			If vstrTenpoIndex <> "" And vstrTenpoIndex <> "0" Then
				xStr = xStr & " AND EXISTS (SELECT * FROM ("
				xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
				xStr = xStr & ") AS TMP_店舗"
				xStr = xStr & " WHERE TMP_店舗.企業CD = PDF.[企業CD]"
				xStr = xStr & " AND TMP_店舗.店舗CD = PDF.[店舗CD]"
				xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
				xStr = xStr & ")"
			End If
		End If
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " CASE WHEN PDF.[企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE PDF.[企業CD] END"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[科目CD]"
	xStr = xStr & ",[科目名称]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[伝票番号]"
	xStr = xStr & ",[行番号]"
	afGetMeisaiSelectSql = xStr
	
End Function
%>
