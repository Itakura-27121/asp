<!-- pattern_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_Control.asp
'*	機能概要		: 卸在庫実績ダウンロード：卸在庫実績パターン設定のコントロール
'*	備考			: 
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************


Function afGetPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xIsHonbu
Dim xstrHonbuKbn
	
	afGetPatternList = False
	
	Select Case CStr(Session("WK_ComType"))
	Case CON_SIIRE
		If CInt(Session("Wk_BrcCd")) = 0 Then
			xIsHonbu = True
		Else
			xIsHonbu = False
		End If
		xstrHonbuKbn = CON_SIIRE
	Case CON_HONBU
		xIsHonbu = True
		xstrHonbuKbn = CON_HONBU
	Case CON_TENPO
		xIsHonbu = False
		xstrHonbuKbn = CON_HONBU
	End Select
	
	'SQL文
	xStr = "SELECT"
	If xIsHonbu Then
		xStr = xStr & " CASE WHEN M_卸在庫DLﾊﾟﾀｰﾝ.企業CD <> 0 THEN 1 ELSE 0 END AS 編集可否区分"
	Else
		xStr = xStr & " CASE WHEN M_卸在庫DLﾊﾟﾀｰﾝ.企業CD <> 0 AND M_卸在庫DLﾊﾟﾀｰﾝ.DL対象 = 1 THEN 1 ELSE 0 END AS 編集可否区分"
	End If
	xStr = xStr & ",M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",M_卸在庫DLﾊﾟﾀｰﾝ.企業区分"
	xStr = xStr & ",M_卸在庫DLﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & ",M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xStr = xStr & " FROM"
	xStr = xStr & " M_卸在庫DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE (M_卸在庫DLﾊﾟﾀｰﾝ.企業CD = 0)"
	xStr = xStr & " OR (M_卸在庫DLﾊﾟﾀｰﾝ.企業区分 = " & xstrHonbuKbn
	xStr = xStr & " AND M_卸在庫DLﾊﾟﾀｰﾝ.企業CD = " & Session("WK_ComCd")
	xStr = xStr & " AND M_卸在庫DLﾊﾟﾀｰﾝ.DL対象 = 0)"
	xStr = xStr & " OR (M_卸在庫DLﾊﾟﾀｰﾝ.企業区分 = " & Session("WK_ComType")
	xStr = xStr & " AND M_卸在庫DLﾊﾟﾀｰﾝ.企業CD = " & Session("WK_ComCd")
	xStr = xStr & " AND M_卸在庫DLﾊﾟﾀｰﾝ.店舗CD = " & Session("WK_BrcCd")
	xStr = xStr & " AND M_卸在庫DLﾊﾟﾀｰﾝ.DL対象 = 1)"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " M_卸在庫DLﾊﾟﾀｰﾝ.企業CD DESC"
	xStr = xStr & ",M_卸在庫DLﾊﾟﾀｰﾝ.DL対象 DESC"
	xStr = xStr & ",M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	Call asOutputDebugModeSqlLogTxt("afGetPatternList(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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

Function afGetPatternInfoData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetPatternInfoData
'*	機能概要		: パターン情報の取得処理
'*	引数			: ByRef rListTbl：パターン情報データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
	
	afGetPatternInfoData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [区分]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[入出庫有無]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_卸在庫DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE M_卸在庫DLﾊﾟﾀｰﾝ.企業区分 = " & Request("hidKigyoKbn")
	xStr = xStr & "   AND M_卸在庫DLﾊﾟﾀｰﾝ.企業CD = " & Request("hidKigyoCd")
	xStr = xStr & "   AND M_卸在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afGetPatternInfoData(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternInfoData(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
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
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
	
	afGetColumnMotoList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP.固定値区分"
	xStr = xStr & ",TMP.項目名"
	xStr = xStr & ",TMP.項目型"
	xStr = xStr & ",TMP.column_id"
	xStr = xStr & ",TMP.ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT"
	xStr = xStr & " 1 AS 固定値区分"
	xStr = xStr & ",'ダミー項目' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & " 0 AS 固定値区分"
	xStr = xStr & ",sys.columns.name AS 項目名"
	xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
	xStr = xStr & ",sys.columns.column_id"
	xStr = xStr & ",CASE WHEN M_DL項目設定.項目型 = 2 THEN 1 ELSE 0 END AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & " FROM sys.columns"
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON sys.objects.object_id = sys.columns.object_id"
	xStr = xStr & " LEFT JOIN M_DL項目設定"
	xStr = xStr & " ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & " AND M_DL項目設定.項目名 = sys.columns.name"
	xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "'"
	xStr = xStr & " AND sys.columns.name <> 'SESSIONID'"
	xStr = xStr & " AND sys.columns.name <> '作成日時'"
	xStr = xStr & " ORDER BY 固定値区分 DESC, column_id"
	Call asOutputDebugModeSqlLogTxt("afGetColumnMotoList(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetColumnMotoList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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

Function afGetWorkPatternDetailList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
	
	afGetWorkPatternDetailList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_卸在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [企業区分] = " & Request("hidKigyoKbn")
	xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afGetWorkPatternDetailList(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
Dim xFlg
	
	afGetPatternCd = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_卸在庫DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業区分 = " & Session("WK_ComType")
	xStr = xStr & "   AND 企業CD = " & Session("WK_ComCd")
	xStr = xStr & " ORDER BY [ﾊﾟﾀｰﾝCD]"
	Call asOutputDebugModeSqlLogTxt("afGetPatternCd(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternCd(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = 1
	Case Else
		'SQL_SUCCESS
		rValue = 1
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

Function afMakeWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afMakeWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの作成処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xPatternKbn
Dim xPatternKbnName
Dim xValue
Dim xRecCnt
	
	afMakeWorkPatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WM_卸在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業区分]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象])"
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "'"
	xStr = xStr & ",'" & apstrCreateDate & "'"
	xStr = xStr & ",[M_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業区分]"
	xStr = xStr & ",[M_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業CD]"
	xStr = xStr & ",[M_卸在庫DLﾊﾟﾀｰﾝ詳細].[店舗CD]"
	xStr = xStr & ",[M_卸在庫DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[M_卸在庫DLﾊﾟﾀｰﾝ詳細].[項目型]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",CASE WHEN [M_DL項目設定].[項目型] = 2 THEN 1 ELSE 0 END AS [ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & " FROM [M_卸在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " LEFT JOIN [M_卸在庫DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " ON [M_卸在庫DLﾊﾟﾀｰﾝ].[企業区分] = [M_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業区分]"
	xStr = xStr & " AND [M_卸在庫DLﾊﾟﾀｰﾝ].[企業CD] = [M_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業CD]"
	xStr = xStr & " AND [M_卸在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_卸在庫DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " LEFT JOIN [M_DL項目設定]"
	xStr = xStr & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [M_卸在庫DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " AND [M_DL項目設定].[項目名] = [M_卸在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
	xStr = xStr & " WHERE [M_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業区分] = " & Request("hidKigyoKbn")
	xStr = xStr & " AND [M_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & " AND [M_卸在庫DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afMakeWorkPatternDetailList(pattern_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afMakeWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afMakeWorkPatternDetailList = True
	
End Function

Function afUpdateWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColFixValue
Dim xColFormatTarget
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
				xStr = "DELETE FROM [WM_卸在庫DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
				xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
				xStr = xStr & "   AND [企業区分] = " & Request("hidKigyoKbn")
				xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
				xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
				Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
				
				'DELETE実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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
				xColFixValue = cfIIf(Request("hidColFixType_" & xIdx) = "0", "NULL", "'" & Request("txtColFixValue_" & xIdx) & "'")
				'SQL文
				xStr = "UPDATE [WM_卸在庫DLﾊﾟﾀｰﾝ詳細] SET"
				xStr = xStr & " [wk項目順] = " & xSortOrder
				xStr = xStr & ",[ﾍｯﾀﾞ項目名] = " & xHeadColName
				xStr = xStr & ",[項目型] = " & xColType
				xStr = xStr & ",[固定出力内容] = " & xColFixValue
				xStr = xStr & ",[出力桁数] = " & cfNullToZero(Request("txtColLength_" & xIdx))
				xStr = xStr & ",[出力小数点桁数] = " & cfNullToZero(Request("txtColScale_" & xIdx))
				xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = " & cfNullToZero(Request("selColFormat_" & xIdx))
				xStr = xStr & ",[集計対象] = " & cfNullToDefault(Request("chkIsSummary_" & xIdx), 0)
				xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
				xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
				xStr = xStr & "   AND [企業区分] = " & Request("hidKigyoKbn")
				xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
				xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
				Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
				
				'UPDATE実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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
				xColFixValue = cfIIf(Request("hidAddColFixType_" & xIdx) = "0", "NULL", "''")
				xColFormatTarget = cfNullToZero(Request("hidAddFormatTarget_" & xIdx))
				If IsNumeric(Request("txtAddOrder_" & xIdx)) Then
					xSortOrder = Request("txtAddOrder_" & xIdx)
				Else
					xSortOrder = 999
				End If
				
				'SQL文
				xStr = "INSERT INTO [WM_卸在庫DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & "([SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[企業区分]"
				xStr = xStr & ",[企業CD]"
				xStr = xStr & ",[店舗CD]"
				xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
				xStr = xStr & ",[項目CD]"
				xStr = xStr & ",[wk項目順]"
				xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
				xStr = xStr & ",[対象View項目名]"
				xStr = xStr & ",[項目型]"
				xStr = xStr & ",[固定出力内容]"
				xStr = xStr & ",[出力桁数]"
				xStr = xStr & ",[出力小数点桁数]"
				xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
				xStr = xStr & ",[集計対象]"
				xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象])"
				xStr = xStr & "VALUES"
				xStr = xStr & "('" & apstrSessionId & "'"	'<SESSIONID, varchar(20),>
				xStr = xStr & ",'" & apstrCreateDate & "'"	'<作成日時, varchar(19),>
				xStr = xStr & "," & Request("hidKigyoKbn")	'<企業区分, numeric(1,0),>
				xStr = xStr & "," & Request("hidKigyoCd")	'<企業CD, numeric(8,0),>
				xStr = xStr & ",0"							'<店舗CD, numeric(4,0),>
				xStr = xStr & "," & Request("hidPatternCd")	'<ﾊﾟﾀｰﾝCD, numeric(4,0),>
				xStr = xStr & "," & (-1 - xIdx)				'<項目CD, numeric(3,0),>
				xStr = xStr & "," & xSortOrder				'<wk項目順, numeric(6,2),>
				xStr = xStr & ",NULL"						'<ﾍｯﾀﾞ項目名, varchar(30),>
				xStr = xStr & ",'" & xViewColName & "'"		'<対象View項目名, varchar(30),>
				xStr = xStr & "," & xColType				'<項目型, numeric(1,0),>
				xStr = xStr & "," & xColFixValue			'<固定出力内容, varchar(30),>
				xStr = xStr & ",0"							'<出力桁数, numeric(4,0),>
				xStr = xStr & ",0"							'<出力小数点桁数, numeric(1,0),>
				xStr = xStr & ",0"							'<出力ﾌｫｰﾏｯﾄ, numeric(2,0),>
				xStr = xStr & ",0"							'<集計対象, numeric(1,0),>
				xStr = xStr & "," & xColFormatTarget & ")"	'<ﾌｫｰﾏｯﾄ対象, numeric(1,0),>
				Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
				
				'INSERT実行
				objConn.execute xStr, xRecCnt
				
				If err<>0 Then
					'DBエラー発生時
					apstrMessage = MSG_ERR001
					apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
					Call asErrorLogTxt(apstrDetail)
					Exit Function
				End If
			End If
		Next
	End If
	
	'ソートする
	'SQL文
	xStr = "UPDATE [WM_卸在庫DLﾊﾟﾀｰﾝ詳細] SET"
	xStr = xStr & " [項目CD] = TMP.項目順"
	xStr = xStr & ",[wk項目順] = TMP.項目順"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & "SELECT"
	xStr = xStr & " RANK() OVER (ORDER BY [wk項目順],[対象View項目名],[項目CD]) 項目順"
	xStr = xStr & ",[SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業区分]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & " FROM [WM_卸在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & " AND [企業区分] = " & Request("hidKigyoKbn")
	xStr = xStr & " AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & " AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
	xStr = xStr & " AND [WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
	xStr = xStr & " AND [WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業区分] = TMP.[企業区分]"
	xStr = xStr & " AND [WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[企業CD] = TMP.[企業CD]"
	xStr = xStr & " AND [WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = TMP.[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " AND [WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
	xStr = xStr & " AND [WM_卸在庫DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkPatternDetailList = True
	
End Function

Function afInsertPatternData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternData
'*	機能概要		: 卸在庫DLﾊﾟﾀｰﾝデータの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertPatternData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [M_卸在庫DLﾊﾟﾀｰﾝ]"
	xStr = xStr & "([企業区分]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[区分]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[入出庫有無]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & "VALUES"
	xStr = xStr & "(" & Session("WK_ComType")						'<企業区分, numeric(1,0),>
	xStr = xStr & "," & Session("WK_ComCd")							'<企業CD, numeric(8,0),>
	xStr = xStr & "," & Session("WK_BrcCd")							'<店舗CD, numeric(4,0),>
	xStr = xStr & "," & Request("hidType")							'<区分, numeric(1,0),>
	xStr = xStr & "," & vPatternCd									'<ﾊﾟﾀｰﾝCD, numeric(4,0),>
	xStr = xStr & ",'" & Request("txtDLPatternName") & "'"			'<ﾊﾟﾀｰﾝ名称, varchar(30),>
	xStr = xStr & "," & cfNullToZero(Request("chkNyushukkoUmu"))	'<入出庫有無, numeric(1,0),>
	xStr = xStr & "," & Request("rdoOutputType")					'<出力形式, numeric(1,0),>
	xStr = xStr & "," & cfNullToZero(Request("chkOutputHeader"))	'<ﾍｯﾀﾞ出力有無, numeric(1,0),>
	xStr = xStr & ",0"												'<表示順, numeric(4,0),>
	xStr = xStr & "," & Request("rdoDLTarget")						'<DL対象, numeric(1,0),>
	xStr = xStr & ",'" & Request("txtDLFileName") & "'"				'<DLﾌｧｲﾙ名, varchar(30),>
	xStr = xStr & ",'" & Request("hidViewName") & "'"				'<対象Viewﾃｰﾌﾞﾙ名, varchar(30),>
	xStr = xStr & ",'" & SESSION("LogonID") & "'"					'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDateTime() & "')"						'<更新日付, varchar(19),>
	Call asOutputDebugModeSqlLogTxt("afInsertPatternData(pattern_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertPatternData(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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
'*	機能概要		: 卸在庫DLﾊﾟﾀｰﾝ詳細データの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xRecCnt
	
	afInsertPatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [M_卸在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([企業区分]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & "SELECT"
	xStr = xStr & " " & Session("WK_ComType")
	xStr = xStr & "," & Session("WK_ComCd")
	xStr = xStr & "," & Session("WK_BrcCd")
	xStr = xStr & "," & vPatternCd
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_卸在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [企業区分] = " & Request("hidKigyoKbn")
	xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afInsertPatternDetailList(pattern_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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
'*	機能概要		: 卸在庫DLﾊﾟﾀｰﾝデータの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdatePatternData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [M_卸在庫DLﾊﾟﾀｰﾝ] SET"
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称] = '" & Request("txtDLPatternName") & "'"
	xStr = xStr & ",[入出庫有無] = " & cfNullToZero(Request("chkNyushukkoUmu"))
	xStr = xStr & ",[出力形式] = " & Request("rdoOutputType")
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無] = " & cfNullToZero(Request("chkOutputHeader"))
	xStr = xStr & ",[DL対象] = " & Request("rdoDLTarget")
	xStr = xStr & ",[DLﾌｧｲﾙ名] = '" & Request("txtDLFileName") & "'"
	xStr = xStr & ",[ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	xStr = xStr & ",[更新日付] = '" & cfSetDateTime() & "'"
	xStr = xStr & " WHERE [企業区分] = " & Request("hidKigyoKbn")
	xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afUpdatePatternData(pattern_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdatePatternData(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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
'*	機能概要		: 卸在庫DLﾊﾟﾀｰﾝデータの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeletePatternData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_卸在庫DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE [企業区分] = " & Request("hidKigyoKbn")
	xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afDeletePatternData(pattern_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeletePatternData(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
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
'*	機能概要		: 卸在庫DLﾊﾟﾀｰﾝ詳細データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeletePatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_卸在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [企業区分] = " & Request("hidKigyoKbn")
	xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afDeletePatternDetailList(pattern_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeletePatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afDeletePatternDetailList = True
	
End Function
%>
