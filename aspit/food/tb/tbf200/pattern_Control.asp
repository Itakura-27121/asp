<!-- pattern_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_Control.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データパターン設定のコントロール
'*	備考			: 
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************


Function afConvertColName(ByVal vName)
'************************************************************************
'*	関数名			: Function afConvertColName
'*	機能概要		: 項目名を表示用に変換する。
'*	引数			: vName：項目名
'*	戻り値			: vNameそのまま、または変換された項目名
'*	備考			: 変換は以下の通り
'*					: ・社員CD     → 従業員CD
'*					: ・社員区分   → 従業員区分
'*					: ・社員区分名 → 従業員区分名
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
	If vName = "社員CD" Then
		afConvertColName = "従業員CD"
	ElseIf vName = "社員区分" Then
		afConvertColName = "従業員区分"
	ElseIf vName = "社員区分名" Then
		afConvertColName = "従業員区分名"
	Else
		afConvertColName = vName
	End IF
End Function

Function afGetPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	
    Dim xResultCode

	afGetPatternList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " CASE WHEN 特定ﾕｰｻﾞID = '" & Session("LogonID") & "' THEN 1 ELSE 0 END AS 編集可否区分"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.区分"
	xStr = xStr & ",M_給与ｿﾌﾄ.給与ｿﾌﾄCD"
	xStr = xStr & ",M_給与ｿﾌﾄ.給与ｿﾌﾄ名称"
	xStr = xStr & " FROM"
	xStr = xStr & " MT_給与連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " LEFT JOIN M_給与ｿﾌﾄ"
	xStr = xStr & " ON  M_給与ｿﾌﾄ.給与ｿﾌﾄCD = MT_給与連携DLﾊﾟﾀｰﾝ.給与ｿﾌﾄCD"
	xStr = xStr & " AND MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = 0"
	xStr = xStr & " WHERE"
	xStr = xStr & "    (MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = 0)"
	xStr = xStr & " OR (MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = " & Session("WK_ComCd")
	If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
		xStr = xStr & " AND ("
		xStr = xStr &    " (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 0)"
		xStr = xStr & " OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 1 AND MT_給与連携DLﾊﾟﾀｰﾝ.店舗CD = " & Session("WK_BrcCd") & ")"
		xStr = xStr & " OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 2 AND MT_給与連携DLﾊﾟﾀｰﾝ.特定ﾕｰｻﾞID = '" & Session("LogonID") & "')"
		xStr = xStr & ")"
	End If
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " MT_給与連携DLﾊﾟﾀｰﾝ.企業CD DESC"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 DESC"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.給与ｿﾌﾄCD"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.区分"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.表示順"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",MT_給与連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetPatternList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	
    Dim xResultCode

	afGetPatternInfoData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[区分]"
	xStr = xStr & ",[勤怠ﾊﾟﾀｰﾝ]"
	xStr = xStr & " FROM"
	xStr = xStr & " MT_給与連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & Request("hidKigyoCd")
	xStr = xStr & "   AND ﾊﾟﾀｰﾝCD = " & Request("hidPatternCd")
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetPatternInfoData(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		rViewName = rListTbl(5, 0)
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		apstrMessage = MSG_ERR001 'apstrMessageの中身が空だとエラーが出るので追記
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	
    Dim xResultCode

	afGetColumnMotoList = False
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT"
	xStr = xStr & " 4 AS 固定値区分"
	xStr = xStr & ",'ダミー項目' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",1 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",1 AS ソート用"
	xStr = xStr & ",0 AS 端数処理表示区分"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & " 5 AS 固定値区分"
	xStr = xStr & ",'計算式' AS 項目名"
	xStr = xStr & ",0 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",M_DL項目設定.項目型 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",2 AS ソート用"
	xStr = xStr & ",1 AS 端数処理表示区分"
	xStr = xStr & " FROM M_DL項目設定"
	xStr = xStr & " WHERE M_DL項目設定.ﾃｰﾌﾞﾙ名 = '" & vViewName & "'"
	xStr = xStr & " AND M_DL項目設定.項目名 = '計算式'"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & " 0 AS 固定値区分"
	xStr = xStr & ",sys.columns.name AS 項目名"
	xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 56 THEN 0 WHEN 60 THEN 0 WHEN 106 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
	xStr = xStr & ",sys.columns.column_id"
	xStr = xStr & ",M_DL項目設定.項目型 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",3 AS ソート用"
	xStr = xStr & ",(CASE WHEN sys.columns.system_type_id = 60 OR (sys.columns.system_type_id = 108 and sys.columns.scale > 0) THEN 1 ELSE 0 END) AS  端数処理表示区分" 'money型またはnumeric型で小数点桁数ありの項目
	xStr = xStr & " FROM sys.columns"
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON sys.objects.object_id = sys.columns.object_id"
	xStr = xStr & " LEFT JOIN M_DL項目設定"
	xStr = xStr & " ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & " AND M_DL項目設定.項目名 = sys.columns.name"
	xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "'"
	xStr = xStr & " AND sys.columns.name <> 'SESSIONID'"
	xStr = xStr & " AND sys.columns.name <> '作成日時'"
	xStr = xStr & " AND sys.columns.name <> 'サーバー名'"
	xStr = xStr & " AND sys.columns.name <> 'ﾕｰｻﾞID'"
	'xStr = xStr & " AND sys.columns.name <> '更新日付'"
	If vViewName = "VTB_給与連携DL_従業員情報" Then
		xStr = xStr & " AND sys.columns.name <> 'ID'"
		xStr = xStr & " AND sys.columns.name <> '変更日付'"
	End If
	xStr = xStr & " ORDER BY ソート用, column_id"
	
        
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetColumnMotoList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	
    Dim xResultCode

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
	xStr = xStr & ",[ｼｽﾃﾑ項目型]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[計算View項目名1]"
	xStr = xStr & ",[計算View項目名2]"
	xStr = xStr & ",[計算View項目名3]"
	xStr = xStr & ",[計算View項目名4]"
	xStr = xStr & ",[計算View項目名5]"
	xStr = xStr & ",[計算演算子1]"
	xStr = xStr & ",[計算演算子2]"
	xStr = xStr & ",[計算演算子3]"
	xStr = xStr & ",[計算演算子4]"
	xStr = xStr & ",[左括弧1]"
	xStr = xStr & ",[左括弧2]"
	xStr = xStr & ",[左括弧3]"
	xStr = xStr & ",[左括弧4]"
	xStr = xStr & ",[右括弧2]"
	xStr = xStr & ",[右括弧3]"
	xStr = xStr & ",[右括弧4]"
	xStr = xStr & ",[右括弧5]"
	xStr = xStr & ",[計算入力値1]"
	xStr = xStr & ",[計算入力値2]"
	xStr = xStr & ",[計算入力値3]"
	xStr = xStr & ",[計算入力値4]"
	xStr = xStr & ",[計算入力値5]"
	xStr = xStr & ",[計算式]"
	xStr = xStr & ",[端数処理表示区分]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_給与連携DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetWorkPatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
Dim xFlg
Dim xResultCode
Const MIN_PATTERN_NO = 11
	
	afGetPatternCd = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " FROM"
	xStr = xStr & " MT_給与連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] >= " & MIN_PATTERN_NO
	xStr = xStr & " ORDER BY [ﾊﾟﾀｰﾝCD]"
	
        
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGetPatternCd(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		rValue = MIN_PATTERN_NO
		For xIdx = 0 To UBound(xListTbl, 2)
			'Call asOutputDebugModeLogMessage("rValue=" & rValue & ", xListTbl(0, xIdx)=" & xListTbl(0, xIdx))
			If CLng(rValue) < CLng(xListTbl(0, xIdx)) Then
				Exit For
			Else
				rValue = CLng(xListTbl(0, xIdx)) + 1
			End If
		Next
		'Call asOutputDebugModeLogMessage("rValue=" & rValue)
    Case SQL_DATA_NONE
		rValue = MIN_PATTERN_NO
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	
    Dim xResultCode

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
	
        
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetFormatTextList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetFormatTextList = True
	
End Function


Function afGetCaluculateItemNameList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*	関数名			: Function afGetCaluculateItemNameList
'*	機能概要		: 計算View項目リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vViewName：対象Viewﾃｰﾌﾞﾙ名(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetCaluculateItemNameList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " sys.columns.name AS 項目名"
	xSql = xSql & ",sys.columns.column_id AS ソート順"
	xSql = xSql & " FROM sys.columns"
	xSql = xSql & " LEFT JOIN sys.objects"
	xSql = xSql & " ON sys.objects.object_id = sys.columns.object_id"
	xSql = xSql & " WHERE sys.objects.name = ?"
	xSql = xSql & " AND sys.columns.system_type_id IN (56, 60, 106, 108)"
	xSql = xSql & " AND sys.columns.name IN ("
	xSql = xSql & "     SELECT MNT_DLﾊﾟﾀｰﾝ計算項目.View項目名"
	xSql = xSql & "     FROM MNT_DLﾊﾟﾀｰﾝ計算項目)"
	Call xParameterList.AddVarchar(vViewName, 50)	'対象Viewﾃｰﾌﾞﾙ名:Varchar(50)
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT '" & P_CON_LABEL_INPUT & "' AS 項目名"
	xSql = xSql & ",99999 AS ソート順"
	xSql = xSql & " ORDER BY ソート順"
        
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetCaluculateItemNameList(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetCaluculateItemNameList = True
	
End Function

Function afGetSetItemNameList(ByRef rItemName)
'************************************************************************
'*	関数名			: Function afGetSetItemNameList
'*	機能概要		: 勤怠集計_全適用区分まとめ場合のセット項目名の取得処理
'*	引数			: ByRef rItemName：セット項目(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.5  新規作成 by 内田
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListTbl()
	Dim xListCnt
	Dim xIdx
    Dim xResultCode
	
	afGetSetItemNameList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT View項目名 "
	xSql = xSql & "FROM MNT_DLﾊﾟﾀｰﾝ全適用区分まとめ項目 "
    
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xListTbl, "afGetSetItemNameList(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xListTbl, 2)
		    If xIdx = 0 Then
		        rItemName = xListTbl(0, xIdx)
		    Else
		        rItemName = rItemName & "," & xListTbl(0, xIdx)
		    End If
		Next
    Case SQL_DATA_NONE
		Erase xListTbl
		rItemName = ""
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetSetItemNameList = True
	
End Function


Function afMakeWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afMakeWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの作成処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xPatternKbn
Dim xPatternKbnName
Dim xValue
Dim xRecCnt
Dim xResultCode
	
	afMakeWorkPatternDetailList = False
	
	'SQL文
	xStr = "INSERT INTO [WM_給与連携DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[ｼｽﾃﾑ項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[計算View項目名1]"
	xStr = xStr & ",[計算View項目名2]"
	xStr = xStr & ",[計算View項目名3]"
	xStr = xStr & ",[計算View項目名4]"
	xStr = xStr & ",[計算View項目名5]"
	xStr = xStr & ",[計算演算子1]"
	xStr = xStr & ",[計算演算子2]"
	xStr = xStr & ",[計算演算子3]"
	xStr = xStr & ",[計算演算子4]"
	xStr = xStr & ",[左括弧1]"
	xStr = xStr & ",[左括弧2]"
	xStr = xStr & ",[左括弧3]"
	xStr = xStr & ",[左括弧4]"
	xStr = xStr & ",[右括弧2]"
	xStr = xStr & ",[右括弧3]"
	xStr = xStr & ",[右括弧4]"
	xStr = xStr & ",[右括弧5]"
	xStr = xStr & ",[計算入力値1]"
	xStr = xStr & ",[計算入力値2]"
	xStr = xStr & ",[計算入力値3]"
	xStr = xStr & ",[計算入力値4]"
	xStr = xStr & ",[計算入力値5]"
	xStr = xStr & ",[計算式]"
	xStr = xStr & ",[端数処理表示区分]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "'"
	xStr = xStr & ",'" & apstrCreateDate & "'"
	xStr = xStr & ",[MT_給与連携DLﾊﾟﾀｰﾝ詳細].[企業CD]"
	xStr = xStr & ",[MT_給与連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[MT_給与連携DLﾊﾟﾀｰﾝ詳細].[項目型]"
	xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 56 THEN 0 WHEN 60 THEN 0 WHEN 106 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS ｼｽﾃﾑ項目型"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[M_DL項目設定].[項目型] AS [ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[計算View項目名1]"
	xStr = xStr & ",[計算View項目名2]"
	xStr = xStr & ",[計算View項目名3]"
	xStr = xStr & ",[計算View項目名4]"
	xStr = xStr & ",[計算View項目名5]"
	xStr = xStr & ",[計算演算子1]"
	xStr = xStr & ",[計算演算子2]"
	xStr = xStr & ",[計算演算子3]"
	xStr = xStr & ",[計算演算子4]"
	xStr = xStr & ",[左括弧1]"
	xStr = xStr & ",[左括弧2]"
	xStr = xStr & ",[左括弧3]"
	xStr = xStr & ",[左括弧4]"
	xStr = xStr & ",[右括弧2]"
	xStr = xStr & ",[右括弧3]"
	xStr = xStr & ",[右括弧4]"
	xStr = xStr & ",[右括弧5]"
	xStr = xStr & ",[計算入力値1]"
	xStr = xStr & ",[計算入力値2]"
	xStr = xStr & ",[計算入力値3]"
	xStr = xStr & ",[計算入力値4]"
	xStr = xStr & ",[計算入力値5]"
	xStr = xStr & ",[計算式]"
	xStr = xStr & ",[端数処理表示区分]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & " FROM [MT_給与連携DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " LEFT JOIN [MT_給与連携DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " ON [MT_給与連携DLﾊﾟﾀｰﾝ].[企業CD] = [MT_給与連携DLﾊﾟﾀｰﾝ詳細].[企業CD]"
	xStr = xStr & " AND [MT_給与連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [MT_給与連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON sys.objects.name = [MT_給与連携DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " LEFT JOIN sys.columns"
	xStr = xStr & " ON sys.columns.object_id = sys.objects.object_id"
	xStr = xStr & " AND sys.columns.name = [MT_給与連携DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
	xStr = xStr & " LEFT JOIN [M_DL項目設定]"
	xStr = xStr & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [MT_給与連携DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " AND [M_DL項目設定].[項目名] = [MT_給与連携DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
	xStr = xStr & " WHERE [MT_給与連携DLﾊﾟﾀｰﾝ詳細].[企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & " AND [MT_給与連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	
    'INSERT実行    
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afMakeWorkPatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afMakeWorkPatternDetailList = True
	
End Function

Function afUpdateWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColFixType
Dim xColFixValue
Dim xColFormatTarget
Dim xColHasuDispKbn
Dim xRecCnt
Dim xIdx
Dim xResultCode
	
	afUpdateWorkPatternDetailList = False
	
	If CLng(Request("hidPatternDetailListCnt")) > 0 Then '解除時
		For xIdx = 0 To CLng(Request("hidPatternDetailListCnt")) - 1
			
			If Request("hidMeisaiDeleted_" & xIdx) = "1" Then
				'削除する
				
				'SQL文
				xStr = "DELETE FROM [WM_給与連携DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
				xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
				xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
				xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
				
                
                xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateWorkPatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
					    'DBエラー発生時
					    apstrMessage = MSG_ERR001
                    Else
					    'DBエラー発生時
					    apstrMessage = MSG_ERR057
                    End If
					Exit Function
                End Select

			Else
				'更新する
				If IsNumeric(Request("txtOrder_" & xIdx)) Then
					xSortOrder = Request("txtOrder_" & xIdx)
				Else
					xSortOrder = 9999.99
				End If

				'SQL文
				xStr = "UPDATE [WM_給与連携DLﾊﾟﾀｰﾝ詳細] SET"
				xStr = xStr & " [wk項目順] = " & xSortOrder
                If Request("hidStep") <> "3" Then
                    xHeadColName = cfCheckNullToDefault(Request("txtHeadColName_" & xIdx), "'" & Request("txtHeadColName_" & xIdx) & "'", "NULL")
				    xColType = cfNullToZero(Request("selColType_" & xIdx))
				    xColFixType = CLng(cfNullToZero(Request("hidColFixType_" & xIdx)))
				    Select Case xColFixType
				    Case 4
					    xColFixValue = "'" & Request("txtColFixValue_" & xIdx) & "'"
				    Case 0, 5
					    xColFixValue = "NULL"
				    Case Else
					    xColFixValue = "''"
				    End Select

				    xStr = xStr & ",[ﾍｯﾀﾞ項目名] = " & xHeadColName
				    xStr = xStr & ",[項目型] = " & xColType
				    xStr = xStr & ",[固定出力区分] = " & xColFixType
				    xStr = xStr & ",[固定出力内容] = " & xColFixValue
				    xStr = xStr & ",[出力桁数] = " & cfNullToZero(Request("txtColLength_" & xIdx))
				    xStr = xStr & ",[出力小数点桁数] = " & cfNullToZero(Request("txtColScale_" & xIdx))
				    xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = " & cfNullToZero(Request("selColFormat_" & xIdx))
				    xStr = xStr & ",[集計対象] = " & cfNullToDefault(Request("chkIsSummary_" & xIdx), 0)
				    If xColFixType = 0 Then
					    xStr = xStr & ",[変換区分] = '" & cfNullToDefault(Request("selConvertKbn_" & xIdx), "") & "'"
				    End If
				    If xColFixType = 5 Then
					    xStr = xStr & ",[計算View項目名1] = '" & Request("hidCalcName1_" & xIdx) & "'"
					    xStr = xStr & ",[計算View項目名2] = '" & Request("hidCalcName2_" & xIdx) & "'"
					    xStr = xStr & ",[計算View項目名3] = '" & Request("hidCalcName3_" & xIdx) & "'"
					    xStr = xStr & ",[計算View項目名4] = '" & Request("hidCalcName4_" & xIdx) & "'"
					    xStr = xStr & ",[計算View項目名5] = '" & Request("hidCalcName5_" & xIdx) & "'"
					    xStr = xStr & ",[計算演算子1] = " & Request("hidOperater1_" & xIdx)
					    xStr = xStr & ",[計算演算子2] = " & Request("hidOperater2_" & xIdx)
					    xStr = xStr & ",[計算演算子3] = " & Request("hidOperater3_" & xIdx)
					    xStr = xStr & ",[計算演算子4] = " & Request("hidOperater4_" & xIdx)
					    xStr = xStr & ",[左括弧1] = " & Request("hidLeftKakko1_" & xIdx)
					    xStr = xStr & ",[左括弧2] = " & Request("hidLeftKakko2_" & xIdx)
					    xStr = xStr & ",[左括弧3] = " & Request("hidLeftKakko3_" & xIdx)
					    xStr = xStr & ",[左括弧4] = " & Request("hidLeftKakko4_" & xIdx)
					    xStr = xStr & ",[右括弧2] = " & Request("hidRightKakko2_" & xIdx)
					    xStr = xStr & ",[右括弧3] = " & Request("hidRightKakko3_" & xIdx)
					    xStr = xStr & ",[右括弧4] = " & Request("hidRightKakko4_" & xIdx)
					    xStr = xStr & ",[右括弧5] = " & Request("hidRightKakko5_" & xIdx)
					    xStr = xStr & ",[計算入力値1] = " & Request("hidCalcInput1_" & xIdx)
					    xStr = xStr & ",[計算入力値2] = " & Request("hidCalcInput2_" & xIdx)
					    xStr = xStr & ",[計算入力値3] = " & Request("hidCalcInput3_" & xIdx)
					    xStr = xStr & ",[計算入力値4] = " & Request("hidCalcInput4_" & xIdx)
					    xStr = xStr & ",[計算入力値5] = " & Request("hidCalcInput5_" & xIdx)
					    xStr = xStr & ",[計算式] = '" & Request("hidFormula_" & xIdx) & "'"
				    End If
				    xStr = xStr & ",[端数処理桁数] = " & cfNullToZero(Request("selColHasuKetasu_" & xIdx))
				    xStr = xStr & ",[端数処理区分] = " & cfNullToZero(Request("selColHasuShoriKbn_" & xIdx))
                End If

				xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
				xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
				xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
				xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
				
				'UPDATE実行
                xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateWorkPatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
					    'DBエラー発生時
					    apstrMessage = MSG_ERR001
                    Else
					    'DBエラー発生時
					    apstrMessage = MSG_ERR057
                    End If
					Exit Function
                End Select

			End If
		Next
	End If
	
	If CLng(Request("hidAddCount")) > 0 Then '追加時
		For xIdx = 0 To CLng(Request("hidAddCount")) - 1
			xViewColName = Request("hidAddViewColName_" & xIdx)
			If Not(IsEmpty(xViewColName)) And Not(IsNull(xViewColName)) Then
				xColType = cfNullToZero(Request("hidAddColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidAddColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0 Or xColFixType = 5, "NULL", "''")
				xColFormatTarget = cfNullToZero(Request("hidAddFormatTarget_" & xIdx))
				xColHasuDispKbn = cfNullToZero(Request("hidAddHasuDispKbn_" & xIdx))
				If IsNumeric(Request("txtAddOrder_" & xIdx)) Then
					xSortOrder = Request("txtAddOrder_" & xIdx)
				Else
					xSortOrder = 999
				End If
				
				'SQL文
				xStr = "INSERT INTO [WM_給与連携DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & "([SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[企業CD]"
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
				xStr = xStr & ",[ｼｽﾃﾑ項目型]"
				xStr = xStr & ",[変換区分]"
				xStr = xStr & ",[計算View項目名1]"
				xStr = xStr & ",[計算View項目名2]"
				xStr = xStr & ",[計算View項目名3]"
				xStr = xStr & ",[計算View項目名4]"
				xStr = xStr & ",[計算View項目名5]"
				xStr = xStr & ",[計算演算子1]"
				xStr = xStr & ",[計算演算子2]"
				xStr = xStr & ",[計算演算子3]"
				xStr = xStr & ",[計算演算子4]"
	            xStr = xStr & ",[左括弧1]"
	            xStr = xStr & ",[左括弧2]"
	            xStr = xStr & ",[左括弧3]"
	            xStr = xStr & ",[左括弧4]"
	            xStr = xStr & ",[右括弧2]"
	            xStr = xStr & ",[右括弧3]"
	            xStr = xStr & ",[右括弧4]"
	            xStr = xStr & ",[右括弧5]"
	            xStr = xStr & ",[計算入力値1]"
	            xStr = xStr & ",[計算入力値2]"
	            xStr = xStr & ",[計算入力値3]"
	            xStr = xStr & ",[計算入力値4]"
	            xStr = xStr & ",[計算入力値5]"
	            xStr = xStr & ",[計算式]"
	            xStr = xStr & ",[端数処理表示区分]"
	            xStr = xStr & ",[端数処理桁数]"
	            xStr = xStr & ",[端数処理区分]"
				xStr = xStr & ")"
				xStr = xStr & " VALUES "
				xStr = xStr & "('" & apstrSessionId & "'"	'<SESSIONID, varchar(20),>
				xStr = xStr & ",'" & apstrCreateDate & "'"	'<作成日時, varchar(19),>
				xStr = xStr & "," & Request("hidKigyoCd")	'<企業CD, numeric(8,0),>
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
				xStr = xStr & "," & xColType				'<ｼｽﾃﾑ項目型, numeric(1,0),>
				xStr = xStr & ",NULL"						'<変換区分, varchar(4),>
				xStr = xStr & ",NULL"						'<計算View項目名1, varchar(30),>
				xStr = xStr & ",NULL"						'<計算View項目名2, varchar(30),>
				xStr = xStr & ",NULL"						'<計算View項目名3, varchar(30),>
				xStr = xStr & ",NULL"						'<計算View項目名4, varchar(30),>
				xStr = xStr & ",NULL"						'<計算View項目名5, varchar(30),>
				xStr = xStr & ",0"							'<計算演算子1, numeric(1,0),>
				xStr = xStr & ",0"							'<計算演算子2, numeric(1,0),>
				xStr = xStr & ",0"							'<計算演算子3, numeric(1,0),>
				xStr = xStr & ",0"							'<計算演算子4, numeric(1,0),>
				xStr = xStr & ",0"							'<左括弧1, numeric(1,0),>
				xStr = xStr & ",0"							'<左括弧2, numeric(1,0),>
				xStr = xStr & ",0"							'<左括弧3, numeric(1,0),>
				xStr = xStr & ",0"							'<左括弧4, numeric(1,0),>
				xStr = xStr & ",0"							'<右括弧2, numeric(1,0),>
				xStr = xStr & ",0"							'<右括弧3, numeric(1,0),>
				xStr = xStr & ",0"							'<右括弧4, numeric(1,0),>
				xStr = xStr & ",0"							'<右括弧5, numeric(1,0),>
				xStr = xStr & ",0"							'<計算入力値1, numeric(9,2),>
				xStr = xStr & ",0"							'<計算入力値2, numeric(9,2),>
				xStr = xStr & ",0"							'<計算入力値3, numeric(9,2),>
				xStr = xStr & ",0"							'<計算入力値4, numeric(9,2),>
				xStr = xStr & ",0"							'<計算入力値5, numeric(9,2),>
				xStr = xStr & ",NULL"						'<計算式, varchar(25),>
				xStr = xStr & "," & xColHasuDispKbn			'<端数処理表示区分, numeric(1,0),>
				xStr = xStr & ",0"							'<端数処理桁数, numeric(1,0),>
				xStr = xStr & ",0"							'<端数処理区分, numeric(1,0),>
				xStr = xStr & ")"
				
				'INSERT実行
                xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateWorkPatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
					    'DBエラー発生時
					    apstrMessage = MSG_ERR001
                    Else
					    'DBエラー発生時
					    apstrMessage = MSG_ERR057
                    End If
					Exit Function
                End Select

			End If
		Next
	End If
	
	'ソートする
	'SQL文
	xStr = "UPDATE [WM_給与連携DLﾊﾟﾀｰﾝ詳細] SET"
	xStr = xStr & " [項目CD] = TMP.項目順"
	xStr = xStr & ",[wk項目順] = TMP.項目順"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & "SELECT"
	xStr = xStr & " RANK() OVER (ORDER BY [wk項目順],[対象View項目名],[項目CD]) 項目順"
	xStr = xStr & ",[SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & " FROM [WM_給与連携DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & " AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & " AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [WM_給与連携DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
	xStr = xStr & " AND [WM_給与連携DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
	xStr = xStr & " AND [WM_給与連携DLﾊﾟﾀｰﾝ詳細].[企業CD] = TMP.[企業CD]"
	xStr = xStr & " AND [WM_給与連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = TMP.[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " AND [WM_給与連携DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
	xStr = xStr & " AND [WM_給与連携DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
	
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateWorkPatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afUpdateWorkPatternDetailList = True
	
End Function

Function afInsertPatternData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternData
'*	機能概要		: 複写時、給与連携DLﾊﾟﾀｰﾝデータの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*		    		: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afInsertPatternData = False
	
	'SQL文
	xStr = "INSERT INTO [MT_給与連携DLﾊﾟﾀｰﾝ]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[特定ﾕｰｻﾞID]"
	xStr = xStr & ",[給与ｿﾌﾄCD]"
	xStr = xStr & ",[区分]"
	xStr = xStr & ",[勤怠ﾊﾟﾀｰﾝ]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & " VALUES "
	xStr = xStr & "(" & Session("WK_ComCd")							'<企業CD, numeric(8,0),>
	xStr = xStr & "," & Session("WK_BrcCd")							'<店舗CD, numeric(4,0),>
	xStr = xStr & ",'" & SESSION("LogonID") & "'"					'<特定ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",0"												'<給与ｿﾌﾄCD, numeric(4,0),>
	xStr = xStr & "," & Request("hidType")							'<区分, numeric(1,0),>
	xStr = xStr & "," & Request("hidWorkType")						'<勤怠ﾊﾟﾀｰﾝ, numeric(1,0),>
	xStr = xStr & "," & vPatternCd									'<ﾊﾟﾀｰﾝCD, numeric(4,0),>
	xStr = xStr & ",'" & Request("txtDLPatternName") & "'"			'<ﾊﾟﾀｰﾝ名称, varchar(50),>
	xStr = xStr & "," & Request("rdoOutputType")					'<出力形式, numeric(1,0),>
	xStr = xStr & "," & cfNullToZero(Request("chkOutputHeader"))	'<ﾍｯﾀﾞ出力有無, numeric(1,0),>
	xStr = xStr & ",0"												'<表示順, numeric(4,0),>
	xStr = xStr & "," & Request("rdoDLTarget")						'<DL対象, numeric(1,0),>
	xStr = xStr & ",'" & Request("txtDLFileName") & "'"				'<DLﾌｧｲﾙ名, varchar(50),>
	xStr = xStr & ",'" & Request("hidViewName") & "'"				'<対象Viewﾃｰﾌﾞﾙ名, varchar(50),>
	xStr = xStr & ",'" & SESSION("LogonID") & "'"					'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDateTime() & "'"						'<更新日付, varchar(19),>
	xStr = xStr & ")"
	
    'INSERT実行    
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertPatternData(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
        Exit Function
    End Select
	
	afInsertPatternData = True
	
End Function

Function afInsertPatternDetailList(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternDetailList
'*	機能概要		: 編集時、給与連携DLﾊﾟﾀｰﾝ詳細データの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xRecCnt
Dim xResultCode
	
	afInsertPatternDetailList = False
	
	'SQL文
	xStr = "INSERT INTO [MT_給与連携DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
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
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[計算View項目名1]"
	xStr = xStr & ",[計算View項目名2]"
	xStr = xStr & ",[計算View項目名3]"
	xStr = xStr & ",[計算View項目名4]"
	xStr = xStr & ",[計算View項目名5]"
	xStr = xStr & ",[計算演算子1]"
	xStr = xStr & ",[計算演算子2]"
	xStr = xStr & ",[計算演算子3]"
	xStr = xStr & ",[計算演算子4]"
	xStr = xStr & ",[左括弧1]"
	xStr = xStr & ",[左括弧2]"
	xStr = xStr & ",[左括弧3]"
	xStr = xStr & ",[左括弧4]"
	xStr = xStr & ",[右括弧2]"
	xStr = xStr & ",[右括弧3]"
	xStr = xStr & ",[右括弧4]"
	xStr = xStr & ",[右括弧5]"
	xStr = xStr & ",[計算入力値1]"
	xStr = xStr & ",[計算入力値2]"
	xStr = xStr & ",[計算入力値3]"
	xStr = xStr & ",[計算入力値4]"
	xStr = xStr & ",[計算入力値5]"
	xStr = xStr & ",[計算式]"
	xStr = xStr & ",[端数処理表示区分]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " " & Session("WK_ComCd")
	xStr = xStr & "," & vPatternCd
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
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[計算View項目名1]"
	xStr = xStr & ",[計算View項目名2]"
	xStr = xStr & ",[計算View項目名3]"
	xStr = xStr & ",[計算View項目名4]"
	xStr = xStr & ",[計算View項目名5]"
	xStr = xStr & ",[計算演算子1]"
	xStr = xStr & ",[計算演算子2]"
	xStr = xStr & ",[計算演算子3]"
	xStr = xStr & ",[計算演算子4]"
	xStr = xStr & ",[左括弧1]"
	xStr = xStr & ",[左括弧2]"
	xStr = xStr & ",[左括弧3]"
	xStr = xStr & ",[左括弧4]"
	xStr = xStr & ",[右括弧2]"
	xStr = xStr & ",[右括弧3]"
	xStr = xStr & ",[右括弧4]"
	xStr = xStr & ",[右括弧5]"
	xStr = xStr & ",[計算入力値1]"
	xStr = xStr & ",[計算入力値2]"
	xStr = xStr & ",[計算入力値3]"
	xStr = xStr & ",[計算入力値4]"
	xStr = xStr & ",[計算入力値5]"
	xStr = xStr & ",[計算式]"
	xStr = xStr & ",[端数処理表示区分]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_給与連携DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertPatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
        Exit Function
    End Select
	
	afInsertPatternDetailList = True
	
End Function

Function afUpdatePatternData()
'************************************************************************
'*	関数名			: Function afUpdatePatternData
'*	機能概要		: 給与連携DLﾊﾟﾀｰﾝデータの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afUpdatePatternData = False
	
	'SQL文
	xStr = "UPDATE [MT_給与連携DLﾊﾟﾀｰﾝ] SET"
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称] = '" & Request("txtDLPatternName") & "'"
	xStr = xStr & ",[出力形式] = " & Request("rdoOutputType")
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無] = " & cfNullToZero(Request("chkOutputHeader"))
	xStr = xStr & ",[DL対象] = " & Request("rdoDLTarget")
	xStr = xStr & ",[DLﾌｧｲﾙ名] = '" & Request("txtDLFileName") & "'"
	xStr = xStr & ",[ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	xStr = xStr & ",[更新日付] = '" & cfSetDateTime() & "'"
	xStr = xStr & " WHERE [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdatePatternData(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
        Exit Function
    End Select
	
	afUpdatePatternData = True
	
End Function

Function afDeletePatternData()
'************************************************************************
'*	関数名			: Function afDeletePatternData
'*	機能概要		: 給与連携DLﾊﾟﾀｰﾝデータの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*			    	: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDeletePatternData = False
	
	'SQL文
	xStr = "DELETE FROM [MT_給与連携DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	
    'DELETE実行   
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeletePatternData(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		Exit Function
    End Select
	
	afDeletePatternData = True
	
End Function

Function afDeletePatternDetailList()
'************************************************************************
'*	関数名			: Function afDeletePatternDetailList
'*	機能概要		: 給与連携DLﾊﾟﾀｰﾝ詳細データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDeletePatternDetailList = False
	
	'SQL文
	xStr = "DELETE FROM [MT_給与連携DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [企業CD] = " & Request("hidKigyoCd")
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
	
    'DELETE実行    
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeletePatternDetailList(pattern_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		Exit Function
    End Select
	
	afDeletePatternDetailList = True
	
End Function
%>
