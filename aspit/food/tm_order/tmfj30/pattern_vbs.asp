<!-- pattern_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintPattern_MaxCount			'データ表示件数
	Dim aplngPattern_RcdNumber			'データレコード位置
	Dim apintPattern_RcdCount			'データ数
	Dim apstrPattern_ListTbl()			'データリスト
	Dim apintPattern_SearchResult		'データ検索結果
	Dim apstrPattern_NowTime            '現在処理時刻

Function afSelectList_Pattern(ByVal vintPageHoukou, ByVal vintMaxCount, ByRef rlngRcdNumber, ByRef rintRcdCount, ByRef rstrListTbl(), ByVal vstrLogName, ByVal varrayDetailSearch, ByVal vintProcType)
'************************************************************************
'*  関数名      : Function afSelectList_Pattern()
'*  機能概要    : 明細部分画面表示用データ取得処理(WKテーブル作成・取得)
'*  引数        : ByVal vintPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vintMaxCount   : データ表示件数(IN)
'*              : ByRef rlngRcdNumber  : データレコード位置(IN/OUT)
'*              : ByRef rintRcdCount   : データ数(OUT)
'*              : ByRef rstrListTbl    : データリスト(OUT)
'*              : ByVal vstrLogName    : ログ名称(IN)
'*              : ByVal varrayDetailSearch    : 引継値配列(IN)ByVal vintProcType
'*              : ByVal vintProcType   : 処理内容フラグ：0→検索処理、1：ページ遷移処理(IN)
'*  戻り値      : データ検索結果（SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時、…など）
'*  備考        :
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Dim apstrSearchFlag
	Dim apintDisNumber
	Dim apstrCodeStart
	Dim apstrCodeStop
	Dim apintCodeKubun
	Dim apstrName
	Dim apintConf
	Dim xRecCnt
	Dim xIdx
	Dim xDataCnt
	
	Dim xArray      '仕入先CD複数指定時格納配列
	Dim xValue
	
	afSelectList_Pattern = P_CON_MEISAI_KENSAKU_ERROR

    apstrSearchFlag = varrayDetailSearch(0)
    apintDisNumber = varrayDetailSearch(1)
    apstrCodeStart = varrayDetailSearch(2)
    apstrCodeStop = varrayDetailSearch(3)
    apintCodeKubun = varrayDetailSearch(4)
    apstrName = varrayDetailSearch(5)
    apintConf = varrayDetailSearch(6)
    	
    objConn.BeginTrans	            'トランザクション開始
    
    apstrPattern_NowTime = varrayDetailSearch(7)

    If vintProcType = 0 Then
        '検索実行時のみWKテーブル削除、登録処理を行う
        ''### 表示用WKデータ削除
	    Set xParameterList = New ParameterList
	    xSql = " DELETE FROM WTM_食材登録ルール"
        xSql = xSql & " WHERE SESSIONID = ? "
        xSql = xSql & "   AND 作成日時 = ? "
        Call xParameterList.AddVarchar(SESSION.SessionID, 20) 'セッションID
        Call xParameterList.AddVarchar(apstrPattern_NowTime, 19) '日時
    	
	    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afSelectList_Pattern(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            Exit Function
        End If

        Set xParameterList = Nothing
        ''### 表示用WKデータ削除
    	
        ''### 表示用WKデータ登録
        
        Set xParameterList = New ParameterList
        
        'M_食材登録ルールに"企業基本設定"が存在するか
	    xSql = ""
        xSql = xSql & " SELECT 企業CD"
        xSql = xSql & " FROM M_食材登録ルール "
        xSql = xSql & " WHERE M_食材登録ルール.企業CD = ?"
        xSql = xSql & "   AND M_食材登録ルール.仕入先CD = 0"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD

	    'SQL実行
	    Select Case cfIsExistData_Param(xSql, xParameterList, "afSelectList_Pattern(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
            Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            Exit Function
	    Case SQL_DATA_NONE
	        xDataCnt = 1
	    Case Else
		    'SQL_SUCCESS
	        xDataCnt = 2
	    End Select

        xParameterList.Clear()

	    xSql = " INSERT INTO WTM_食材登録ルール ("
        xSql = xSql & " SESSIONID,"
        xSql = xSql & " 作成日時,"
        xSql = xSql & " 企業CD,"
        xSql = xSql & " 仕入先CD,"
        xSql = xSql & " 仕入先名称,"
        xSql = xSql & " 設定)"
        xSql = xSql & " "
        ''企業基本設定
        xSql = xSql & " SELECT "
        xSql = xSql & " ?,"
        xSql = xSql & " ?,"
        xSql = xSql & " ?,"
        Call xParameterList.AddVarchar(SESSION.SessionID, 20)       'セッションID
        Call xParameterList.AddVarchar(apstrPattern_NowTime, 19)    '日時
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        xSql = xSql & " 0,"
        xSql = xSql & " '企業基本設定',"
        xSql = xSql & " ?"
        Call xParameterList.AddNumeric(xDataCnt, 1, 0)              '設定
        Select Case apintConf
        Case 1  '設定済み
            xSql = xSql & " WHERE EXISTS ("
            xSql = xSql & "     SELECT 'X' "
            xSql = xSql & "     FROM M_食材登録ルール "
            xSql = xSql & "     WHERE M_食材登録ルール.企業CD = ? "
            xSql = xSql & "       AND M_食材登録ルール.仕入先CD = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD
            xSql = xSql & "     ) "
        Case 2  '未設定
            xSql = xSql & " WHERE NOT EXISTS ("
            xSql = xSql & "     SELECT 'X' "
            xSql = xSql & "     FROM M_食材登録ルール "
            xSql = xSql & "     WHERE M_食材登録ルール.企業CD = ? "
            xSql = xSql & "       AND M_食材登録ルール.仕入先CD = 0 "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD
            xSql = xSql & "     ) "
        End Select        
        ''データすべて
        xSql = xSql & " UNION "
        xSql = xSql & " SELECT "
        xSql = xSql & " ?,"
        xSql = xSql & " ?,"
        Call xParameterList.AddVarchar(SESSION.SessionID, 20) 'セッションID
        Call xParameterList.AddVarchar(apstrPattern_NowTime, 19) '日時
        xSql = xSql & " M_企業仕入先.企業CD,"
        xSql = xSql & " M_企業仕入先.仕入先CD,"
        xSql = xSql & " M_企業仕入先.仕入先略称,"
        Select Case apintConf
        Case 1  '設定済み
            xSql = xSql & " 2"
            xSql = xSql & " FROM M_企業仕入先"
            xSql = xSql & " INNER JOIN M_食材登録ルール"
            xSql = xSql & "     ON M_食材登録ルール.企業CD = M_企業仕入先.企業CD"
            xSql = xSql & "    AND M_食材登録ルール.仕入先CD = M_企業仕入先.仕入先CD"
            xSql = xSql & " WHERE M_企業仕入先.企業CD = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD
        Case 2  '未設定
            xSql = xSql & " 1"
            xSql = xSql & " FROM M_企業仕入先"
            xSql = xSql & " WHERE M_企業仕入先.企業CD = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD
            xSql = xSql & " AND NOT EXISTS ("
            xSql = xSql & "     SELECT 'X' "
            xSql = xSql & "     FROM M_食材登録ルール "
            xSql = xSql & "     WHERE M_食材登録ルール.企業CD = M_企業仕入先.企業CD "
            xSql = xSql & "       AND M_食材登録ルール.仕入先CD = M_企業仕入先.仕入先CD "
            xSql = xSql & "       AND M_食材登録ルール.企業CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD
            xSql = xSql & "     ) "
        Case 3  '全て
            xSql = xSql & " CASE WHEN M_食材登録ルール.仕入先CD IS NULL THEN 1 ELSE 2 END"
            xSql = xSql & " FROM M_企業仕入先"
            xSql = xSql & " LEFT JOIN M_食材登録ルール"
            xSql = xSql & "     ON M_食材登録ルール.企業CD = M_企業仕入先.企業CD"
            xSql = xSql & "    AND M_食材登録ルール.仕入先CD = M_企業仕入先.仕入先CD"
            xSql = xSql & " WHERE M_企業仕入先.企業CD = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD
        End Select
        '初期表示以外は出力条件を付加
    	If apstrSearchFlag = "OK" Then
	        ''仕入先コード
	        Select Case apintCodeKubun
	            Case 1
	                If apstrCodeStart <> "" Then
	                    xSql = xSql & " AND M_企業仕入先.仕入先CD = ?"
	                    Call xParameterList.AddNumeric(apstrCodeStart, 8, 0)        '仕入先CD
	                End If
	            Case 2
	                If apstrCodeStart <> "" Then
	                    xArray = Split(apstrCodeStart, vbLf)
	                    xSql = xSql & " AND M_企業仕入先.仕入先CD in ("
	                    For xIdx = 0 To UBound(xArray)
		                    If xIdx > 0 Then
			                    xSql = xSql & ", ?"
		                    Else
			                    xSql = xSql & "?"
		                    End If
		                    xValue = CLng(xArray(xIdx))
		                    Call xParameterList.AddNumeric(xValue, 8, 0)    '仕入先CD
	                    Next
	                    xSql = xSql & ")"
	                End If
	            Case 3
	                If apstrCodeStart <> "" Then
	                    xSql = xSql & " AND M_企業仕入先.仕入先CD like ? "
	                    Call xParameterList.AddVarchar(apstrCodeStart & "%", 9)     '仕入先CD
	                End If
	            Case 4
	                If apstrCodeStart <> "" And  apstrCodeStop <> "" Then
	                    xSql = xSql & " AND M_企業仕入先.仕入先CD Between ? AND ?"
	                    Call xParameterList.AddNumeric(apstrCodeStart, 8, 0)        '仕入先CD
	                    Call xParameterList.AddNumeric(apstrCodeStop, 8, 0)         '仕入先CD
	                ElseIf apstrCodeStart <> "" And  apstrCodeStop = "" Then
	                    xSql = xSql & " AND M_企業仕入先.仕入先CD >= ?"
	                    Call xParameterList.AddNumeric(apstrCodeStart, 8, 0)        '仕入先CD
	                ElseIf apstrCodeStart = "" And  apstrCodeStop <> "" Then
	                    xSql = xSql & " AND M_企業仕入先.仕入先CD <= ?"
	                    Call xParameterList.AddNumeric(apstrCodeStop, 8, 0)         '仕入先CD
	                End If
	        End Select
    	    
    	    
	        ''仕入先名称
	        If apstrName <> "" Then
	            xSql = xSql & " AND M_企業仕入先.仕入先略称 like ?"
	            Call xParameterList.AddVarchar("%" & apstrName & "%", 32)           '仕入先略称
	        End If
    	End If

        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afSelectList_Pattern(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            Exit Function
        End If

        Set xParameterList = Nothing
    	
        ''###　表示用WKデータ登録
	End If
	
''###　表示用WKデータ取得
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT 仕入先CD,仕入先名称,設定" 
	xSql = xSql & " FROM WTM_食材登録ルール"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND SESSIONID = ?"
	xSql = xSql & " AND 作成日時 = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	Call xParameterList.AddVarchar(SESSION.SessionID, 20)       'セッションID
	Call xParameterList.AddVarchar(apstrPattern_NowTime, 19)    '日時
	
	'SQL実行
	Select Case cfMkSearchTbl_Param(xSql, xParameterList, vintPageHoukou, vintMaxCount, rlngRcdNumber, rintRcdCount, rstrListTbl, "afSelectList_Pattern(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        objConn.RollbackTrans           'ロールバック

    Case SQL_DATA_NONE
    	afSelectList_Pattern = P_CON_MEISAI_KENSAKU_NONE
        objConn.RollbackTrans           'ロールバック

    Case Else
    	afSelectList_Pattern = P_CON_MEISAI_KENSAKU_SUCCESS
        objConn.CommitTrans             'コミット

	End Select
	
''###　表示用WKデータ取得

	Set xParameterList = Nothing

End Function
%>