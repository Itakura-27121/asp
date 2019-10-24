<!-- hatyu_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim aparrHatyuList()		'リスト配列
	Dim aparrHatyuListCnt		'リスト配列件数
	
	Dim aparrHyojiKanouList()	'表示可能項目リスト配列（左）
	Dim aparrHyojiKanouListCnt	'表示可能項目リスト配列件数（左）
	
	Dim aparrHyojiList()		'表示項目リスト配列（右）
	Dim aparrHyojiListCnt		'表示項目リスト配列件数（右）
	
	Dim apstrTekiyouFlug 		'摘要フラグ
	Dim apCheckFlug				'0:表示項目設定を行う、1:標準項目表示
	
	
Sub asInitialize_Hatyu()
'************************************************************************
'*  関数名      : Sub asInitialize_Hatyu()
'*  機能概要    : 「摘要」の表示可否判定
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 	  企業CD "
	xSql = xSql & " FROM  M_摘要管理"
	xSql = xSql & " WHERE 企業CD = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " AND 摘要区分 <> 0" 

	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "asInitialize_Hatyu(hatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apstrTekiyouFlug = False	'摘要を表示しない
	Case Else
		'SQL_SUCCESS
		apstrTekiyouFlug = True		'摘要を表示する
	End Select
	Set xParameterList = Nothing

End Sub


Sub asInitialize_HatyuHyojiKoumoku()
'************************************************************************
'*  関数名      : Sub asInitialize_HatyuHyojiKoumoku()
'*  機能概要    : MNT_発注表示項目の存在チェック
'*  引数        :
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 		 MNT_発注表示項目.項目ID "
	xSql = xSql & " 		,MNT_発注表示項目.表示順 "
	xSql = xSql & " 		,MNT_発注表示項目.表示項目名 "
	xSql = xSql & " 		,MNT_発注表示項目.項目説明divID "
	xSql = xSql & " 		,MNT_発注表示項目.標準表示項目区分 "
	xSql = xSql & " 		,MNT_発注表示項目.選択必須項目区分 "
	xSql = xSql & " 		,(CASE  WHEN M_企業別発注表示項目設定.項目ID Is Null THEN 0 ELSE 1  END) as 追加区分 "
	xSql = xSql & " FROM 	MNT_発注表示項目"
	
	xSql = xSql & " LEFT JOIN M_企業別発注表示項目設定 "
	xSql = xSql & "        ON MNT_発注表示項目.項目ID = M_企業別発注表示項目設定.項目ID "
	xSql = xSql & "       AND M_企業別発注表示項目設定.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	xSql = xSql & " WHERE MNT_発注表示項目.表示区分 = 1 "
	xSql = xSql & "   AND MNT_発注表示項目.発注週間入力区分 = 0 "
	If Not(apstrTekiyouFlug) Then
		xSql = xSql & " AND 	MNT_発注表示項目.項目ID <> ? "
			Call xParameterList.AddNumeric(P_CON_KOUMOKU_ID_TEKIYO, 2, 0)
	End If
	xSql = xSql & " ORDER BY MNT_発注表示項目.表示順 "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrHyojiKanouListCnt, aparrHyojiKanouList, "asInitialize_HatyuHyojiKoumoku(hatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 1	'表示可能項目が登録されていません
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
End Sub


Sub asInitialize_HyojiKoumoku()
'************************************************************************
'*  関数名      : Sub asInitialize_HyojiKoumoku()
'*  機能概要    : 表示項目の表示
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 		 M_企業別発注表示項目設定.項目ID "
	xSql = xSql & " 		,M_企業別発注表示項目設定.表示順 "
	xSql = xSql & " 		,MNT_発注表示項目.表示項目名 "
	xSql = xSql & " FROM 	M_企業別発注表示項目設定 "
	
	xSql = xSql & " LEFT JOIN MNT_発注表示項目 "
	xSql = xSql & " 	   ON M_企業別発注表示項目設定.項目ID = MNT_発注表示項目.項目ID "	
	
	xSql = xSql & " WHERE M_企業別発注表示項目設定.企業CD = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY M_企業別発注表示項目設定.表示順 "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrHyojiListCnt, aparrHyojiList, "asInitialize_HyojiKoumoku(hatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apCheckFlug = 0
		Set xParameterList = Nothing
		'標準表示項目データを抽出
		asInitialize_HyojiKoumoku_Hyojun()
		Exit Sub
	Case Else
		'SQL_SUCCESS
		apCheckFlug = 1

	End Select
	Set xParameterList = Nothing
	
End Sub


Sub asInitialize_HyojiKoumoku_Hyojun()
'************************************************************************
'*  関数名      : Sub asInitialize_HyojiKoumoku_Hyojun()
'*  機能概要    : 表示項目の標準表示項目表示
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 		 MNT_発注表示項目.項目ID "
	xSql = xSql & " 		,MNT_発注表示項目.表示順 "
	xSql = xSql & " 		,MNT_発注表示項目.表示項目名 "

	xSql = xSql & " FROM 	 MNT_発注表示項目"
	xSql = xSql & " WHERE 	 MNT_発注表示項目.表示区分 = 1 "
	xSql = xSql & "   AND 	 MNT_発注表示項目.発注週間入力区分 = 0 "
	xSql = xSql & "   AND 	 MNT_発注表示項目.標準表示項目区分 <> 0 "
	xSql = xSql & " ORDER BY MNT_発注表示項目.表示順 "
	
	'SQL実行
Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrHyojiListCnt, aparrHyojiList, "asInitialize_HyojiKoumoku_Hyojun(hatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE

	Case Else
		'SQL_SUCCESS

	End Select
	Set xParameterList = Nothing

End Sub



Sub asZenbumon_Check()
'************************************************************************
'*  関数名      : Sub asZenbumon_Check()
'*  機能概要    : 発注基本設定の複数部門発注機能の入力チェック
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT  複数部門発注機能 "
	xSql = xSql & "   FROM 	M_発注ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "  WHERE  企業CD = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	'SQL実行
Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrHatyuListCnt, aparrHatyuList, "asZenbumon_Check(hatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS

	End Select
	Set xParameterList = Nothing

End Sub
%>
