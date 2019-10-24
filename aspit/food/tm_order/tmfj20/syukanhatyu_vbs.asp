<!-- syukanhatyu_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim aparrSyukanList()		'リスト配列
	Dim aparrSyukanListCnt		'リスト配列件数
	
	Dim aparrSyukanHyojiKanouList()		'表示可能項目リスト配列（左）
	Dim aparrSyukanHyojiKanouListCnt	'表示可能項目リスト配列件数（左）
	
	Dim aparrSyukanHyojiList()		'表示項目リスト配列（右）
	Dim aparrSyukanHyojiListCnt		'表示項目リスト配列件数（右）
	
	Dim apstrSyukanTekiyouFlug 		'摘要フラグ
	Dim apSyukanCheckFlug			'0:表示項目設定を行う、1:標準項目表示
	
	
Sub asInitialize_Syukan()
'************************************************************************
'*  関数名      : Sub asInitialize_Syukan()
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
	Select Case cfIsExistData_Param(xSql, xParameterList, "asInitialize_Syukan(syukanhatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apstrSyukanTekiyouFlug = False	'摘要を表示しない
	Case Else
		'SQL_SUCCESS
		apstrSyukanTekiyouFlug = True	'摘要を表示する
	End Select
	Set xParameterList = Nothing

End Sub


Sub asInitialize_HatyuHyojiKoumoku_Syukan()
'************************************************************************
'*  関数名      : Sub asInitialize_HatyuHyojiKoumoku_Syukan()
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
	xSql = xSql & " 		,(CASE  WHEN M_企業別週間発注表示項目設定.項目ID Is Null THEN 0 ELSE 1  END) as 追加区分 "
	xSql = xSql & " FROM 	MNT_発注表示項目"
	
	xSql = xSql & " LEFT JOIN M_企業別週間発注表示項目設定 "
	xSql = xSql & "        ON MNT_発注表示項目.項目ID = M_企業別週間発注表示項目設定.項目ID "
	xSql = xSql & "       AND M_企業別週間発注表示項目設定.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	xSql = xSql & " WHERE MNT_発注表示項目.表示区分 = 1 "
	xSql = xSql & "   AND MNT_発注表示項目.発注週間入力区分 = 1 "
	If Not(apstrSyukanTekiyouFlug) Then
		xSql = xSql & " AND 	MNT_発注表示項目.項目ID <> ? "
			Call xParameterList.AddNumeric(P_CON_SYUUKAN_KOUMOKU_ID_TEKIYO, 2, 0)
	End If
	xSql = xSql & " ORDER BY MNT_発注表示項目.表示順 "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrSyukanHyojiKanouListCnt, aparrSyukanHyojiKanouList, "asInitialize_HatyuHyojiKoumoku_Syukan(syukanhatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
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


Sub asInitialize_HyojiKoumoku_Syukan()
'************************************************************************
'*  関数名      : Sub asInitialize_HyojiKoumoku_Syukan()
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
	xSql = xSql & " 		 M_企業別週間発注表示項目設定.項目ID "
	xSql = xSql & " 		,M_企業別週間発注表示項目設定.表示順 "
	xSql = xSql & " 		,MNT_発注表示項目.表示項目名 "
	xSql = xSql & "   FROM 	 M_企業別週間発注表示項目設定 "
	xSql = xSql & " LEFT JOIN MNT_発注表示項目 "
	xSql = xSql & " 	   ON M_企業別週間発注表示項目設定.項目ID = MNT_発注表示項目.項目ID "	
	
	xSql = xSql & " WHERE M_企業別週間発注表示項目設定.企業CD = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY M_企業別週間発注表示項目設定.表示順 "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrSyukanHyojiListCnt, aparrSyukanHyojiList, "asInitialize_HyojiKoumoku_Syukan(syukanhatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apSyukanCheckFlug = 0
		Set xParameterList = Nothing
		'標準表示項目データを抽出
		asInitialize_HyojiKoumoku_Hyojun_Syukan()
		Exit Sub
	Case Else
		'SQL_SUCCESS
		apSyukanCheckFlug = 1

	End Select
	Set xParameterList = Nothing
	
End Sub


Sub asInitialize_HyojiKoumoku_Hyojun_Syukan()
'************************************************************************
'*  関数名      : Sub asInitialize_HyojiKoumoku_Hyojun_Syukan()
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
	xSql = xSql & "   AND 	 MNT_発注表示項目.発注週間入力区分 = 1 "
	xSql = xSql & "   AND 	 MNT_発注表示項目.標準表示項目区分 <> 0 "
	xSql = xSql & " ORDER BY MNT_発注表示項目.表示順 "
	
	'SQL実行
Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrSyukanHyojiListCnt, aparrSyukanHyojiList, "asInitialize_HyojiKoumoku_Hyojun_Syukan(syukanhatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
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



Sub asZenbumon_Check_Syukan()
'************************************************************************
'*  関数名      : Sub asZenbumon_Check_Syukan()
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
Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrSyukanListCnt, aparrSyukanList, "asZenbumon_Check_Syukan(syukanhatyu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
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
