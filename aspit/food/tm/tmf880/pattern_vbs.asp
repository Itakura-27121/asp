<!-- pattern_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintPattern_MaxCount			'データ表示件数
	Dim aplngPattern_RcdNumber			'データレコード位置
	Dim apintPattern_RcdCount			'データ数
	Dim apstrPattern_ListTbl()			'データリスト
	Dim apintPattern_SearchResult		'データ検索結果
	
Sub asInitialize_Pattern()
'************************************************************************
'*  関数名      : Sub asInitialize_Pattern()
'*  機能概要    : パターン設定画面の初期処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	
	'--------------------------------------------------
	'【tmf880】前画面からの引継値を取得
	'--------------------------------------------------
	apintPattern_MaxCount	= cfRequestToCInt("selMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngPattern_RcdNumber	= 0
	
	
	
	'--------------------------------------------------
	' 【tmf880】パターン設定画面表示用データを取得
	'--------------------------------------------------
	apintPattern_SearchResult = afSelectList_Pattern(0, _
													 apintPattern_MaxCount, _
													 aplngPattern_RcdNumber, _
													 apintPattern_RcdCount, _
													 apstrPattern_ListTbl, _
													 apstrLogName)
	
End Sub

Function afSelectList_Pattern(ByVal vintPageHoukou, ByVal vintMaxCount, ByRef rlngRcdNumber, ByRef rintRcdCount, ByRef rstrListTbl(), ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afSelectList_Pattern()
'*  機能概要    : パターン設定画面表示用データ取得処理
'*  引数        : ByVal vintPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vintMaxCount   : データ表示件数(IN)
'*              : ByRef rlngRcdNumber  : データレコード位置(IN/OUT)
'*              : ByRef rintRcdCount   : データ数(OUT)
'*              : ByRef rstrListTbl    : データリスト(OUT)
'*              : ByVal vstrLogName    : ログ名称(IN)
'*  戻り値      : データ検索結果（SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時、…など）
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " パターン.[ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",パターン.[ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",ISNULL([M_給与ｿﾌﾄ].[給与ｿﾌﾄ名称], 'その他') AS 給与ｿﾌﾄ名称"
	xSql = xSql & ",CASE WHEN パターン.[特定ﾕｰｻﾞID] = ? THEN 1 ELSE 0 END AS チェック"	'プロトタイプにつきダミーの値
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'特定ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & " FROM [MT_給与連携DLﾊﾟﾀｰﾝ] AS パターン WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_給与ｿﾌﾄ] WITH(NOLOCK)"
	xSql = xSql & " ON [M_給与ｿﾌﾄ].[給与ｿﾌﾄCD] = パターン.[給与ｿﾌﾄCD]"
	xSql = xSql & " WHERE 区分 = 2"
	xSql = xSql & " AND (パターン.[企業CD] = 0"
	xSql = xSql & " OR (パターン.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)				'企業CD…Numeric(8, 0)
	xSql = xSql & " AND (パターン.[DL対象] = 0"
	xSql = xSql & " OR (パターン.[DL対象] = 1 AND パターン.[店舗CD] = ?)"
	Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)		'店舗CD…Numeric(4, 0)
	xSql = xSql & " OR (パターン.[DL対象] = 2 AND パターン.[特定ﾕｰｻﾞID] = ?)"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'特定ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [企業CD] DESC"
	xSql = xSql & ",[DL対象] DESC"
	xSql = xSql & ",[表示順]"
	xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ""
	'SQL実行
	afSelectList_Pattern = cfMkSearchTbl_Param(xSql, _
											  xParameterList, _
											  vintPageHoukou, _
											  vintMaxCount, _
											  rlngRcdNumber, _
											  rintRcdCount, _
											  rstrListTbl, _
											  "afSelectList_Pattern(pattern_vbs.asp)", _
											  vstrLogName, _
											  apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function
%>
