<!-- hacchuBunruiMeisaiDetail_layer_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Function afCreateWork_ObPatternDetail(ByVal vstrShoriId, ByVal vintGyotaiCd, ByVal vintTenpoCd, ByVal vintHacchuBunruiCd, ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afCreateWork_ObPatternDetail()
'*  機能概要    : 食材情報のWTM_OB作成支援_反映詳細への登録処理
'*  引数        : ByVal vstrShoriId        : 処理ID(IN)
'*              : ByVal vintGyotaiCd       : 業態CD(IN)
'*              : ByVal vintTenpoCd        : 店舗CD(IN)
'*              : ByVal vintHacchuBunruiCd : 発注分類CD(IN)
'*              : ByVal vstrCreateDate     : 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateWork_ObPatternDetail = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "INSERT INTO [WTM_OB作成支援_反映詳細] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[更新ﾌﾗｸﾞ]"
	xSql = xSql & ",[食材登録方法区分]"
	xSql = xSql & ",[食材登録方法名称]"
	xSql = xSql & ",[食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[優先順位]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先名称]"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS SESSIONID"
	xSql = xSql & ",? AS 作成日時"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	xSql = xSql & ",反映食材.[企業CD]"
	xSql = xSql & ",反映食材.[業態CD]"
	xSql = xSql & ",反映食材.[店舗CD]"
	xSql = xSql & ",反映食材.[発注分類CD]"
	xSql = xSql & ",反映食材.[更新ﾌﾗｸﾞ]"
	xSql = xSql & ",反映食材.[食材登録方法区分]"
	xSql = xSql & ",CASE 反映食材.[食材登録方法区分] WHEN 1 THEN '新規追加' WHEN 2 THEN '削除' ELSE '' END AS 食材登録方法名称"
	xSql = xSql & ",反映食材.[食材CD]"
	xSql = xSql & ",ISNULL(企業食材.[企業食材名称], '') AS 食材名称"
	xSql = xSql & ",ISNULL(企業食材.[規格], '') AS 規格"
	xSql = xSql & ",ISNULL(反映食材.[優先順位], 9999) AS 優先順位"
	xSql = xSql & ",[M_企業仕入先].[仕入先CD] AS 仕入先CD"
	xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
	xSql = xSql & " FROM [TMP_OB作成支援_反映食材] AS 反映食材 WITH(NOLOCK)"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " LEFT JOIN [VM_企業業態食材] AS 企業食材 WITH(NOLOCK)"
		xSql = xSql & " ON 企業食材.[企業CD] = 反映食材.[企業CD]"
		xSql = xSql & " AND 企業食材.[業態CD] = 反映食材.[業態CD]"
		xSql = xSql & " AND 企業食材.[企業食材CD] = 反映食材.[食材CD]"
	Else
		xSql = xSql & " LEFT JOIN [VM_企業店舗食材] AS 企業食材 WITH(NOLOCK)"
		xSql = xSql & " ON 企業食材.[企業CD] = 反映食材.[企業CD]"
		xSql = xSql & " AND 企業食材.[店舗CD] = 反映食材.[店舗CD]"
		xSql = xSql & " AND 企業食材.[企業食材CD] = 反映食材.[食材CD]"
	End If
	xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業仕入先].[企業CD] = 企業食材.[企業CD]"
	xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = CASE WHEN 企業食材.[新仕入先開始日] <= ? THEN 企業食材.[新仕入先CD] ELSE 企業食材.[仕入先CD] END"
	Call xParameterList.AddVarchar(Left(cfSetDatetime(), 10), 10)	'新仕入先開始日…Varchar(10)
	xSql = xSql & " WHERE 反映食材.[処理ID] = ?"
	xSql = xSql & " AND 反映食材.[企業CD] = ?"
	xSql = xSql & " AND 反映食材.[業態CD] = ?"
	xSql = xSql & " AND 反映食材.[店舗CD] = ?"
	xSql = xSql & " AND 反映食材.[発注分類CD] = ?"
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)			'処理ID…Numeric(32, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vintGyotaiCd, 4, 0)			'業態CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	xSql = xSql & " "
	xSql = xSql & "UNION"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS SESSIONID"
	xSql = xSql & ",? AS 作成日時"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	xSql = xSql & ",オーダーブック.[企業CD]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & ",オーダーブック.[業態CD]"
		xSql = xSql & ",0 AS 店舗CD"
	Else
		xSql = xSql & ",0 AS 業態CD"
		xSql = xSql & ",オーダーブック.[店舗CD]"
	End If
	xSql = xSql & ",オーダーブック.[発注分類CD]"
	xSql = xSql & ",1 AS 更新ﾌﾗｸﾞ"
	xSql = xSql & ",0 AS 食材登録方法区分"
	xSql = xSql & ",'' AS 食材登録方法名称"
	xSql = xSql & ",オーダーブック.[食材CD]"
	xSql = xSql & ",ISNULL(企業食材.[企業食材名称], '') AS 食材名称"
	xSql = xSql & ",ISNULL(企業食材.[規格], '') AS 規格"
	xSql = xSql & ",ISNULL(オーダーブック.[優先順位], 9999) AS 優先順位"
	xSql = xSql & ",[M_企業仕入先].[仕入先CD] AS 仕入先CD"
	xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] AS オーダーブック WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN [VM_企業業態食材] AS 企業食材 WITH(NOLOCK)"
		xSql = xSql & " ON 企業食材.[企業CD] = オーダーブック.[企業CD]"
		xSql = xSql & " AND 企業食材.[業態CD] = オーダーブック.[業態CD]"
		xSql = xSql & " AND 企業食材.[企業食材CD] = オーダーブック.[食材CD]"
	Else
		xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸ] AS オーダーブック WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN [VM_企業店舗食材] AS 企業食材 WITH(NOLOCK)"
		xSql = xSql & " ON 企業食材.[企業CD] = オーダーブック.[企業CD]"
		xSql = xSql & " AND 企業食材.[店舗CD] = オーダーブック.[店舗CD]"
		xSql = xSql & " AND 企業食材.[企業食材CD] = オーダーブック.[食材CD]"
	End If
	xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業仕入先].[企業CD] = 企業食材.[企業CD]"
	xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = CASE WHEN 企業食材.[新仕入先開始日] <= ? THEN 企業食材.[新仕入先CD] ELSE 企業食材.[仕入先CD] END"
	Call xParameterList.AddVarchar(Left(cfSetDatetime(), 10), 10)	'新仕入先開始日…Varchar(10)
	xSql = xSql & " WHERE オーダーブック.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " AND オーダーブック.[業態CD] = ?"
		Call xParameterList.AddNumeric(vintGyotaiCd, 4, 0)			'業態CD…Numeric(4, 0)
	Else
		xSql = xSql & " AND オーダーブック.[店舗CD] = ?"
		Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	End If
	xSql = xSql & " AND オーダーブック.[発注分類CD] = ?"
	Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [TMP_OB作成支援_反映食材] AS 反映食材 WITH(NOLOCK)"
	xSql = xSql & " WHERE 反映食材.[処理ID] = ?"
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)			'処理ID…Numeric(32, 0)
	xSql = xSql & " AND 反映食材.[企業CD] = オーダーブック.[企業CD]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " AND 反映食材.[業態CD] = オーダーブック.[業態CD]"
	Else
		xSql = xSql & " AND 反映食材.[店舗CD] = オーダーブック.[店舗CD]"
	End If
	xSql = xSql & " AND 反映食材.[発注分類CD] = オーダーブック.[発注分類CD]"
	xSql = xSql & " AND 反映食材.[食材CD] = オーダーブック.[食材CD]"
	xSql = xSql & ")"
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateWork_ObPatternDetail(hacchuBunruiMeisaiDetail_layer_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateWork_ObPatternDetail = True
	
End Function

Function afUpdateSelectFlg_HacchuBunruiMeisaiDetail(ByVal vstrCreateDate, ByVal vintGyotaiCd, ByVal vintTenpoCd, ByVal vintHacchuBunruiCd, ByVal vstrCheckDataList)
'************************************************************************
'*  関数名      : Function afUpdateSelectFlg_HacchuBunruiMeisaiDetail()
'*  機能概要    : 選択項目チェック内容と優先順位をワークテーブルに更新
'*  引数        : ByVal vstrCreateDate     : 作成日時(IN)
'*              : ByVal vintGyotaiCd       : 業態CD(IN)
'*              : ByVal vintTenpoCd        : 店舗CD(IN)
'*              : ByVal vintHacchuBunruiCd : 発注分類CD(IN)
'*              : ByVal vstrCheckDataList  : 画面入力データリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xItem
	Dim xShokuzaiCode
	Dim xUpdateFlg
	Dim xPriority
	
	afUpdateSelectFlg_HacchuBunruiMeisaiDetail = False
	
	Set xParameterList = New ParameterList
	
	For Each xItem In Split(vstrCheckDataList, ",")
		xArray = Split(xItem, ":")
		xShokuzaiCode = Trim(xArray(0))
		xUpdateFlg = Trim(xArray(1))
		xPriority = Trim(xArray(2))
		If Not(IsNumeric(xPriority)) Then
			xPriority = 9999
		End If
		
		'SQL文
		xSql = "UPDATE [WTM_OB作成支援_反映詳細] SET"
		xSql = xSql & " [更新ﾌﾗｸﾞ] = ?"
		xSql = xSql & ",[優先順位] = ?"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [企業CD] = ?"
		xSql = xSql & " AND [業態CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		xSql = xSql & " AND [発注分類CD] = ?"
		xSql = xSql & " AND [食材CD] = ?"
		Call xParameterList.AddNumeric(xUpdateFlg, 1, 0)			'更新ﾌﾗｸﾞ…Numeric(1, 0)
		Call xParameterList.AddNumeric(xPriority, 4, 0)				'優先順位…Numeric(4, 0)
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(vintGyotaiCd, 4, 0)			'業態CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
		Call xParameterList.AddVarchar(xShokuzaiCode, 13)			'食材CD…Varchar(13)
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateSelectFlg_HacchuBunruiMeisaiDetail(hacchuBunruiMeisaiDetail_layer_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	
	Set xParameterList = Nothing
	
	afUpdateSelectFlg_HacchuBunruiMeisaiDetail = True
	
End Function

Function afSelectCountShokuzai_HacchuBunruiMeisaiDetail(ByVal vstrCreateDate, ByVal vintGyotaiCd, ByVal vintTenpoCd, ByVal vintHacchuBunruiCd, ByRef rlngAddCount, ByRef rlngDelCount)
'************************************************************************
'*  関数名      : Function afSelectCountShokuzai_HacchuBunruiMeisaiDetail()
'*  機能概要    : 選択状態件数の取得処理
'*  引数        : ByVal vstrCreateDate     : 作成日時(IN)
'*              : ByVal vintGyotaiCd       : 業態CD(IN)
'*              : ByVal vintTenpoCd        : 店舗CD(IN)
'*              : ByVal vintHacchuBunruiCd : 発注分類CD(IN)
'*              : ByRef rlngAddCount       : 追加対象食材数(OUT)
'*              : ByRef rlngDelCount       : 削除対象食材数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afSelectCountShokuzai_HacchuBunruiMeisaiDetail = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " 追加対象.食材数 AS 追加対象食材数"
	xSql = xSql & ",削除対象.食材数 AS 削除対象食材数"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " COUNT([食材CD]) AS 食材数"
	xSql = xSql & " FROM [WTM_OB作成支援_反映詳細]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業態CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [発注分類CD] = ?"
	xSql = xSql & " AND [食材登録方法区分] = 1"
	xSql = xSql & " AND [更新ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vintGyotaiCd, 4, 0)			'業態CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	xSql = xSql & ") AS 追加対象, "
	xSql = xSql & "(SELECT"
	xSql = xSql & " COUNT([食材CD]) AS 食材数"
	xSql = xSql & " FROM [WTM_OB作成支援_反映詳細]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業態CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [発注分類CD] = ?"
	xSql = xSql & " AND [食材登録方法区分] = 2"
	xSql = xSql & " AND [更新ﾌﾗｸﾞ] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vintGyotaiCd, 4, 0)			'業態CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	xSql = xSql & ") AS 削除対象"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afSelectCountShokuzai_HacchuBunruiMeisaiDetail(hacchuBunruiMeisaiDetail_layer_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		'エラー
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rlngAddCount = 0
		rlngDelCount = 0
	Case Else
		'SQL_SUCCESS
		rlngAddCount = CLng(xTempTbl(0,0))
		rlngDelCount = CLng(xTempTbl(1,0))
	End Select
	Set xParameterList = Nothing
	
	afSelectCountShokuzai_HacchuBunruiMeisaiDetail = True
	
End Function

Function afUpdateHaneiShokuzai_HacchuBunruiMeisaiDetail(ByVal vstrShoriId, ByVal vstrCreateDate, ByVal vintGyotaiCd, ByVal vintTenpoCd, ByVal vintHacchuBunruiCd)
'************************************************************************
'*  関数名      : Function afUpdateHaneiShokuzai_HacchuBunruiMeisaiDetail()
'*  機能概要    : TMP_OB作成支援_反映食材の更新
'*  引数        : ByVal vstrShoriId        : 処理ID(IN)
'*              : ByVal vstrCreateDate     : 作成日時(IN)
'*              : ByVal vintGyotaiCd       : 業態CD(IN)
'*              : ByVal vintTenpoCd        : 店舗CD(IN)
'*              : ByVal vintHacchuBunruiCd : 発注分類CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateHaneiShokuzai_HacchuBunruiMeisaiDetail = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "UPDATE [TMP_OB作成支援_反映食材] SET"
	xSql = xSql & " [優先順位] = [WTM_OB作成支援_反映詳細].[優先順位]"
	xSql = xSql & ",[更新ﾌﾗｸﾞ] = [WTM_OB作成支援_反映詳細].[更新ﾌﾗｸﾞ]"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)		'更新日付…Varchar(19)
	xSql = xSql & " FROM [WTM_OB作成支援_反映詳細]"
	xSql = xSql & " WHERE [TMP_OB作成支援_反映食材].[処理ID] = ?"
	xSql = xSql & " AND [TMP_OB作成支援_反映食材].[企業CD] = [WTM_OB作成支援_反映詳細].[企業CD]"
	xSql = xSql & " AND [TMP_OB作成支援_反映食材].[業態CD] = [WTM_OB作成支援_反映詳細].[業態CD]"
	xSql = xSql & " AND [TMP_OB作成支援_反映食材].[店舗CD] = [WTM_OB作成支援_反映詳細].[店舗CD]"
	xSql = xSql & " AND [TMP_OB作成支援_反映食材].[発注分類CD] = [WTM_OB作成支援_反映詳細].[発注分類CD]"
	xSql = xSql & " AND [TMP_OB作成支援_反映食材].[食材CD] = [WTM_OB作成支援_反映詳細].[食材CD]"
	xSql = xSql & " AND [WTM_OB作成支援_反映詳細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_OB作成支援_反映詳細].[作成日時] = ?"
	xSql = xSql & " AND [WTM_OB作成支援_反映詳細].[企業CD] = ?"
	xSql = xSql & " AND [WTM_OB作成支援_反映詳細].[業態CD] = ?"
	xSql = xSql & " AND [WTM_OB作成支援_反映詳細].[店舗CD] = ?"
	xSql = xSql & " AND [WTM_OB作成支援_反映詳細].[発注分類CD] = ?"
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)			'処理ID…Numeric(32, 0)
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vintGyotaiCd, 4, 0)			'業態CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateHaneiShokuzai_HacchuBunruiMeisaiDetail(hacchuBunruiMeisaiDetail_layer_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateHaneiShokuzai_HacchuBunruiMeisaiDetail = True
	
End Function

Function afUpdateHacchuBunrui_HacchuBunruiMeisaiDetail(ByVal vstrShoriId, ByVal vintGyotaiCd, ByVal vintTenpoCd, ByVal vintHacchuBunruiCd, ByVal vlngAddCount, ByVal vlngDelCount)
'************************************************************************
'*  関数名      : Function afUpdateHacchuBunrui_HacchuBunruiMeisaiDetail()
'*  機能概要    : TMP_OB作成支援_発注分類の更新
'*  引数        : ByVal vstrShoriId        : 処理ID(IN)
'*              : ByVal vintGyotaiCd       : 業態CD(IN)
'*              : ByVal vintTenpoCd        : 店舗CD(IN)
'*              : ByVal vintHacchuBunruiCd : 発注分類CD(IN)
'*              : ByVal vlngAddCount       : 追加対象食材数(OUT)
'*              : ByVal vlngDelCount       : 削除対象食材数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xItem
	Dim xShokuzaiCode
	Dim xUpdateFlg
	Dim xPriority
	
	afUpdateHacchuBunrui_HacchuBunruiMeisaiDetail = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "UPDATE [TMP_OB作成支援_発注分類] SET"
	xSql = xSql & " [追加食材件数] = ?"
	xSql = xSql & ",[削除食材件数] = ?"
	Call xParameterList.AddNumeric(vlngAddCount, 8, 0)		'追加食材件数…Numeric(8, 0)
	Call xParameterList.AddNumeric(vlngDelCount, 8, 0)		'削除食材件数…Numeric(8, 0)
	If vlngAddCount = 0 And vlngDelCount = 0 Then
		xSql = xSql & ",[選択ﾌﾗｸﾞ] = 0"
	End If
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)		'更新日付…Varchar(19)
	xSql = xSql & " WHERE [TMP_OB作成支援_発注分類].[処理ID] = ?"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[企業CD] = ?"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[業態CD] = ?"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[店舗CD] = ?"
	xSql = xSql & " AND [TMP_OB作成支援_発注分類].[発注分類CD] = ?"
	Call xParameterList.AddNumeric(vstrShoriId, 32, 0)			'処理ID…Numeric(32, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vintGyotaiCd, 4, 0)			'業態CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vintHacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateHacchuBunrui_HacchuBunruiMeisaiDetail(hacchuBunruiMeisaiDetail_layer_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateHacchuBunrui_HacchuBunruiMeisaiDetail = True
	
End Function

Function afSelectList_HacchuBunruiMeisaiDetail(ByVal vstrCreateDate, ByVal vintPageHoukou, ByVal vintMaxCount, ByRef rlngRcdNumber, ByRef rintRcdCount, ByRef rstrListTbl())
'************************************************************************
'*  関数名      : Function afSelectList_HacchuBunruiMeisaiDetail()
'*  機能概要    : オーダーブック反映詳細レイヤの明細データ取得処理
'*  引数        : ByVal vstrCreateDate : 作成日時(IN)
'*              : ByVal vintPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : ByVal vintMaxCount   : データ表示件数(IN)
'*              : ByRef rlngRcdNumber  : データレコード位置(IN/OUT)
'*              : ByRef rintRcdCount   : データ数(OUT)
'*              : ByRef rstrListTbl    : データリスト(OUT)
'*  戻り値      : データ検索結果（SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時、…など）
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	xSql = xSql & "SELECT"
	xSql = xSql & " [食材登録方法区分]"
	xSql = xSql & ",[食材登録方法名称]"
	xSql = xSql & ",[食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[優先順位]"
	xSql = xSql & ",[仕入先名称]"
	xSql = xSql & ",[更新ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [WTM_OB作成支援_反映詳細] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [食材登録方法区分] DESC"
	xSql = xSql & ",[優先順位]"
	xSql = xSql & ",[食材CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	'SQL実行
	afSelectList_HacchuBunruiMeisaiDetail = cfMkSearchTbl_Param(xSql, _
														  xParameterList, _
														  vintPageHoukou, _
														  vintMaxCount, _
														  rlngRcdNumber, _
														  rintRcdCount, _
														  rstrListTbl, _
														  "afSelectList_HacchuBunruiMeisaiDetail(hacchuBunruiMeisaiDetail_layer_vbs.asp)", _
														  apstrLogName, _
														  apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function
%>
