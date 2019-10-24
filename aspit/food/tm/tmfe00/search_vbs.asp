<!-- search_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言(画面表示用)
	Dim apblnSearch_ExistGyotai			'業態表示可否フラグ
	Dim apblnSearch_ExistTenpo			'店舗表示可否フラグ
	Dim apblnSearch_DisplayRecipe		'レシピ表示フラグ
	Dim apintSearch_DisplayPattern		'表示パターン
	Dim apintSearch_MeisaiDisplayTani	'明細表示単位
	'■変数宣言(WTM_OB作成支援_抽出条件用)
	Dim apintSearch_HacchuBunruiTani	'発注分類設定単位
	Dim apintSearch_SupportTani			'支援単位
	Dim apintSearch_GyotaiCd			'業態CD
	Dim apintSearch_TenpoIdx			'店舗Index
	Dim apintSearch_GyotaiTenpoCd		'業態店舗CD
	Dim apintSearch_HacchuBunruiCd		'発注分類CD
	Dim apintSearch_SupportPattern		'支援パターン
	Dim apintSearch_RegistMethod		'登録方法
	Dim apintSearch_DeleteJyoken		'削除条件
	Dim apstrSearch_DeleteJyokenKikan	'削除条件(月数)
	Dim apstrSearch_TaishoKikanF		'実績データ対象期間(From)
	Dim apstrSearch_TaishoKikanT		'実績データ対象期間(To)
	Dim apintSearch_MenuCodeMethod		'メニューコード指定方法
	Dim apstrSearch_MenuCodeFrom		'メニューコード(From)
	Dim apstrSearch_MenuCodeTo			'メニューコード(To)
	Dim apstrSearch_MenuName			'メニュー名称
	Dim apstrSearch_RecipeUpdateDate	'レシピ更新日
	Dim apstrSearch_MenuKikanF			'利用可能メニュー期間(From)
	Dim apstrSearch_MenuKikanT			'利用可能メニュー期間(To)
	'■変数宣言(テキストエリア用)
	Dim apstrSearch_MenuCode			'メニューコード(複数)
	'■変数宣言(セレクトボックス用)
	Dim apstrSearch_MenuGroup			'メニューグループ(selMenuGroup)
	Dim apstrSearch_MenuBumon			'メニュー部門(selMenuBumon)
	Dim apstrSearch_MenuBunrui1			'メニュー分類１(selMenuBunrui1)
	Dim apstrSearch_MenuBunrui2			'メニュー分類２(selMenuBunrui2)
	Dim apstrSearch_Bumon				'部門(selBumon)
	Dim apstrSearch_Shiiresaki			'仕入先(selShiiresaki)
	Dim apstrSearch_DaiBunrui			'食材大分類(selDaiBunrui)
	Dim apstrSearch_ChuBunrui			'食材中分類(selChuBunrui)
	'■変数宣言(デフォルト値)
	Dim apstrSystemDate					'システム日付
	Dim apstr1MonthBefore				'１か月前
	Dim apstr2MonthBefore				'２か月前
	Dim apstr3MonthBefore				'３か月前
	Dim apstrRecipeUpdateDateDetault	'レシピ更新日


Sub asInitialize_Search()
'************************************************************************
'*  関数名      : Function asInitialize_Search()
'*  機能概要    : 初期表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "初期処理", apblnConst_DebugMode)
	
	'--------------------------------------------------
	' 【tmfe00】各種日付の初期値取得
	'--------------------------------------------------
	'実績データ対象期間(From・To)の取得
	apstrSystemDate = Left(cfSetDatetime(), 10)
	apstr1MonthBefore = DateAdd("d", 1, DateAdd("m", -1, Now))
	apstr2MonthBefore = DateAdd("d", 1, DateAdd("m", -2, Now))
	apstr3MonthBefore = DateAdd("d", 1, DateAdd("m", -3, Now))
	apstr1MonthBefore = cfFormatDate(Datepart("yyyy",apstr1MonthBefore), Datepart("m",apstr1MonthBefore), Datepart("d",apstr1MonthBefore))
	apstr2MonthBefore = cfFormatDate(Datepart("yyyy",apstr2MonthBefore), Datepart("m",apstr2MonthBefore), Datepart("d",apstr2MonthBefore))
	apstr3MonthBefore = cfFormatDate(Datepart("yyyy",apstr3MonthBefore), Datepart("m",apstr3MonthBefore), Datepart("d",apstr3MonthBefore))
	apstrSearch_TaishoKikanF = apstr1MonthBefore
	apstrSearch_TaishoKikanT = apstrSystemDate
	
	'レシピ更新日の取得
	If Not afGetRecipeUpdateDate(apstrRecipeUpdateDateDetault) Then
		apintDefault_ErrCd = 999
		Exit Sub
	End If
	apstrSearch_RecipeUpdateDate = apstrRecipeUpdateDateDetault
	
	'利用可能メニュー期間(From)の取得
	apstrSearch_MenuKikanF = apstrSystemDate
	apstrSearch_MenuKikanT = "    /  /  "
	
	'--------------------------------------------------
	'【tmfe00】前画面からの引継値などを取得
	'--------------------------------------------------
	'画面表示用
	apblnSearch_DisplayRecipe		= True
	apintSearch_DisplayPattern		= P_CON_DISPLAY_PATTERN_CMD_JYOKEN_REGIST
	apintSearch_MeisaiDisplayTani	= cfRequestToCInt("rdoMeisaiDisplayTani", P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI)
	'抽出条件用
	apintSearch_HacchuBunruiTani	= cfRequestToCInt("rdoSearch_HacchuBunruiTani", P_CON_HACCHU_BUNRUI_TANI_GYOTAI)
	apintSearch_SupportTani			= cfRequestToCInt("rdoSearch_SupportTani", P_CON_SUPPORT_TANI_INDIVIDUAL)
	apintSearch_GyotaiCd			= cfRequestToCInt("selGyotai", 0)
	apintSearch_TenpoIdx			= cfRequestToCInt("selTenpo", 0)
	apintSearch_HacchuBunruiCd		= cfRequestToCInt("selHacchuBunrui", 0)
	apintSearch_SupportPattern		= cfRequestToCInt("rdoSupportPattern", P_CON_SUPPORT_PATTERN_NYUSHUKKO)
	apintSearch_RegistMethod		= cfRequestToCInt("rdoRegistMethod", P_CON_REGIST_METHOD_ADD)
	apintSearch_DeleteJyoken		= cfRequestToCInt("rdoDeleteJyoken", P_CON_DELETE_JYOKEN_NONE)
	apstrSearch_DeleteJyokenKikan	= cfNullToDefault(cfRequestToCStr("selDeleteJyokenKikan"), P_CON_DELETE_JYOKEN_KIKAN_DEFAULT)
	apintSearch_MenuCodeMethod		= cfRequestToCInt("rdoMenuCodeShiteiMethod", P_CON_SHITEI_METHOD_VALUE)
	apstrSearch_MenuCodeFrom		= cfRequestToCStr("txtMenuCodeFrom")
	apstrSearch_MenuCodeTo			= cfRequestToCStr("txtMenuCodeTo")
	apstrSearch_MenuName			= cfRequestToCStr("txtMenuName")
	'テキストエリア
	apstrSearch_MenuCode			= cfRequestToCStr("txtMenuCode")
	'セレクトボックス
	apstrSearch_MenuGroup			= cfNullToDefault(cfRequestToCStr("selMenuGroup"), "0")
	apstrSearch_MenuBumon			= cfNullToDefault(cfRequestToCStr("selMenuBumon"), "0")
	apstrSearch_MenuBunrui1			= cfNullToDefault(cfRequestToCStr("selMenuBunrui1"), "0")
	apstrSearch_MenuBunrui2			= cfNullToDefault(cfRequestToCStr("selMenuBunrui2"), "0")
	apstrSearch_Bumon				= cfNullToDefault(cfRequestToCStr("selBumon"), "0")
	apstrSearch_Shiiresaki			= cfNullToDefault(cfRequestToCStr("selShiiresaki"), "0")
	apstrSearch_DaiBunrui			= cfNullToDefault(cfRequestToCStr("selDaiBunrui"), "0")
	apstrSearch_ChuBunrui			= cfNullToDefault(cfRequestToCStr("selChuBunrui"), "0")
	'日付項目
	If apintSearch_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI Then
		If apintSearch_RegistMethod = P_CON_REGIST_METHOD_ADD Then
			apstrSearch_RecipeUpdateDate = afRequestToDate("selRecipeUpdateDate_Y", "selRecipeUpdateDate_M", "selRecipeUpdateDate_D", apstrSearch_RecipeUpdateDate)
		End If
		apstrSearch_MenuKikanF		= afRequestToDate("selMenuKikanF_Y", "selMenuKikanF_M", "selMenuKikanF_D", apstrSearch_MenuKikanF)
		apstrSearch_MenuKikanT		= afRequestToDate("selMenuKikanT_Y", "selMenuKikanT_M", "selMenuKikanT_D", apstrSearch_MenuKikanT)
	Else
		apstrSearch_TaishoKikanF	= afRequestToDate("selTaishoKikanF_Y", "selTaishoKikanF_M", "selTaishoKikanF_D", apstrSearch_TaishoKikanF)
		apstrSearch_TaishoKikanT	= afRequestToDate("selTaishoKikanT_Y", "selTaishoKikanT_M", "selTaishoKikanT_D", apstrSearch_TaishoKikanT)
	End If
	
	'--------------------------------------------------
	' 【tmfe00】検索条件表示用データを取得
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'業態店舗CDの取得
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		apintSearch_GyotaiTenpoCd = apintSearch_GyotaiCd
	Else
		'店舗INDEXから店舗CD取得
		apintSearch_GyotaiTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintSearch_TenpoIdx, apblnConst_DebugMode)
	End If
	If apblnConst_DebugMode Then
		Dim xTmpName
		xTmpName = "(" & afGetSupportTaniName(apintSearch_HacchuBunruiTani, apintSearch_HacchuBunruiTani) & ") "
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "発注分類設定単位=" & apintSearch_HacchuBunruiTani, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "支援単位=" & apintSearch_SupportTani & xTmpName, apblnConst_DebugMode)
		xTmpName = "(" & afGetSupportPatternName(apintSearch_SupportPattern, apintSearch_RegistMethod) & ") "
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "支援パターン=" & apintSearch_SupportPattern, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "登録方法=" & apintSearch_RegistMethod & xTmpName, apblnConst_DebugMode)
		xTmpName = "(" & afGetSupportTaniName(apintSearch_HacchuBunruiTani, apintSearch_HacchuBunruiTani) & ") "
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "支援単位=" & apintSearch_SupportTani & xTmpName, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "業態店舗CD=" & apintSearch_GyotaiTenpoCd, apblnConst_DebugMode)
		xTmpName = "(" & cfIIf(apintSearch_MeisaiDisplayTani = 1, "発注分類", "メニュー") & ") "
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "明細表示単位=" & apintSearch_MeisaiDisplayTani & xTmpName, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "発注分類CD=" & apintSearch_HacchuBunruiCd, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "実績データ対象期間=" & apstrSearch_TaishoKikanF & "～" & apstrSearch_TaishoKikanT, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "レシピ更新日=" & apstrSearch_RecipeUpdateDate, apblnConst_DebugMode)
		Call csOutputLogDebug("asInitialize_Search(search_vbs.asp)", "利用可能メニュー期間=" & apstrSearch_MenuKikanF & "～" & apstrSearch_MenuKikanT, apblnConst_DebugMode)
	End If
	
	
	'--------------------------------------------------
	' 【tmfe00】セレクトボックス用リストの存在チェック
	'--------------------------------------------------
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'業態発注分類リストの存在チェック
	apblnSearch_ExistGyotai = cfIsExistHacchuBunruiGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode)
	
	'店舗発注分類リストの存在チェック
	apblnSearch_ExistTenpo = cfIsExistHacchuBunruiTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode)
	If Not(apblnSearch_ExistGyotai) Then
		If Not(apblnSearch_ExistTenpo) Then
			apintDefault_ErrCd = 4
			Exit Sub
		Else
			apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_TENPO
		End If
	Else
		If Not(apblnSearch_ExistTenpo) Then
			apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI
		End If
	End If
	
	
	'メニューグループリストの存在チェック
	If Not cfIsExistMenuGroupList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apblnSearch_DisplayRecipe = False
	End If
	
	If apblnSearch_DisplayRecipe Then
		'メニュー部門リストの存在チェック
		If Not cfIsExistMenuBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
			G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION, apblnConst_DebugMode) Then
			apblnSearch_DisplayRecipe = False
		End If
	End If
	
	If apblnSearch_DisplayRecipe Then
		'レシピマスタの存在チェック
		If Not afIsExistRecipeList_Param() Then
			apblnSearch_DisplayRecipe = False
		End If
	End If
	If apblnSearch_DisplayRecipe = False Then
		If apintSearch_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI Then
			apintSearch_SupportPattern = P_CON_SUPPORT_PATTERN_NYUSHUKKO
		End If
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 5
		Exit Sub
	End If
	
End Sub


Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afGetRecipeUpdateDate(ByRef rstrRecipeUpdateDate)
'************************************************************************
'*  関数名      : Function afGetRecipeUpdateDate
'*  機能概要    : レシピ更新日の取得
'*  引数        : ByRef rstrRecipeUpdateDate : レシピ更新日(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetRecipeUpdateDate = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " ISNULL(MAX([OB作成支援実行日時]), '    /  /  ')"
	xSql = xSql & " FROM [L_OB作成支援処理結果] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetRecipeUpdateDate(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetRecipeUpdateDate(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rstrRecipeUpdateDate = Left(CStr(xTemp), 10)
		afGetRecipeUpdateDate = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afIsExistRecipeList_Param()
'************************************************************************
'*  関数名      : Function afIsExistRecipeList_Param
'*  機能概要    : レシピマスタの存在チェック
'*  引数        : 無し
'*  戻り値      : True:存在する False:存在しない
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afIsExistRecipeList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1 * FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & " FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & " FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & ") AS レシピマスタ"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "afIsExistRecipeList_Param(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) = SQL_SUCCESS Then
		afIsExistRecipeList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function


Function afSearchLogic_JyokenRegist(ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afSearchLogic_JyokenRegist()
'*  機能概要    : 条件指定登録時の処理
'*  引数        : ByVal vstrCreateDate    : 作成日時(IN)
'*  戻り値      : SQL_SUCCESS:正常時、SQL_NG:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	afSearchLogic_JyokenRegist = SQL_NG
	
	'①作成支援条件をテーブルに登録
	If Not afSearchLogic_RegistJyoken_Jyoken(vstrCreateDate) Then
		Exit Function
	End If
	
	'②表示対象メニューデータをテーブルに登録	※明細表示単位＝メニュー の場合のみ処理実施
	If apintSearch_MeisaiDisplayTani = P_CON_MEISAI_DISPLAY_TANI_MENU Then
		If Not afSearchLogic_RegistMenu_Jyoken(vstrCreateDate) Then
			Exit Function
		End If
	End If
	
	'③表示対象発注分類データをテーブルに登録
	If Not afSearchLogic_RegistHacchuBunrui_Jyoken(vstrCreateDate) Then
		Exit Function
	End If
	
	afSearchLogic_JyokenRegist = SQL_SUCCESS
	
End Function


Function afSearchLogic_PatternRegist(ByVal vstrCreateDate, ByVal vblnRecipeUpdateDateFlg, ByVal vblnMenuKikanFlg, ByRef rstrRecipeUpdateDate, ByRef rstrMenuKikanF, ByRef rstrMenuKikanT)
'************************************************************************
'*  関数名      : Function afSearchLogic_PatternRegist()
'*  機能概要    : パターン利用登録時の処理
'*  引数        : ByVal vstrCreateDate          : 作成日時(IN)
'*              : ByVal vblnRecipeUpdateDateFlg : レシピ更新日置き換えフラグ(IN)
'*              : ByVal vblnMenuKikanFlg        : 利用可能メニュー期間置き換えフラグ(IN)
'*              : ByRef rstrRecipeUpdateDate    : レシピ更新日(IN/OUT)
'*              : ByRef rstrMenuKikanF          : 利用可能メニュー期間(From)(IN/OUT)
'*              : ByRef rstrMenuKikanT          : 利用可能メニュー期間(To)(IN/OUT)
'*  戻り値      : SQL_SUCCESS:正常時、SQL_DATA_NONE:パターンデータ無し、SQL_NG:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xExecSupportDate
	Dim xTempCnt
	Dim xTempTbl()
	
	afSearchLogic_PatternRegist = SQL_NG
	
	'○指定条件でのパターンが存在するかチェックする。
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT パターン.[ﾊﾟﾀｰﾝID]"
	xSql = xSql & ",[M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾚｼﾋﾟ更新日]"
	xSql = xSql & ",[M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[利用可能ﾒﾆｭｰ]"
	xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] AS パターン WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件] WITH(NOLOCK)"
	xSql = xSql & " ON [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
	xSql = xSql & " WHERE パターン.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)					'企業CD…Numeric(8, 0)
	xSql = xSql & " AND パターン.[発注分類設定単位] = ?"
	Call xParameterList.AddNumeric(apintSearch_HacchuBunruiTani, 1, 0)		'発注分類設定単位…Numeric(1, 0)
	If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
		If apintSearch_GyotaiTenpoCd > 0 Then
			xSql = xSql & " AND パターン.[業態店舗CD] = ?"
			Call xParameterList.AddNumeric(apintSearch_GyotaiTenpoCd, 4, 0)	'業態店舗CD…Numeric(4, 0)
		End If
	End If
	If apintSearch_HacchuBunruiCd > 0 Then
		xSql = xSql & " AND パターン.[発注分類CD] = ?"
		Call xParameterList.AddNumeric(apintSearch_HacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	End If
	xSql = xSql & " AND パターン.[支援単位] = ?"
	Call xParameterList.AddNumeric(apintSearch_SupportTani, 1, 0)			'支援単位…Numeric(1, 0)
	xSql = xSql & " AND パターン.[支援ﾊﾟﾀｰﾝ] = ?"
	Call xParameterList.AddNumeric(apintSearch_SupportPattern, 1, 0)		'支援ﾊﾟﾀｰﾝ…Numeric(1, 0)
	xSql = xSql & " AND パターン.[登録方法] = ?"
	Call xParameterList.AddNumeric(apintSearch_RegistMethod, 1, 0)			'登録方法…Numeric(1, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afSearchLogic_PatternRegist(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afSearchLogic_PatternRegist(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing
		afSearchLogic_PatternRegist = SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	
	'○表示対象発注分類データをテーブルに登録
	If Not afSearchLogic_RegistHacchuBunrui_Pattern(vstrCreateDate) Then
		Exit Function
	End If
	
	
	If rstrRecipeUpdateDate = "" Or rstrMenuKikanF = "" Or rstrMenuKikanT = "" Then
		'○前回OB作成支援実行日を取得する。
		xParameterList.Clear()
		'SQL文
		xSql = "SELECT"
		xSql = xSql & " ISNULL(MIN(OB作成支援最新実行日時), '') AS 前回OB作成支援実行日"
		xSql = xSql & " FROM "
		xSql = xSql & "(SELECT"
		xSql = xSql & " WK発注分類.[企業CD]"
		xSql = xSql & ",WK発注分類.[業態CD]"
		xSql = xSql & ",WK発注分類.[店舗CD]"
		xSql = xSql & ",WK発注分類.[発注分類CD]"
		xSql = xSql & ",ISNULL(MAX([L_OB作成支援処理結果].[OB作成支援実行日時]), '') AS OB作成支援最新実行日時"
		xSql = xSql & " FROM [WTM_OB作成支援_発注分類] AS WK発注分類 WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN [L_OB作成支援処理結果] WITH(NOLOCK)"
		xSql = xSql & " ON EXISTS "
		xSql = xSql & "(SELECT * FROM [TMP_OB作成支援_発注分類] AS TMP発注分類 WITH(NOLOCK)"
		xSql = xSql & " WHERE TMP発注分類.[処理ID] = [L_OB作成支援処理結果].[処理ID]"
		xSql = xSql & " AND TMP発注分類.[企業CD] = WK発注分類.[企業CD]"
		xSql = xSql & " AND TMP発注分類.[業態CD] = WK発注分類.[業態CD]"
		xSql = xSql & " AND TMP発注分類.[店舗CD] = WK発注分類.[店舗CD]"
		xSql = xSql & " AND TMP発注分類.[発注分類CD] = WK発注分類.[発注分類CD]"
		xSql = xSql & " AND TMP発注分類.[反映日付] > ''"
		xSql = xSql & ")"
		xSql = xSql & " WHERE WK発注分類.[SESSIONID] = ?"
		xSql = xSql & " AND WK発注分類.[作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & " GROUP BY"
		xSql = xSql & " WK発注分類.[企業CD]"
		xSql = xSql & ",WK発注分類.[業態CD]"
		xSql = xSql & ",WK発注分類.[店舗CD]"
		xSql = xSql & ",WK発注分類.[発注分類CD]"
		xSql = xSql & ") AS TMP"
		
		Select Case cfGetSearchData_Param(xSql, xParameterList, xExecSupportDate, "afSearchLogic_PatternRegist(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			xExecSupportDate = ""
		Case Else
			'SQL_SUCCESS
		End Select
		Set xParameterList = Nothing
		
		If rstrRecipeUpdateDate = "" Then
			rstrRecipeUpdateDate = Left(cfNullToDefault(CStr(xExecSupportDate), "0000/00/00"), 10)
		End If
		If rstrMenuKikanF = "" Then
			rstrMenuKikanF = Left(cfNullToDefault(CStr(xExecSupportDate), vstrCreateDate), 10)
		End If
		If rstrMenuKikanT = "" Then
			rstrMenuKikanT = Left(cfNullToDefault(CStr(xExecSupportDate), vstrCreateDate), 10)
		End If
	End If
	
	'○表示対象メニューデータをテーブルに登録	※明細表示単位＝メニュー の場合のみ処理実施
	If apintSearch_MeisaiDisplayTani = P_CON_MEISAI_DISPLAY_TANI_MENU Then
		If Not afSearchLogic_RegistMenu_Pattern(vstrCreateDate, vblnRecipeUpdateDateFlg, vblnMenuKikanFlg, rstrRecipeUpdateDate, rstrMenuKikanF, rstrMenuKikanT) Then
			Exit Function
		End If
	End If
	
	
	'○必要な場合、戻り値の修正
	If Not(vblnRecipeUpdateDateFlg) Then
		If xTempCnt = 1 Then
			If CInt(xTempTbl(1,0)) = 0 Then
				rstrRecipeUpdateDate = "    /  /  "
			End If
		Else
			rstrRecipeUpdateDate = "    /  /  "
		End If
	End If
	If Not(vblnMenuKikanFlg) Then
		If xTempCnt = 1 Then
			If CInt(xTempTbl(2,0)) = 0 Then
				rstrMenuKikanF = "    /  /  "
			End If
		Else
			rstrMenuKikanF = "    /  /  "
		End If
		rstrMenuKikanT = "    /  /  "
	End If
	
	afSearchLogic_PatternRegist = SQL_SUCCESS
	
End Function


Function afSearchLogic_RegistJyoken_Jyoken(ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afSearchLogic_RegistJyoken_Jyoken()
'*  機能概要    : 作成支援条件をテーブルに登録
'*  引数        : ByVal vstrCreateDate    : 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xFlg
	
	afSearchLogic_RegistJyoken_Jyoken = False
	
	Set xParameterList = New ParameterList
	
	'作成支援条件をテーブルに登録
	'ⅰ) 主な抽出条件を登録
	If apstrSearch_MenuCode <> "" Then
		xArray = Split(apstrSearch_MenuCode, vbCrLf)
		xFlg = True
		For xIdx = 0 To UBound(xArray)
			If Trim(xArray(xIdx)) <> "" Then
				xFlg = False
			End If
		Next
		If xFlg Then
			apstrSearch_MenuCode = ""
		End If
	End If
	'SQL文
	xSql = "DELETE FROM [WTM_OB作成支援_抽出条件]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	'SQL文
	xSql = "INSERT INTO [WTM_OB作成支援_抽出条件] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[発注分類設定単位]"
	xSql = xSql & ",[支援単位]"
	xSql = xSql & ",[指定業態店舗CD]"
	xSql = xSql & ",[指定発注分類CD]"
	xSql = xSql & ",[支援ﾊﾟﾀｰﾝ]"
	xSql = xSql & ",[登録方法]"
	xSql = xSql & ",[削除条件]"
	xSql = xSql & ",[実績ﾃﾞｰﾀ対象期間FROM]"
	xSql = xSql & ",[実績ﾃﾞｰﾀ対象期間TO]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞ指定条件]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞFROM]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞTO]"
	xSql = xSql & ",[ﾒﾆｭｰ名称]"
	xSql = xSql & ",[ﾚｼﾋﾟ更新日]"
	xSql = xSql & ",[利用可能ﾒﾆｭｰFROM]"
	xSql = xSql & ",[利用可能ﾒﾆｭｰTO]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞ入力有無]"
	xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択有無]"
	xSql = xSql & ",[ﾒﾆｭｰ部門選択有無]"
	xSql = xSql & ",[ﾒﾆｭｰ分類1選択有無]"
	xSql = xSql & ",[ﾒﾆｭｰ分類2選択有無]"
	xSql = xSql & ",[部門選択有無]"
	xSql = xSql & ",[仕入先選択有無]"
	xSql = xSql & ",[大分類選択有無]"
	xSql = xSql & ",[中分類選択有無]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"	'<SESSIONID, varchar(20),>
	Call xParameterList.AddVarchar(Session.SessionID, 20)
	xSql = xSql & ",?"	'<作成日時, varchar(19),>
	Call xParameterList.AddVarchar(vstrCreateDate, 19)
	xSql = xSql & ",?"	'<企業CD, numeric(8,0),>
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & ",?"	'<発注分類設定単位, numeric(1,0),>
	Call xParameterList.AddNumeric(apintSearch_HacchuBunruiTani, 1, 0)
	xSql = xSql & ",?"	'<支援単位, numeric(1,0),>
	Call xParameterList.AddNumeric(apintSearch_SupportTani, 1, 0)
	xSql = xSql & ",?"	'<指定業態店舗CD, numeric(4,0),>
	Call xParameterList.AddNumeric(apintSearch_GyotaiTenpoCd, 4, 0)
	xSql = xSql & ",?"	'<指定発注分類CD, numeric(4,0),>
	Call xParameterList.AddNumeric(apintSearch_HacchuBunruiCd, 4, 0)
	xSql = xSql & ",?"	'<支援ﾊﾟﾀｰﾝ, numeric(1,0),>
	Call xParameterList.AddNumeric(apintSearch_SupportPattern, 1, 0)
	xSql = xSql & ",?"	'<登録方法, numeric(1,0),>
	Call xParameterList.AddNumeric(apintSearch_RegistMethod, 1, 0)
	xSql = xSql & ",?"	'<削除条件, numeric(2,0),>
	Call xParameterList.AddNumeric(cfIIf(apintSearch_DeleteJyoken = P_CON_DELETE_JYOKEN_NONE, 0, apstrSearch_DeleteJyokenKikan), 2, 0)
	xSql = xSql & ",?"	'<実績ﾃﾞｰﾀ対象期間FROM, varchar(10),>
	Call xParameterList.AddVarchar(cfIIf(apstrSearch_TaishoKikanF = "    /  /  ", "0000/00/00", apstrSearch_TaishoKikanF), 10)
	xSql = xSql & ",?"	'<実績ﾃﾞｰﾀ対象期間TO, varchar(10),>
	Call xParameterList.AddVarchar(cfIIf(apstrSearch_TaishoKikanT = "    /  /  ", "9999/99/99", apstrSearch_TaishoKikanT), 10)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞ指定条件, numeric(1,0),>
	Call xParameterList.AddNumeric(apintSearch_MenuCodeMethod, 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞFROM, varchar(20),>
	Call xParameterList.AddVarchar(apstrSearch_MenuCodeFrom, 20)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞTO, varchar(20),>
	Call xParameterList.AddVarchar(apstrSearch_MenuCodeTo, 20)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ名称, varchar(50),>
	Call xParameterList.AddVarchar(apstrSearch_MenuName, 50)
	xSql = xSql & ",?"	'<ﾚｼﾋﾟ更新日, varchar(10),>
	If apintSearch_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI And apintSearch_RegistMethod = P_CON_REGIST_METHOD_ADD Then
		Call xParameterList.AddVarchar(apstrSearch_RecipeUpdateDate, 10)
	Else
		Call xParameterList.AddVarchar("    /  /  ", 10)
	End If
	xSql = xSql & ",?"	'<利用可能ﾒﾆｭｰFROM, varchar(10),>
	Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanF = "    /  /  ", "0000/00/00", apstrSearch_MenuKikanF), 10)
	xSql = xSql & ",?"	'<利用可能ﾒﾆｭｰTO, varchar(10),>
	Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanT = "    /  /  ", "9999/99/99", apstrSearch_MenuKikanT), 10)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞ入力有無, numeric(1,0),>
	Call xParameterList.AddNumeric(cfIIf(apstrSearch_MenuCode = "", 0, 1), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_MenuGroup), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ部門選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_MenuBumon), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ分類1選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_MenuBunrui1), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ分類2選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_MenuBunrui2), 1, 0)
	xSql = xSql & ",?"	'<部門選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_Bumon), 1, 0)
	xSql = xSql & ",?"	'<仕入先選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_Shiiresaki), 1, 0)
	xSql = xSql & ",?"	'<大分類選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_DaiBunrui), 1, 0)
	xSql = xSql & ",?"	'<中分類選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrSearch_ChuBunrui), 1, 0)
	xSql = xSql & ")"
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	If apstrSearch_MenuCode <> "" Then
		xArray = Split(apstrSearch_MenuCode, vbCrLf)
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象ﾒﾆｭｰｺｰﾄﾞ]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象ﾒﾆｭｰｺｰﾄﾞ] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[ﾒﾆｭｰCD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		xSql = xSql & ",? AS [企業CD]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		xSql = xSql & ",[ﾒﾆｭｰCD]"
		xSql = xSql & " FROM "
		xSql = xSql & "("
		xFlg = False
		For xIdx = 0 To UBound(xArray)
			If Trim(xArray(xIdx)) <> "" Then
				If xFlg Then
					xSql = xSql & "UNION SELECT ? AS [ﾒﾆｭｰCD]"
				Else
					xSql = xSql & "SELECT ? AS [ﾒﾆｭｰCD]"
					xFlg = True
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'ﾒﾆｭｰCD…Varchar(20)
			End If
		Next
		xSql = xSql & ") AS TMP"
		If xFlg Then
			'INSERT実行
			If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				Set xParameterList = Nothing
				Exit Function
			End If
		End If
	End If
	
	'ⅱ) ﾒﾆｭｰｸﾞﾙｰﾌﾟ抽出条件を登録
	If afIsExistSelect(apstrSearch_MenuGroup) = 1 Then
		xArray = Split(apstrSearch_MenuGroup, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
		xSql = xSql & " FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	'ⅲ) ﾒﾆｭｰ部門抽出条件を登録
	If afIsExistSelect(apstrSearch_MenuBumon) = 1 Then
		xArray = Split(apstrSearch_MenuBumon, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象ﾒﾆｭｰ部門]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象ﾒﾆｭｰ部門] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
		xSql = xSql & " FROM "
		xSql = xSql & "(SELECT [企業CD], [ﾒﾆｭｰ部門CD] FROM [M_ﾒﾆｭｰ部門] WITH(NOLOCK)"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT [企業CD], [ﾒﾆｭｰ部門CD] FROM [M_店舗ﾒﾆｭｰ部門] WITH(NOLOCK)"
		xSql = xSql & ") AS メニュー部門"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰ部門CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰ部門CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	'ⅳ) ﾒﾆｭｰ分類1、ﾒﾆｭｰ分類2抽出条件を登録
	If afIsExistSelect(apstrSearch_MenuBunrui1) = 1 Then
		xArray = Split(apstrSearch_MenuBunrui1, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象ﾒﾆｭｰ分類]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 1"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象ﾒﾆｭｰ分類] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[ﾒﾆｭｰ分類区分]"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",1 AS ﾒﾆｭｰ分類区分"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & " FROM [M_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 1"
		xSql = xSql & " AND [ﾒﾆｭｰ分類CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰ分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	If afIsExistSelect(apstrSearch_MenuBunrui2) = 1 Then
		xArray = Split(apstrSearch_MenuBunrui2, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象ﾒﾆｭｰ分類]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 2"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象ﾒﾆｭｰ分類] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[ﾒﾆｭｰ分類区分]"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",2 AS ﾒﾆｭｰ分類区分"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & " FROM [M_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 2"
		xSql = xSql & " AND [ﾒﾆｭｰ分類CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰ分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	'ⅴ) 部門抽出条件を登録
	If afIsExistSelect(apstrSearch_Bumon) = 1 Then
		xArray = Split(apstrSearch_Bumon, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象部門]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象部門] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[部門CD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[部門CD]"
		xSql = xSql & " FROM [M_部門] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [部門CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'部門CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	'ⅵ) 仕入先抽出条件を登録
	If afIsExistSelect(apstrSearch_Shiiresaki) = 1 Then
		xArray = Split(apstrSearch_Shiiresaki, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象仕入先]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象仕入先] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[仕入先CD]"
		xSql = xSql & ",[配送部門CD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[仕入先CD]"
		xSql = xSql & ",[配送部門CD]"
		xSql = xSql & " FROM "
		xSql = xSql & "(SELECT [企業CD],[仕入先CD],0 AS 配送部門CD FROM [M_企業仕入先] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [仕入先CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(CLng(Left(Trim(xArray(xIdx)), 8)), 8, 0)	'仕入先CD…Numeric(8, 0)
		Next
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "UNION"
		xSql = xSql & " "
		xSql = xSql & "SELECT [企業CD],0 AS [仕入先CD],[店舗CD] AS 配送部門CD FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [店舗区分] = 2"
		xSql = xSql & " AND [店舗CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(CLng(Right(Trim(xArray(xIdx)), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		xSql = xSql & ") AS WK仕入先"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	'ⅶ) 大分類抽出条件を登録
	If afIsExistSelect(apstrSearch_DaiBunrui) = 1 Then
		xArray = Split(apstrSearch_DaiBunrui, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象大分類]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象大分類] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & " FROM [M_大分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [大分類CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'大分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	'ⅷ) 中分類抽出条件を登録
	If afIsExistSelect(apstrSearch_ChuBunrui) = 1 Then
		xArray = Split(apstrSearch_ChuBunrui, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_対象中分類]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_対象中分類] "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & ",[中分類CD]"
		xSql = xSql & ")"
		xSql = xSql & " SELECT DISTINCT"
		xSql = xSql & " ? AS SESSIONID"
		xSql = xSql & ",? AS 作成日時"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & ",[中分類CD]"
		xSql = xSql & " FROM [M_中分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & " AND (([大分類CD] = ? AND [中分類CD] = ?)"
			Else
				xSql = xSql & " OR ([大分類CD] = ? AND [中分類CD] = ?)"
			End If
			Call xParameterList.AddNumeric(CInt(Left(Trim(xArray(xIdx)), 4)), 4, 0)		'大分類CD…Numeric(4, 0)
			Call xParameterList.AddNumeric(CInt(Right(Trim(xArray(xIdx)), 4)), 4, 0)	'中分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistJyoken_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	Set xParameterList = Nothing
	
	afSearchLogic_RegistJyoken_Jyoken = True
	
End Function


Function afSearchLogic_RegistMenu_Jyoken(ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afSearchLogic_RegistMenu_Jyoken()
'*  機能概要    : 表示対象メニューデータをテーブルに登録(条件指定時)
'*  引数        : ByVal vstrCreateDate      : 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xstrSysDate
	Dim xstrRecipeUpdateDate
	
	afSearchLogic_RegistMenu_Jyoken = False
	
	xstrSysDate = Left(vstrCreateDate, 10)
	Set xParameterList = New ParameterList
	
	'表示対象メニューデータをテーブルに登録	※明細表示単位＝メニュー の場合のみ処理実施
	If apintSearch_MeisaiDisplayTani = P_CON_MEISAI_DISPLAY_TANI_MENU Then
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_ﾒﾆｭｰ]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistMenu_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_ﾒﾆｭｰ]"
		xSql = xSql & " "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[発注分類設定単位]"
		xSql = xSql & ",[業態店舗CD]"
		xSql = xSql & ",[業態店舗名称]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ",[発注分類名称]"
		xSql = xSql & ",[ﾒﾆｭｰCD]"
		xSql = xSql & ",[ﾒﾆｭｰ名称]"
		xSql = xSql & ",[選択ﾌﾗｸﾞ]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " ? AS [SESSIONID]"
		xSql = xSql & ",? AS [作成日時]"
		xSql = xSql & ",メニュー.[企業CD]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & ",1 AS [発注分類設定単位]"
			xSql = xSql & ",メニュー.[業態CD] AS [業態店舗CD]"
			xSql = xSql & ",[M_業態].[業態名称] AS [業態店舗名称]"
		Else
			xSql = xSql & ",2 AS [発注分類設定単位]"
			xSql = xSql & ",メニュー.[店舗CD] AS [業態店舗CD]"
			xSql = xSql & ",メニュー.[店舗名称] AS [業態店舗名称]"
		End If
		xSql = xSql & ",0 AS [発注分類CD]"
		xSql = xSql & ",'' AS [発注分類名称]"
		xSql = xSql & ",メニュー.[ﾒﾆｭｰCD]"
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & ",CASE WHEN ? < メニュー.[新予約日] THEN メニュー.[ﾒﾆｭｰ名称] ELSE メニュー.[新ﾒﾆｭｰ名称] END AS [ﾒﾆｭｰ名称]"
			If apstrSearch_MenuKikanF = "    /  /  " Then
				Call xParameterList.AddVarchar(xstrSysDate, 10)				'新予約日…Varchar(10)
			Else
				Call xParameterList.AddVarchar(apstrSearch_MenuKikanF, 10)	'新予約日…Varchar(10)
			End If
		Else
			xSql = xSql & ",メニュー.[ﾒﾆｭｰ名称]"
		End If
		xSql = xSql & ",1 AS [選択ﾌﾗｸﾞ]"
		'FROM句
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " FROM [M_ﾒﾆｭｰ] AS メニュー WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN [M_業態] WITH(NOLOCK)"
			xSql = xSql & " ON [M_業態].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_業態].[業態CD] = メニュー.[業態CD]"
		Else
			xSql = xSql & " FROM (" & P_CON_VM_TENPO_USE_MENU & ") AS メニュー"
			xSql = xSql & " INNER JOIN "
			xSql = xSql & "("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " ON WK_店舗.企業CD = メニュー.[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = メニュー.[店舗CD]"
		End If
		'WHERE句
		xSql = xSql & " WHERE メニュー.[企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		If apintSearch_GyotaiTenpoCd > 0 Then
			If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
				xSql = xSql & " AND メニュー.[業態CD] = ?"
			Else
				xSql = xSql & " AND メニュー.[店舗CD] = ?"
			End If
			Call xParameterList.AddNumeric(apintSearch_GyotaiTenpoCd, 4, 0)		'業態CD or 店舗CD…Numeric(4, 0)
		End If
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_業態発注分類] AS 発注分類 WITH(NOLOCK) "
			xSql = xSql & " WHERE 発注分類.[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND 発注分類.[業態CD] = メニュー.[業態CD]"
			xSql = xSql & ")"
		Else
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_発注分類] AS 発注分類 WITH(NOLOCK) "
			xSql = xSql & " WHERE 発注分類.[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND 発注分類.[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & ")"
		End If
		If afIsExistSelect(apstrSearch_MenuGroup) = 1 Then
			If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ部門] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_ﾒﾆｭｰ部門].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[業態CD] = メニュー.[業態CD]"
				xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.[ﾒﾆｭｰ部門CD]"
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[SESSIONID] = ?"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[作成日時] = ?"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
				xSql = xSql & ")"
				xSql = xSql & ")"
			Else
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [M_店舗ﾒﾆｭｰ部門] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ部門].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[店舗CD] = メニュー.[店舗CD]"
				xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.[ﾒﾆｭｰ部門CD]"
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[SESSIONID] = ?"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[作成日時] = ?"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD] = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
				xSql = xSql & ")"
				xSql = xSql & ")"
			End If
			Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
			Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		End If
		If afIsExistSelect(apstrSearch_MenuBumon) = 1 Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [WTM_OB作成支援_対象ﾒﾆｭｰ部門] WITH(NOLOCK)"
			xSql = xSql & " WHERE [WTM_OB作成支援_対象ﾒﾆｭｰ部門].[SESSIONID] = ?"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ部門].[作成日時] = ?"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ部門].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.[ﾒﾆｭｰ部門CD]"
			xSql = xSql & ")"
			Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
			Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		End If
		If afIsExistSelect(apstrSearch_MenuBunrui1) = 1 Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ分類選択] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_ﾒﾆｭｰ分類選択].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分] = 1"
			If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 2)"
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[業態CD]"
			Else
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 1)"
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[店舗CD]"
			End If
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [WTM_OB作成支援_対象ﾒﾆｭｰ分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[SESSIONID] = ?"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[作成日時] = ?"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[企業CD] = [M_ﾒﾆｭｰ分類選択].[企業CD]"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類区分] = [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分]"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類CD] = [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD]"
			xSql = xSql & ")"
			xSql = xSql & ")"
			Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
			Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		End If
		If afIsExistSelect(apstrSearch_MenuBunrui2) = 1 Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ分類選択] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_ﾒﾆｭｰ分類選択].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分] = 2"
			If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 2)"
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[業態CD]"
			Else
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 1)"
				xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[店舗CD]"
			End If
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [WTM_OB作成支援_対象ﾒﾆｭｰ分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[SESSIONID] = ?"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[作成日時] = ?"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[企業CD] = [M_ﾒﾆｭｰ分類選択].[企業CD]"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類区分] = [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分]"
			xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類CD] = [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD]"
			xSql = xSql & ")"
			xSql = xSql & ")"
			Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
			Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		End If
		Select Case apintSearch_MenuCodeMethod
		Case P_CON_SHITEI_METHOD_VALUE
			If apstrSearch_MenuCodeFrom <> "" Then
				xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD] = ?"
				Call xParameterList.AddVarchar(apstrSearch_MenuCodeFrom, 20)	'ﾒﾆｭｰCD…Varchar(20)
			End If
		Case P_CON_SHITEI_METHOD_MULTIPLE
			If apstrSearch_MenuCode <> "" Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [WTM_OB作成支援_対象ﾒﾆｭｰｺｰﾄﾞ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [WTM_OB作成支援_対象ﾒﾆｭｰｺｰﾄﾞ].[SESSIONID] = ?"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｺｰﾄﾞ].[作成日時] = ?"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｺｰﾄﾞ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [WTM_OB作成支援_対象ﾒﾆｭｰｺｰﾄﾞ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
				xSql = xSql & ")"
				Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
				Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
			End If
		Case P_CON_SHITEI_METHOD_PREFIX_SEARCH
			If apstrSearch_MenuCodeFrom <> "" Then
				xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD] like ?"
				Call xParameterList.AddVarchar(apstrSearch_MenuCodeFrom & "%", 21)	'ﾒﾆｭｰCD…Varchar(20)
			End If
		Case P_CON_SHITEI_METHOD_RANGE
			If apstrSearch_MenuCodeFrom <> "" Then
				xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD] >= ?"
				Call xParameterList.AddVarchar(apstrSearch_MenuCodeFrom, 20)		'ﾒﾆｭｰCD…Varchar(20)
			End If
			If apstrSearch_MenuCodeTo <> "" Then
				xSql = xSql & " AND メニュー.[ﾒﾆｭｰCD]<= ?"
				Call xParameterList.AddVarchar(apstrSearch_MenuCodeTo, 20)			'ﾒﾆｭｰCD…Varchar(20)
			End If
		End Select
		If apstrSearch_MenuName <> "" Then
			xSql = xSql & " AND メニュー.[ﾒﾆｭｰ名称] like ?"
			Call xParameterList.AddVarchar("%" & apstrSearch_MenuName & "%", 52)	'ﾒﾆｭｰ名称…Varchar(50)
		End If
		If apintSearch_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI And apintSearch_RegistMethod = P_CON_REGIST_METHOD_ADD And apstrSearch_RecipeUpdateDate <> "    /  /  " Then
			xstrRecipeUpdateDate = apstrSearch_RecipeUpdateDate
		Else
			xstrRecipeUpdateDate = ""
		End If
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND (EXISTS"
			xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[更新日付] >= ?"
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
			End If
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " OR EXISTS"
				xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
				xSql = xSql & " AND EXISTS"
				xSql = xSql & "(SELECT * FROM [TMP_半製品レシピ更新日時] WITH(NOLOCK)"
				xSql = xSql & " WHERE [TMP_半製品レシピ更新日時].[企業CD] = [M_ﾚｼﾋﾟ].[企業CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[半製品企業食材CD] = [M_ﾚｼﾋﾟ].[食材CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[マスタ更新日時] >= ?"
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
				xSql = xSql & ")"
				xSql = xSql & ")"
			End If
			xSql = xSql & ")"
		Else
			xSql = xSql & " AND (EXISTS"
			xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[更新日付] >= ?"
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
			End If
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " OR EXISTS"
				xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
				xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
				xSql = xSql & " AND EXISTS"
				xSql = xSql & "(SELECT * FROM [TMP_半製品レシピ更新日時] WITH(NOLOCK)"
				xSql = xSql & " WHERE [TMP_半製品レシピ更新日時].[企業CD] = [M_店舗ﾚｼﾋﾟ].[企業CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[半製品企業食材CD] = [M_店舗ﾚｼﾋﾟ].[食材CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[マスタ更新日時] >= ?"
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
				xSql = xSql & ")"
				xSql = xSql & ")"
			End If
			xSql = xSql & " OR EXISTS"
			xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			xSql = xSql & " AND NOT EXISTS"
			xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[更新日付] >= ?"
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
			End If
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " OR EXISTS"
				xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
				xSql = xSql & " AND NOT EXISTS"
				xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
				xSql = xSql & ")"
				xSql = xSql & " AND EXISTS"
				xSql = xSql & "(SELECT * FROM [TMP_半製品レシピ更新日時] WITH(NOLOCK)"
				xSql = xSql & " WHERE [TMP_半製品レシピ更新日時].[企業CD] = [M_ﾚｼﾋﾟ].[企業CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[半製品企業食材CD] = [M_ﾚｼﾋﾟ].[食材CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[マスタ更新日時] >= ?"
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
				xSql = xSql & ")"
				xSql = xSql & ")"
			End If
			xSql = xSql & ")"
		End If
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND メニュー.[予約日] <= ? AND メニュー.[終了日] >= ?"
			Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanT = "    /  /  ", "9999/99/99", apstrSearch_MenuKikanT), 10)	'予約日…Varchar(10)
			Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanF = "    /  /  ", "0000/00/00", apstrSearch_MenuKikanF), 10)	'終了日…Varchar(10)
		Else
			xSql = xSql & " AND メニュー.[ﾒﾆｭｰ開始日] <= ? AND メニュー.[ﾒﾆｭｰ終了日] >= ?"
			Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanT = "    /  /  ", "9999/99/99", apstrSearch_MenuKikanT), 10)	'ﾒﾆｭｰ開始日…Varchar(10)
			Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanF = "    /  /  ", "0000/00/00", apstrSearch_MenuKikanF), 10)	'ﾒﾆｭｰ終了日…Varchar(10)
			xSql = xSql & " AND NOT EXISTS "
			xSql = xSql & "(SELECT * FROM (" & P_CON_VM_TENPO_USE_MENU & ") AS TMP"
			xSql = xSql & " WHERE TMP.[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND TMP.[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			xSql = xSql & " AND TMP.[ﾒﾆｭｰ開始日] <= ? AND TMP.[ﾒﾆｭｰ終了日] >= ?"
			Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanT = "    /  /  ", "9999/99/99", apstrSearch_MenuKikanT), 10)	'ﾒﾆｭｰ開始日…Varchar(10)
			Call xParameterList.AddVarchar(cfIIf(apstrSearch_MenuKikanF = "    /  /  ", "0000/00/00", apstrSearch_MenuKikanF), 10)	'ﾒﾆｭｰ終了日…Varchar(10)
			xSql = xSql & " AND TMP.[ﾒﾆｭｰ開始日] < メニュー.[ﾒﾆｭｰ開始日]"
			xSql = xSql & ")"
		End If
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistMenu_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	Set xParameterList = Nothing
	
	afSearchLogic_RegistMenu_Jyoken = True
	
End Function


Function afSearchLogic_RegistMenu_Pattern(ByVal vstrCreateDate, ByVal vblnRecipeUpdateDateFlg, ByVal vblnMenuKikanFlg, ByVal vstrRecipeUpdateDate, ByVal vstrMenuKikanF, ByVal vstrMenuKikanT)
'************************************************************************
'*  関数名      : Function afSearchLogic_RegistMenu_Pattern()
'*  機能概要    : 表示対象メニューデータをテーブルに登録(パターン利用登録時)
'*  引数        : ByVal vstrCreateDate       : 作成日時(IN)
'*              : ByVal vblnRecipeUpdateDateFlg : レシピ更新日置き換えフラグ(IN)
'*              : ByVal vblnMenuKikanFlg        : 利用可能メニュー期間置き換えフラグ(IN)
'*              : ByVal vstrRecipeUpdateDate : レシピ更新日(IN/OUT)
'*              : ByVal vstrMenuKikanF       : 利用可能メニュー期間(From)(IN/OUT)
'*              : ByVal vstrMenuKikanT       : 利用可能メニュー期間(To)(IN/OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xstrRecipeUpdateDate
	
	afSearchLogic_RegistMenu_Pattern = False
	
	Set xParameterList = New ParameterList
	
	'表示対象メニューデータをテーブルに登録	※明細表示単位＝メニュー の場合のみ処理実施
	If apintSearch_MeisaiDisplayTani = P_CON_MEISAI_DISPLAY_TANI_MENU Then
		'SQL文
		xSql = "DELETE FROM [WTM_OB作成支援_ﾒﾆｭｰ]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		'DELETE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistMenu_Pattern(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [WTM_OB作成支援_ﾒﾆｭｰ]"
		xSql = xSql & " "
		xSql = xSql & "([SESSIONID]"
		xSql = xSql & ",[作成日時]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[発注分類設定単位]"
		xSql = xSql & ",[業態店舗CD]"
		xSql = xSql & ",[業態店舗名称]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ",[発注分類名称]"
		xSql = xSql & ",[ﾒﾆｭｰCD]"
		xSql = xSql & ",[ﾒﾆｭｰ名称]"
		xSql = xSql & ",[選択ﾌﾗｸﾞ]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " ? AS [SESSIONID]"
		xSql = xSql & ",? AS [作成日時]"
		xSql = xSql & ",メニュー.[企業CD]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrCreateDate, 19)		'作成日時…Varchar(19)
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & ",1 AS [発注分類設定単位]"
			xSql = xSql & ",メニュー.[業態CD] AS [業態店舗CD]"
			xSql = xSql & ",[M_業態].[業態名称] AS [業態店舗名称]"
		Else
			xSql = xSql & ",2 AS [発注分類設定単位]"
			xSql = xSql & ",メニュー.[店舗CD] AS [業態店舗CD]"
			xSql = xSql & ",メニュー.[店舗名称] AS [業態店舗名称]"
		End If
		xSql = xSql & ",発注分類.[発注分類CD]"
		xSql = xSql & ",発注分類.[発注分類名称]"
		xSql = xSql & ",メニュー.[ﾒﾆｭｰCD]"
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & ",CASE WHEN ? < メニュー.[新予約日] THEN メニュー.[ﾒﾆｭｰ名称] ELSE メニュー.[新ﾒﾆｭｰ名称] END AS [ﾒﾆｭｰ名称]"
			Call xParameterList.AddVarchar(vstrMenuKikanF, 10)			'新予約日…Varchar(10)
		Else
			xSql = xSql & ",メニュー.[ﾒﾆｭｰ名称]"
		End If
			xSql = xSql & ",1 AS [選択ﾌﾗｸﾞ]"
		'FROM句
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] AS パターン WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件] WITH(NOLOCK)"
		xSql = xSql & " ON [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " INNER JOIN [M_業態発注分類] AS 発注分類 WITH(NOLOCK)"
			xSql = xSql & " ON 発注分類.[企業CD] = パターン.[企業CD]"
			If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
				xSql = xSql & " AND 発注分類.[業態CD] = パターン.[業態店舗CD]"
			End if
			xSql = xSql & " AND 発注分類.[発注分類CD] = パターン.[発注分類CD]"
			xSql = xSql & " INNER JOIN [M_ﾒﾆｭｰ] AS メニュー WITH(NOLOCK)"
			xSql = xSql & " ON メニュー.[企業CD] = 発注分類.[企業CD]"
			xSql = xSql & " AND メニュー.[業態CD] = 発注分類.[業態CD]"
			xSql = xSql & " INNER JOIN [M_業態] WITH(NOLOCK)"
			xSql = xSql & " ON [M_業態].[企業CD] = 発注分類.[企業CD]"
			xSql = xSql & " AND [M_業態].[業態CD] = 発注分類.[業態CD]"
		Else
			xSql = xSql & " INNER JOIN [M_発注分類] AS 発注分類 WITH(NOLOCK)"
			xSql = xSql & " ON 発注分類.[企業CD] = パターン.[企業CD]"
			If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
				xSql = xSql & " AND 発注分類.[店舗CD] = パターン.[業態店舗CD]"
			End if
			xSql = xSql & " AND 発注分類.[発注分類CD] = パターン.[発注分類CD]"
			xSql = xSql & " INNER JOIN (" & P_CON_VM_TENPO_USE_MENU & ") AS メニュー"
			xSql = xSql & " ON メニュー.[企業CD] = 発注分類.[企業CD]"
			xSql = xSql & " AND メニュー.[店舗CD] = 発注分類.[店舗CD]"
			xSql = xSql & " INNER JOIN "
			xSql = xSql & "("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " ON WK_店舗.企業CD = 発注分類.[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = 発注分類.[店舗CD]"
		End If
		'WHERE句
		xSql = xSql & " WHERE パターン.[企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)					'企業CD…Numeric(8, 0)
		xSql = xSql & " AND パターン.[発注分類設定単位] = ?"
		Call xParameterList.AddNumeric(apintSearch_HacchuBunruiTani, 1, 0)		'発注分類設定単位…Numeric(1, 0)
		If apintSearch_GyotaiTenpoCd > 0 Then
			If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
				xSql = xSql & " AND パターン.[業態店舗CD] = ?"
			Else
				If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
					xSql = xSql & " AND メニュー.[業態CD] = ?"
				Else
					xSql = xSql & " AND メニュー.[店舗CD] = ?"
				End If
			End If
			Call xParameterList.AddNumeric(apintSearch_GyotaiTenpoCd, 4, 0)		'業態店舗CD…Numeric(4, 0)
		End If
		If apintSearch_HacchuBunruiCd > 0 Then
			xSql = xSql & " AND パターン.[発注分類CD] = ?"
			Call xParameterList.AddNumeric(apintSearch_HacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
		End If
		xSql = xSql & " AND パターン.[支援単位] = ?"
		Call xParameterList.AddNumeric(apintSearch_SupportTani, 1, 0)			'支援単位…Numeric(1, 0)
		xSql = xSql & " AND パターン.[支援ﾊﾟﾀｰﾝ] = ?"
		Call xParameterList.AddNumeric(apintSearch_SupportPattern, 1, 0)		'支援ﾊﾟﾀｰﾝ…Numeric(1, 0)
		xSql = xSql & " AND パターン.[登録方法] = ?"
		Call xParameterList.AddNumeric(apintSearch_RegistMethod, 1, 0)			'登録方法…Numeric(1, 0)
		If apintSearch_SupportTani = P_CON_SUPPORT_TANI_COMMON Then
			xSql = xSql & " AND NOT EXISTS "
			xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] AS 個別パターン WITH(NOLOCK)"
			xSql = xSql & " WHERE 個別パターン.[企業CD] = 発注分類.[企業CD]"
			If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
				xSql = xSql & " AND 個別パターン.[業態店舗CD] = 発注分類.[業態CD]"
				xSql = xSql & " AND 個別パターン.[発注分類CD] = 発注分類.[発注分類CD]"
				xSql = xSql & " AND 個別パターン.[発注分類設定単位] = 1"
			Else
				xSql = xSql & " AND 個別パターン.[業態店舗CD] = 発注分類.[店舗CD]"
				xSql = xSql & " AND 個別パターン.[発注分類CD] = 発注分類.[発注分類CD]"
				xSql = xSql & " AND 個別パターン.[発注分類設定単位] = 2"
			End If
			xSql = xSql & " AND 個別パターン.[支援単位] = 1"
			xSql = xSql & ")"
		End If
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択有無] = 0"
		xSql = xSql & " OR EXISTS "
		xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
		xSql = xSql & " AND EXISTS "
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ部門] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_ﾒﾆｭｰ部門].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[業態CD] = メニュー.[業態CD]"
			xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.[ﾒﾆｭｰ部門CD]"
			xSql = xSql & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
			xSql = xSql & ")"
		Else
			xSql = xSql & "(SELECT * FROM [M_店舗ﾒﾆｭｰ部門] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ部門].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.[ﾒﾆｭｰ部門CD]"
			xSql = xSql & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
		xSql = xSql & ")"
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰ部門選択有無] = 0"
		xSql = xSql & " OR EXISTS "
		xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ部門] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ部門].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
		xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = メニュー.[ﾒﾆｭｰ部門CD]"
		xSql = xSql & ")"
		xSql = xSql & ")"
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰ分類1選択有無] = 0"
		xSql = xSql & " OR EXISTS "
		xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
		xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類区分] = 1"
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ分類選択] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_ﾒﾆｭｰ分類選択].[企業CD] = メニュー.[企業CD]"
		xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分] = 1"
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 2)"
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[業態CD]"
		Else
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 1)"
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[店舗CD]"
		End If
		xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
		xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD] = [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ")"
		xSql = xSql & ")"
		xSql = xSql & ")"
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰ分類2選択有無] = 0"
		xSql = xSql & " OR EXISTS "
		xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
		xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類区分] = 2"
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_ﾒﾆｭｰ分類選択] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_ﾒﾆｭｰ分類選択].[企業CD] = メニュー.[企業CD]"
		xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類区分] = 2"
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 2)"
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[業態CD]"
		Else
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[Key区分] IN (0, 1)"
			xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[KeyCD] = メニュー.[店舗CD]"
		End If
		xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
		xSql = xSql & " AND [M_ﾒﾆｭｰ分類選択].[ﾒﾆｭｰ分類CD] = [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ")"
		xSql = xSql & ")"
		xSql = xSql & ")"
		xSql = xSql & " AND (([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞ指定条件] = " & P_CON_SHITEI_METHOD_VALUE
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞFROM] = '' OR メニュー.[ﾒﾆｭｰCD] = [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞFROM]))"
		xSql = xSql & " OR ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞ指定条件] = " & P_CON_SHITEI_METHOD_MULTIPLE
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞ入力有無] = 0"
		xSql = xSql & " OR EXISTS "
		xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｺｰﾄﾞ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｺｰﾄﾞ].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
		xSql = xSql & " AND [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｺｰﾄﾞ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
		xSql = xSql & ")))"
		xSql = xSql & " OR ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞ指定条件] = " & P_CON_SHITEI_METHOD_PREFIX_SEARCH
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞFROM] = '' OR メニュー.[ﾒﾆｭｰCD] like [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞFROM] + '%'))"
		xSql = xSql & " OR ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞ指定条件] = " & P_CON_SHITEI_METHOD_RANGE
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞFROM] = '' OR メニュー.[ﾒﾆｭｰCD] >= [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞFROM])"
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞTO] = '' OR メニュー.[ﾒﾆｭｰCD] <= [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰｺｰﾄﾞTO]))"
		xSql = xSql & ")"
		xSql = xSql & " AND ([M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰ名称] = '' OR メニュー.[ﾒﾆｭｰ名称] like '%' + [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾒﾆｭｰ名称] + '%')"
		If apintSearch_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI And apintSearch_RegistMethod = P_CON_REGIST_METHOD_ADD And vstrRecipeUpdateDate <> "0000/00/00" Then
			xstrRecipeUpdateDate = vstrRecipeUpdateDate
		Else
			xstrRecipeUpdateDate = ""
		End If
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND (EXISTS "
			xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			If xstrRecipeUpdateDate <> "" Then
				If vblnRecipeUpdateDateFlg Then
					xSql = xSql & " AND [M_ﾚｼﾋﾟ].[更新日付] >= ?"
				Else
					xSql = xSql & " AND ([M_ﾚｼﾋﾟ].[更新日付] >= ? OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾚｼﾋﾟ更新日] = 0)"
				End If
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
			End If
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " OR EXISTS "
				xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [TMP_半製品レシピ更新日時] WITH(NOLOCK)"
				xSql = xSql & " WHERE [TMP_半製品レシピ更新日時].[企業CD] = [M_ﾚｼﾋﾟ].[企業CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[半製品企業食材CD] = [M_ﾚｼﾋﾟ].[食材CD]"
				If vblnRecipeUpdateDateFlg Then
					xSql = xSql & " AND [TMP_半製品レシピ更新日時].[マスタ更新日時] >= ?"
				Else
					xSql = xSql & " AND ([TMP_半製品レシピ更新日時].[マスタ更新日時] >= ? OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾚｼﾋﾟ更新日] = 0)"
				End If
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
				xSql = xSql & ")"
				xSql = xSql & ")"
			End If
			xSql = xSql & ")"
		Else
			xSql = xSql & " AND (EXISTS "
			xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			If xstrRecipeUpdateDate <> "" Then
				If vblnRecipeUpdateDateFlg Then
					xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[更新日付] >= ?"
				Else
					xSql = xSql & " AND ([M_店舗ﾚｼﾋﾟ].[更新日付] >= ? OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾚｼﾋﾟ更新日] = 0)"
				End If
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
			End If
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " OR EXISTS "
				xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
				xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [TMP_半製品レシピ更新日時] WITH(NOLOCK)"
				xSql = xSql & " WHERE [TMP_半製品レシピ更新日時].[企業CD] = [M_店舗ﾚｼﾋﾟ].[企業CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[半製品企業食材CD] = [M_店舗ﾚｼﾋﾟ].[食材CD]"
				If vblnRecipeUpdateDateFlg Then
					xSql = xSql & " AND [TMP_半製品レシピ更新日時].[マスタ更新日時] >= ?"
				Else
					xSql = xSql & " AND ([TMP_半製品レシピ更新日時].[マスタ更新日時] >= ? OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾚｼﾋﾟ更新日] = 0)"
				End If
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
				xSql = xSql & ")"
				xSql = xSql & ")"
			End If
			xSql = xSql & " OR EXISTS "
			xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
			xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			xSql = xSql & " AND NOT EXISTS "
			xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				If vblnRecipeUpdateDateFlg Then
					xSql = xSql & " AND [M_ﾚｼﾋﾟ].[更新日付] >= ?"
				Else
					xSql = xSql & " AND ([M_ﾚｼﾋﾟ].[更新日付] >= ? OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾚｼﾋﾟ更新日] = 0)"
				End If
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
			End If
			xSql = xSql & ")"
			If xstrRecipeUpdateDate <> "" Then
				xSql = xSql & " OR EXISTS "
				xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = メニュー.[業態CD]"
				xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
				xSql = xSql & " AND NOT EXISTS"
				xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = メニュー.[企業CD]"
				xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = メニュー.[店舗CD]"
				xSql = xSql & ")"
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [TMP_半製品レシピ更新日時] WITH(NOLOCK)"
				xSql = xSql & " WHERE [TMP_半製品レシピ更新日時].[企業CD] = [M_ﾚｼﾋﾟ].[企業CD]"
				xSql = xSql & " AND [TMP_半製品レシピ更新日時].[半製品企業食材CD] = [M_ﾚｼﾋﾟ].[食材CD]"
				If vblnRecipeUpdateDateFlg Then
					xSql = xSql & " AND ([TMP_半製品レシピ更新日時].[マスタ更新日時] >= ? OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾚｼﾋﾟ更新日] = 0)"
				Else
					xSql = xSql & " AND [TMP_半製品レシピ更新日時].[マスタ更新日時] >= ?"
				End If
				Call xParameterList.AddVarchar(xstrRecipeUpdateDate, 10)	'更新日付…Varchar(10)
				xSql = xSql & ")"
				xSql = xSql & ")"
			End If
			xSql = xSql & ")"
		End If
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			If vblnMenuKikanFlg Then
				xSql = xSql & " AND (メニュー.[予約日] <= ? AND メニュー.[終了日] >= ?)"
			Else
				xSql = xSql & " AND ((メニュー.[予約日] <= ? AND メニュー.[終了日] >= ?)"
				xSql = xSql & " OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[利用可能ﾒﾆｭｰ] = 0)"
			End If
			Call xParameterList.AddVarchar(vstrMenuKikanT, 10)	'予約日…Varchar(10)
			Call xParameterList.AddVarchar(vstrMenuKikanF, 10)	'終了日…Varchar(10)
		Else
			If vblnMenuKikanFlg Then
				xSql = xSql & " AND (メニュー.[ﾒﾆｭｰ開始日] <= ? AND メニュー.[ﾒﾆｭｰ終了日] >= ?)"
			Else
				xSql = xSql & " AND ((メニュー.[ﾒﾆｭｰ開始日] <= ? AND メニュー.[ﾒﾆｭｰ終了日] >= ?)"
				xSql = xSql & " OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[利用可能ﾒﾆｭｰ] = 0)"
			End If
			Call xParameterList.AddVarchar(vstrMenuKikanT, 10)	'ﾒﾆｭｰ開始日…Varchar(10)
			Call xParameterList.AddVarchar(vstrMenuKikanF, 10)	'ﾒﾆｭｰ終了日…Varchar(10)
			xSql = xSql & " AND NOT EXISTS "
			xSql = xSql & "(SELECT * FROM (" & P_CON_VM_TENPO_USE_MENU & ") AS TMP"
			xSql = xSql & " WHERE TMP.[企業CD] = メニュー.[企業CD]"
			xSql = xSql & " AND TMP.[店舗CD] = メニュー.[店舗CD]"
			xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = メニュー.[ﾒﾆｭｰCD]"
			If vblnMenuKikanFlg Then
				xSql = xSql & " AND (TMP.[ﾒﾆｭｰ開始日] <= ? AND TMP.[ﾒﾆｭｰ終了日] >= ?)"
			Else
				xSql = xSql & " AND ((TMP.[ﾒﾆｭｰ開始日] <= ? AND TMP.[ﾒﾆｭｰ終了日] >= ?)"
				xSql = xSql & " OR [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[利用可能ﾒﾆｭｰ] = 0)"
			End If
			Call xParameterList.AddVarchar(vstrMenuKikanT, 10)	'ﾒﾆｭｰ開始日…Varchar(10)
			Call xParameterList.AddVarchar(vstrMenuKikanF, 10)	'ﾒﾆｭｰ終了日…Varchar(10)
			xSql = xSql & " AND TMP.[ﾒﾆｭｰ開始日] < メニュー.[ﾒﾆｭｰ開始日]"
			xSql = xSql & ")"
		End If
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistMenu_Pattern(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	Set xParameterList = Nothing
	
	afSearchLogic_RegistMenu_Pattern = True
	
End Function


Function afSearchLogic_RegistHacchuBunrui_Jyoken(ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afSearchLogic_RegistHacchuBunrui_Jyoken()
'*  機能概要    : 表示対象発注分類データをテーブルに登録(条件指定時)
'*  引数        : ByVal vstrCreateDate    : 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	
	afSearchLogic_RegistHacchuBunrui_Jyoken = False
	
	Set xParameterList = New ParameterList
	
	'表示対象発注分類データをテーブルに登録
	'SQL文
	xSql = "DELETE FROM [WTM_OB作成支援_発注分類]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistHacchuBunrui_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	'SQL文
	xSql = "INSERT INTO [WTM_OB作成支援_発注分類]"
	xSql = xSql & " "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[業態店舗名称]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[発注分類名称]"
	xSql = xSql & ",[変更前食材件数]"
	xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	xSql = xSql & ",[ﾊﾟﾀｰﾝID]"
	xSql = xSql & ",[支援ﾊﾟﾀｰﾝ]"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS SESSIONID"
	xSql = xSql & ",? AS 作成日時"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	xSql = xSql & ",発注分類.[企業CD]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & ",発注分類.[業態CD]"
		xSql = xSql & ",0 AS [店舗CD]"
		xSql = xSql & ",[M_業態].[業態名称] AS [業態店舗名称]"
	Else
		xSql = xSql & ",0 AS [業態CD]"
		xSql = xSql & ",発注分類.[店舗CD]"
		xSql = xSql & ",WK_店舗.[店舗名称] AS [業態店舗名称]"
	End If
	xSql = xSql & ",発注分類.[発注分類CD]"
	xSql = xSql & ",発注分類.[発注分類名称]"
	xSql = xSql & ",ISNULL(オーダーブック食材.食材件数, 0) AS [変更前食材件数]"
	xSql = xSql & ",1 AS [選択ﾌﾗｸﾞ]"
	xSql = xSql & ",0 AS [ﾊﾟﾀｰﾝID]"
	xSql = xSql & ",? AS [支援ﾊﾟﾀｰﾝ]"
	Call xParameterList.AddNumeric(apintSearch_SupportPattern, 1, 0)		'支援ﾊﾟﾀｰﾝ…Numeric(1, 0)
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " FROM [M_業態発注分類] AS 発注分類 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_業態] WITH(NOLOCK)"
		xSql = xSql & " ON [M_業態].[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND [M_業態].[業態CD] = 発注分類.[業態CD]"
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "(SELECT"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ",COUNT([食材CD]) AS 食材件数"
		xSql = xSql & " FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
		xSql = xSql & " GROUP BY"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ") AS オーダーブック食材"
		xSql = xSql & " ON オーダーブック食材.[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND オーダーブック食材.[業態CD] = 発注分類.[業態CD]"
		xSql = xSql & " AND オーダーブック食材.[発注分類CD] = 発注分類.[発注分類CD]"
	Else
		xSql = xSql & " FROM [M_発注分類] AS 発注分類 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " ON WK_店舗.[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND WK_店舗.[店舗CD] = 発注分類.[店舗CD]"
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "(SELECT"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ",COUNT([食材CD]) AS 食材件数"
		xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
		xSql = xSql & " GROUP BY"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ") AS オーダーブック食材"
		xSql = xSql & " ON オーダーブック食材.[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND オーダーブック食材.[店舗CD] = 発注分類.[店舗CD]"
		xSql = xSql & " AND オーダーブック食材.[発注分類CD] = 発注分類.[発注分類CD]"
	End If
	xSql = xSql & " WHERE 発注分類.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)					'企業CD…Numeric(8, 0)
	If apintSearch_GyotaiTenpoCd > 0 Then
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND 発注分類.[業態CD] = ?"
			Call xParameterList.AddNumeric(apintSearch_GyotaiTenpoCd, 4, 0)	'業態CD…Numeric(4, 0)
		Else
			xSql = xSql & " AND 発注分類.[店舗CD] = ?"
			Call xParameterList.AddNumeric(apintSearch_GyotaiTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)
		End If
	End If
	If apintSearch_HacchuBunruiCd > 0 Then
		xSql = xSql & " AND 発注分類.[発注分類CD] = ?"
		Call xParameterList.AddNumeric(apintSearch_HacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	End If
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistHacchuBunrui_Jyoken(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afSearchLogic_RegistHacchuBunrui_Jyoken = True
	
End Function


Function afSearchLogic_RegistHacchuBunrui_Pattern(ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afSearchLogic_RegistHacchuBunrui_Pattern()
'*  機能概要    : 表示対象発注分類データをテーブルに登録(パターン利用登録時)
'*  引数        : ByVal vstrCreateDate    : 作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	
	afSearchLogic_RegistHacchuBunrui_Pattern = False
	
	Set xParameterList = New ParameterList
	
	'表示対象発注分類データをテーブルに登録
	'SQL文
	xSql = "DELETE FROM [WTM_OB作成支援_発注分類]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistHacchuBunrui_Pattern(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	'SQL文
	xSql = "INSERT INTO [WTM_OB作成支援_発注分類]"
	xSql = xSql & " "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[業態店舗名称]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[発注分類名称]"
	xSql = xSql & ",[変更前食材件数]"
	xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	xSql = xSql & ",[ﾊﾟﾀｰﾝID]"
	xSql = xSql & ",[支援ﾊﾟﾀｰﾝ]"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS SESSIONID"
	xSql = xSql & ",? AS 作成日時"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(vstrCreateDate, 19)			'作成日時…Varchar(19)
	xSql = xSql & ",発注分類.[企業CD]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & ",発注分類.[業態CD]"
		xSql = xSql & ",0 AS [店舗CD]"
		xSql = xSql & ",[M_業態].[業態名称] AS [業態店舗名称]"
	Else
		xSql = xSql & ",0 AS [業態CD]"
		xSql = xSql & ",発注分類.[店舗CD]"
		xSql = xSql & ",WK_店舗.[店舗名称] AS [業態店舗名称]"
	End If
	xSql = xSql & ",発注分類.[発注分類CD]"
	xSql = xSql & ",発注分類.[発注分類名称]"
	xSql = xSql & ",ISNULL(オーダーブック食材.食材件数, 0) AS [変更前食材件数]"
	xSql = xSql & ",1 AS [選択ﾌﾗｸﾞ]"
	xSql = xSql & ",パターン.[ﾊﾟﾀｰﾝID]"
	xSql = xSql & ",? AS [支援ﾊﾟﾀｰﾝ]"
	Call xParameterList.AddNumeric(apintSearch_SupportPattern, 1, 0)		'支援ﾊﾟﾀｰﾝ…Numeric(1, 0)
	'FROM句
	xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] AS パターン WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件] WITH(NOLOCK)"
	xSql = xSql & " ON [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件].[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
	If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " INNER JOIN [M_業態発注分類] AS 発注分類 WITH(NOLOCK)"
		xSql = xSql & " ON 発注分類.[企業CD] = パターン.[企業CD]"
		If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
			xSql = xSql & " AND 発注分類.[業態CD] = パターン.[業態店舗CD]"
		End if
		xSql = xSql & " AND 発注分類.[発注分類CD] = パターン.[発注分類CD]"
		xSql = xSql & " INNER JOIN [M_業態] WITH(NOLOCK)"
		xSql = xSql & " ON [M_業態].[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND [M_業態].[業態CD] = 発注分類.[業態CD]"
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "(SELECT"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ",COUNT([食材CD]) AS 食材件数"
		xSql = xSql & " FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
		xSql = xSql & " GROUP BY"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[業態CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ") AS オーダーブック食材"
		xSql = xSql & " ON オーダーブック食材.[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND オーダーブック食材.[業態CD] = 発注分類.[業態CD]"
		xSql = xSql & " AND オーダーブック食材.[発注分類CD] = 発注分類.[発注分類CD]"
	Else
		xSql = xSql & " INNER JOIN [M_発注分類] AS 発注分類 WITH(NOLOCK)"
		xSql = xSql & " ON 発注分類.[企業CD] = パターン.[企業CD]"
		If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
			xSql = xSql & " AND 発注分類.[店舗CD] = パターン.[業態店舗CD]"
		End if
		xSql = xSql & " AND 発注分類.[発注分類CD] = パターン.[発注分類CD]"
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " ON WK_店舗.[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND WK_店舗.[店舗CD] = 発注分類.[店舗CD]"
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "(SELECT"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ",COUNT([食材CD]) AS 食材件数"
		xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
		xSql = xSql & " GROUP BY"
		xSql = xSql & " [企業CD]"
		xSql = xSql & ",[店舗CD]"
		xSql = xSql & ",[発注分類CD]"
		xSql = xSql & ") AS オーダーブック食材"
		xSql = xSql & " ON オーダーブック食材.[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND オーダーブック食材.[店舗CD] = 発注分類.[店舗CD]"
		xSql = xSql & " AND オーダーブック食材.[発注分類CD] = 発注分類.[発注分類CD]"
	End If
	'WHERE句
	xSql = xSql & " WHERE パターン.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)					'企業CD…Numeric(8, 0)
	xSql = xSql & " AND パターン.[発注分類設定単位] = ?"
	Call xParameterList.AddNumeric(apintSearch_HacchuBunruiTani, 1, 0)		'発注分類設定単位…Numeric(1, 0)
	If apintSearch_GyotaiTenpoCd > 0 Then
		If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then
			xSql = xSql & " AND パターン.[業態店舗CD] = ?"
		Else
			If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
				xSql = xSql & " AND 発注分類.[業態CD] = ?"
			Else
				xSql = xSql & " AND 発注分類.[店舗CD] = ?"
			End If
		End If
		Call xParameterList.AddNumeric(apintSearch_GyotaiTenpoCd, 4, 0)		'業態店舗CD…Numeric(4, 0)
	End If
	If apintSearch_HacchuBunruiCd > 0 Then
		xSql = xSql & " AND パターン.[発注分類CD] = ?"
		Call xParameterList.AddNumeric(apintSearch_HacchuBunruiCd, 4, 0)	'発注分類CD…Numeric(4, 0)
	End If
	xSql = xSql & " AND パターン.[支援単位] = ?"
	Call xParameterList.AddNumeric(apintSearch_SupportTani, 1, 0)			'支援単位…Numeric(1, 0)
	xSql = xSql & " AND パターン.[支援ﾊﾟﾀｰﾝ] = ?"
	Call xParameterList.AddNumeric(apintSearch_SupportPattern, 1, 0)		'支援ﾊﾟﾀｰﾝ…Numeric(1, 0)
	xSql = xSql & " AND パターン.[登録方法] = ?"
	Call xParameterList.AddNumeric(apintSearch_RegistMethod, 1, 0)			'登録方法…Numeric(1, 0)
	If apintSearch_SupportTani = P_CON_SUPPORT_TANI_COMMON Then
		xSql = xSql & " AND NOT EXISTS "
		xSql = xSql & "(SELECT * FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] AS 個別パターン WITH(NOLOCK)"
		xSql = xSql & " WHERE 個別パターン.[企業CD] = 発注分類.[企業CD]"
		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
			xSql = xSql & " AND 個別パターン.[業態店舗CD] = 発注分類.[業態CD]"
			xSql = xSql & " AND 個別パターン.[発注分類CD] = 発注分類.[発注分類CD]"
			xSql = xSql & " AND 個別パターン.[発注分類設定単位] = 1"
		Else
			xSql = xSql & " AND 個別パターン.[業態店舗CD] = 発注分類.[店舗CD]"
			xSql = xSql & " AND 個別パターン.[発注分類CD] = 発注分類.[発注分類CD]"
			xSql = xSql & " AND 個別パターン.[発注分類設定単位] = 2"
		End If
		xSql = xSql & " AND 個別パターン.[支援単位] = 1"
		xSql = xSql & ")"
	End If
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afSearchLogic_RegistHacchuBunrui_Pattern(search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afSearchLogic_RegistHacchuBunrui_Pattern = True
	
End Function


Function afIsExistSelect(ByVal vSelectValues)
'************************************************************************
'*  関数名      : Function afIsExistSelect()
'*  機能概要    : 選択有無の判定処理
'*  引数        : ByVal vSelectValues : 選択値(IN)
'*  戻り値      : 0:"選択無し"の選択時、1:"選択無し"以外の選択時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function
%>
