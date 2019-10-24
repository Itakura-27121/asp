<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrKitenDay				'基点日
	Dim apblnEnabledZaiko			'在庫が有効な場合取扱日終了日区分を表示
	Dim apblnEnabledOBKubun			'オーダーブック区分が有効か否か
	Dim apblnEnabledFcKubun			'FC区分が有効か否か
	Dim apintDisplayCount			'表示件数
	Dim apstrKigyoShokuzaiCd		'企業食材CD
	Dim apintSortOrder				'表示順
	Dim apblnToriatsukai_Hacchu		'取扱終了日区分（発注・仕入）
	Dim apblnToriatsukai_Zaiko		'取扱終了日区分（在庫）
	Dim apintToriatsukaiKubun		'発注仕入取扱区分
	Dim apintZaikoToriatsukaiKubun  '在庫棚卸取扱区分
	Dim apdateKijunDate				'取扱基準日
	Dim apstrGyotaiCd				'業態CD
	Dim apstrChikuCd				'地区CD
	Dim aplngKigyoCd				'企業CD
	Dim apstrTenpoCodeFrom			'店舗コード(From)
	Dim apstrTenpoCodeTo			'店舗コード(To)
	Dim apstrTenpoCode				'店舗コード(複数)
	Dim apintTenpoCodeMethod		'店舗コード(指定条件)
	Dim apstrTenpoName				'店舗名称
	Dim apintFcKubun				'FC区分
	Dim apblnIncludeTenpoOrderbook	'オーダーブックに登録が有る店舗のみ出力
	Dim apintOrderbookKubun			'「オーダーブックに登録が有る店舗のみ出力」の区分
	Dim apblnExcludeDisconTenpo		'取引終了店舗を出力しない
	Dim apintTorihikiUmuKubun		'取引設定有無区分
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrServerName				'サーバー名
	Dim apstrUpdateDate				'更新日付
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apstrShokuzaiText			'検索条件・食材指定
	Dim apstrShiiresakiText			'検索条件・仕入先
	Dim apstrKigyoText				'検索条件・企業
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apblnRequireShiiresaki		'明細の仕入先要否
	Dim apRequestDataMap
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	
	'--------------------------------------------------
	' 変数初期化処理
	'--------------------------------------------------
	apblnEnabledZaiko		= False
	apblnEnabledOBKubun		= False
	apblnEnabledFcKubun		= False
	apdateKijunDate			= cfSetDatetime()
	apintDisplayCount		= P_CON_MAX_COUNT_DEFAULT
	
	
	'--------------------------------------------------
	' 表示用判定
	'--------------------------------------------------
	If apstrWkComType = CON_SIIRE Then
	    '仕入先ﾛｸﾞｲﾝ時、在庫棚卸取扱区分非表示
	    apblnEnabledZaiko = False
    Else 
        '企業ﾛｸﾞｲﾝ時→在庫基本ﾏｽﾀにデータがある場合のみ表示
		Select Case afExistZaikoKihonMaster()
		Case SQL_NG
			apintDefault_ErrCd = 9999
			Exit Sub
		Case SQL_DATA_NONE
			apblnEnabledZaiko = False
		Case SQL_SUCCESS
			apblnEnabledZaiko = True
		End Select
		If apblnEnabledZaiko = True Then
			'オーダーブック区分が有効か否かを取得
			If Not afGetEnabledOBKubun(apblnEnabledOBKubun) Then
				apintDefault_ErrCd = 9999
				Exit Sub
			End If
		End If
		
		'FC店舗存在チェック
		Select Case afExistFcTenpo()
		Case SQL_NG
			apintDefault_ErrCd = 9999
			Exit Sub
		Case SQL_DATA_NONE
			apblnEnabledFcKubun = False
		Case SQL_SUCCESS
			apblnEnabledFcKubun	= True
		End Select
	End If
	
	If apstrWkComType = CON_SIIRE Then
		'営業所設定存在チェック
		Select Case afExistEigyoshoSetting()
		Case SQL_NG
			apintDefault_ErrCd = 9999
			Exit Sub
		Case SQL_DATA_NONE
			apintTorihikiUmuKubun = P_CON_TORIHIKI_UMU_KUBUN_SHIIRESAKI
		Case SQL_SUCCESS
			apintTorihikiUmuKubun = P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO
		End Select
	End If
	
	
	'--------------------------------------------------
	' セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	Select Case apstrWkComType
	Case CON_HONBU
		'決算日＆月度ﾌﾗｸﾞを取得
		If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
			apintDefault_ErrCd = 1
			Exit Sub
		End If
		
		'起点日を取得
		Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
		Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
		
		'表示店舗一覧のマスタテーブルをチェック
		If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
			apintDefault_ErrCd = 2
			Exit Sub
		End If
	Case CON_SIIRE
		'起点日を取得
		If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
			apintDefault_ErrCd = 2
			Exit Sub
		End If
		
		'企業リストの存在チェック
		If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
			apintDefault_ErrCd = 1
			Exit sub
		End If
	End Select
	
End Sub


Function afExistZaikoKihonMaster()
'************************************************************************
'*  関数名      : Function afExistZaikoKihonMaster
'*  機能概要    : 在庫基本マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	afExistZaikoKihonMaster = cfIsExistData_Param(xSql, xParameterList, "afExistZaikoKihonMaster(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afGetEnabledOBKubun(ByRef rblnEnabledOBKubun)
'************************************************************************
'*  関数名      : Function afGetEnabledOBKubun
'*  機能概要    : オーダーブック区分が有効か否かを取得する処理
'*  引数        : ByRef rblnEnabledOBKubun : オーダーブック区分が有効か否か(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetEnabledOBKubun = False
	rblnEnabledOBKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " CASE WHEN "
	xSql = xSql & "(EXISTS"
	xSql = xSql & " (SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK) ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
	xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = ? AND [M_発注分類].[使用区分] = 0"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " )"
	xSql = xSql & " OR EXISTS"
	xSql = xSql & " (SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK) ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
	xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = ? AND [M_業態発注分類].[使用区分] = 0"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " )"
	xSql = xSql & ") THEN 1 ELSE 0 END AS 有無区分_0"
	xSql = xSql & ",CASE WHEN "
	xSql = xSql & "(EXISTS"
	xSql = xSql & " (SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK) ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
	xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = ? AND [M_発注分類].[使用区分] = 1"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " )"
	xSql = xSql & " OR EXISTS"
	xSql = xSql & " (SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK) ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
	xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = ? AND [M_業態発注分類].[使用区分] = 1"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " )"
	xSql = xSql & ") THEN 1 ELSE 0 END AS 有無区分_1"
	xSql = xSql & ",CASE WHEN "
	xSql = xSql & "(EXISTS"
	xSql = xSql & " (SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK) ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
	xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = ? AND [M_発注分類].[使用区分] = 2"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " )"
	xSql = xSql & " OR EXISTS"
	xSql = xSql & " (SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK) ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
	xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = ? AND [M_業態発注分類].[使用区分] = 2"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " )"
	xSql = xSql & ") THEN 1 ELSE 0 END AS 有無区分_2"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetEnabledOBKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
		If cfTryCStr(xTempTbl(2, 0)) = "1" Then
			rblnEnabledOBKubun	= True
		Else
			If cfTryCStr(xTempTbl(0, 0)) = "1" And cfTryCStr(xTempTbl(1, 0)) = "1" Then
				rblnEnabledOBKubun	= True
			End If
		End If
	End Select
	Set xParameterList = Nothing
	
	afGetEnabledOBKubun = True
	
End Function


Function afExistFcTenpo()
'************************************************************************
'*  関数名      : Function afExistFcTenpo
'*  機能概要    : FC店舗存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_店舗]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [真FC区分] = 1"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	afExistFcTenpo = cfIsExistData_Param(xSql, xParameterList, "afExistFcTenpo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afExistEigyoshoSetting()
'************************************************************************
'*  関数名      : Function afExistEigyoshoSetting
'*  機能概要    : 営業所設定存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 8, 0)		'営業所CD:Numeric(8, 0)
	
	afExistEigyoshoSetting = cfIsExistData_Param(xSql, xParameterList, "afExistEigyoshoSetting(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function
%>
