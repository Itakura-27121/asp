<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfg40/const.asp"-->
<!--#INCLUDE FILE="../tmfg40/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName						= apRequestDataMap.GetStr("strLogName")
	apstrKitenDay						= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apblnEnabledZaiko					= apRequestDataMap.GetBool("blnEnabledZaiko")
	apintDisplayCount					= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apstrKigyoShokuzaiCd				= apRequestDataMap.GetStr("strKigyoShokuzaiCd")
	apintSortOrder						= apRequestDataMap.GetInt("intSortOrder", cfIIf(apstrWkComType = CON_SIIRE, P_CON_SORT_ORDER_EIGYOSHO_CD, P_CON_SORT_ORDER_GYOTAI_CD))
	apblnToriatsukai_Hacchu				= apRequestDataMap.GetBool("blnToriatsukai_Hacchu")
	apblnToriatsukai_Zaiko				= apRequestDataMap.GetBool("blnToriatsukai_Zaiko")
	apintToriatsukaiKubun				= apRequestDataMap.GetInt("intToriatsukaiKubun", G_CON_TORIATSUKAI_KUBUN_ALL)
	apintZaikoToriatsukaiKubun			= apRequestDataMap.GetInt("intZaikoToriatsukaiKubun", G_CON_TORIATSUKAI_KUBUN_ALL)
	apdateKijunDate						= apRequestDataMap.GetStr("dateKijunDate")
	apstrGyotaiCd						= apRequestDataMap.GetStr("strGyotaiCd")
	apstrChikuCd						= apRequestDataMap.GetStr("strChikuCd")
	aplngKigyoCd						= apRequestDataMap.GetLng("lngKigyoCd", 0)
	apstrTenpoCodeFrom					= apRequestDataMap.GetStr("strTenpoCodeFrom")
	apstrTenpoCodeTo					= apRequestDataMap.GetStr("strTenpoCodeTo")
	apstrTenpoCode						= apRequestDataMap.GetStr("strTenpoCode")
	apintTenpoCodeMethod				= apRequestDataMap.GetInt("intTenpoCodeMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrTenpoName						= apRequestDataMap.GetStr("strTenpoName")
	apintFcKubun						= apRequestDataMap.GetInt("intFcKubun", P_CON_FC_KUBUN_DIRECT)
	apblnIncludeTenpoOrderbook			= apRequestDataMap.GetBool("blnIncludeTenpoOrderbook")
	apintOrderbookKubun					= apRequestDataMap.GetInt("intOrderbookKubun", P_CON_ORDERBOOK_KUBUN_ANY)
	If apstrWkComType = CON_SIIRE Then
	    apintOrderbookKubun = P_CON_ORDERBOOK_KUBUN_HACCHU
	End If
	apblnExcludeDisconTenpo				= apRequestDataMap.GetBool("blnExcludeDisconTenpo")
	apintTorihikiUmuKubun				= apRequestDataMap.GetInt("intTorihikiUmuKubun", P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apstrServerName = cfGetServerName()
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_MeisaiSearch()
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiSearch() Then
			Exit Sub
		End If
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 画面指定に応じてワークテーブルの行番号を更新
	'--------------------------------------------------------
	If apstrSourceId = "" Then
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WM_店舗別食材終了日設定] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ※重要※※※※※
'*              : 店舗の絞込にいつものサブクエリを使用せず、
'*              : [M_店舗詳細].[aspitデータ終了日付]のみを使用している。
'*              : これは、[M_企業修正].[終了店舗表示期間]を加味させないようにするため。
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_店舗別食材終了日設定] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[サーバー名]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[取扱終了日_食材ﾏｽﾀ]"
	xSql = xSql & ",[取扱終了日_店舗仕入先ﾏｽﾀ]"
	xSql = xSql & ",[取扱終了日_発注仕入]"
	xSql = xSql & ",[取扱終了日_在庫]"
	xSql = xSql & ",[取扱終了日_発注仕入_編集]"
	xSql = xSql & ",[取扱終了日_在庫_編集]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[配送部門CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[使用不可店舗]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	xSql = xSql & ",? AS [サーバー名]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
	xSql = xSql & ",TMP_企業店舗仕入先食材.[企業CD]"
	xSql = xSql & ",TMP_企業店舗仕入先食材.[店舗CD]"
	xSql = xSql & ",TMP_企業店舗仕入先食材.[店舗名称]"
	xSql = xSql & ",TMP_企業店舗仕入先食材.取扱終了日_食材"
	xSql = xSql & ",TMP_企業店舗仕入先食材.取引終了日_店舗仕入先"
	xSql = xSql & ",TMP_企業店舗仕入先食材.取扱終了日_発注仕入"
	xSql = xSql & ",TMP_企業店舗仕入先食材.取扱終了日_在庫"
	xSql = xSql & ",TMP_企業店舗仕入先食材.取扱終了日_発注仕入 AS [取扱終了日_発注仕入_編集]"
	xSql = xSql & ",TMP_企業店舗仕入先食材.取扱終了日_在庫 AS [取扱終了日_在庫_編集]"
	xSql = xSql & ",TMP_企業店舗仕入先食材.[企業食材CD]"
	xSql = xSql & ",TMP_企業店舗仕入先食材.仕入先CD"
	xSql = xSql & ",TMP_企業店舗仕入先食材.配送部門CD"
	If apintSortOrder = P_CON_SORT_ORDER_EIGYOSHO_CD Then
		xSql = xSql & ",ISNULL(TMP_企業店舗仕入先食材.[営業所CD], 0) AS [営業所CD]"
	Else
		xSql = xSql & ",0 AS [営業所CD]"
	End If
	If apintSortOrder = P_CON_SORT_ORDER_GYOTAI_CD Then
		xSql = xSql & ",TMP_企業店舗仕入先食材.[業態CD]"
	Else
		xSql = xSql & ",0 AS [業態CD]"
	End If
    xSql = xSql & ",TMP_企業店舗仕入先食材.使用不可店舗"
	xSql = xSql & " FROM "
	'TMP_企業店舗仕入先食材 サブクエリ
	xSql = xSql & "(SELECT"
	xSql = xSql & " TMP_企業店舗食材.[企業CD]"
	xSql = xSql & ",TMP_企業店舗食材.[店舗CD]"
	xSql = xSql & ",TMP_企業店舗食材.[地区CD]"
	xSql = xSql & ",TMP_企業店舗食材.[業態CD]"
	xSql = xSql & ",TMP_企業店舗食材.[店舗名称]"
	xSql = xSql & ",TMP_企業店舗食材.[FCｵｰﾅｰ企業CD]"
	xSql = xSql & ",TMP_企業店舗食材.[FCｻﾞｰ企業CD]"
	xSql = xSql & ",TMP_企業店舗食材.[企業食材CD]"
	xSql = xSql & ",TMP_企業店舗食材.取扱終了日_発注仕入"
	xSql = xSql & ",TMP_企業店舗食材.取扱終了日_在庫"
	xSql = xSql & ",ISNULL([M_店舗仕入先選択].[仕入先CD], 0) AS 仕入先CD"
	xSql = xSql & ",ISNULL(TMP_企業店舗食材.配送部門CD, 0) AS 配送部門CD"
	Select Case apstrWkComType
	Case CON_HONBU, CON_TENPO
		xSql = xSql & ",0 AS [営業所CD]"
	Case CON_SIIRE
		xSql = xSql & ",[M_仕入先営業所設定].[営業所CD]"
	End Select
	xSql = xSql & ",CASE TMP_企業店舗食材.[半製品区分]"
	xSql = xSql & " WHEN 0 THEN ISNULL([M_業者企業食材].[取扱終了日], '9999/99/99')"
	xSql = xSql & " WHEN 1 THEN ISNULL(TMP_企業店舗食材.[半製品取扱終了日], '9999/99/99')"
	xSql = xSql & " END AS 取扱終了日_食材"
	xSql = xSql & ",ISNULL([M_店舗仕入先選択].[取引終了日], '9999/99/99') AS 取引終了日_店舗仕入先"
	xSql = xSql & ",CASE WHEN "
	xSql = xSql & "(NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_使用食材選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = TMP_企業店舗食材.[企業CD]"
	xSql = xSql & " AND [M_使用食材選択].[KeyCD] = TMP_企業店舗食材.[業態CD]"
	xSql = xSql & " AND [M_使用食材選択].[区分] = 0"
	xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = TMP_企業店舗食材.[企業食材CD]"
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_使用食材選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = TMP_企業店舗食材.[企業CD]"
	xSql = xSql & " AND [M_使用食材選択].[KeyCD] = TMP_企業店舗食材.[店舗CD]"
	xSql = xSql & " AND [M_使用食材選択].[区分] = 1"
	xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = TMP_企業店舗食材.[企業食材CD]"
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " THEN 0"
	xSql = xSql & " ELSE 1"
	xSql = xSql & " END AS 使用不可店舗"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [M_店舗].[企業CD]"
	xSql = xSql & ",[M_店舗].[店舗CD]"
	xSql = xSql & ",[M_店舗].[地区CD]"
	xSql = xSql & ",[M_店舗].[業態CD]"
	xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & ",[M_店舗].[FCｵｰﾅｰ企業CD]"
	xSql = xSql & ",[M_店舗].[FCｻﾞｰ企業CD]"
	xSql = xSql & ",[M_企業食材].[企業食材CD]"
	xSql = xSql & ",[M_企業食材].[企業食材名称]"
	xSql = xSql & ",[M_企業食材].[半製品区分]"
	xSql = xSql & ",[M_企業食材].[半製品取扱終了日]"
	xSql = xSql & ",ISNULL([M_店舗別食材終了日設定].[取扱終了日_発注仕入], '9999/99/99') AS 取扱終了日_発注仕入"
	xSql = xSql & ",ISNULL([M_店舗別食材終了日設定].[取扱終了日_在庫], '9999/99/99') AS 取扱終了日_在庫"
	xSql = xSql & ",CASE WHEN [M_企業食材].[配送区分]=1 THEN ISNULL([M_配送店舗設定].配送部門CD,0) ELSE [M_企業食材].配送部門CD END 配送部門CD"
	xSql = xSql & ",CASE"
	xSql = xSql & " WHEN [M_食材店舗単価].[新仕入先開始日] IS NOT NULL THEN [M_食材店舗単価].[新仕入先開始日]"
	xSql = xSql & " WHEN [M_食材店舗単価].[新仕入先開始日] IS NULL AND [M_食材地区単価].[新仕入先開始日] IS NOT NULL THEN [M_食材地区単価].[新仕入先開始日]"
	xSql = xSql & " ELSE [M_企業食材].[新仕入先開始日]"
	xSql = xSql & " END 新仕入先開始日"
	xSql = xSql & ",CASE"
	xSql = xSql & " WHEN [M_食材店舗単価].[新仕入先開始日] IS NOT NULL THEN [M_食材店舗単価].[旧食材ID]"
	xSql = xSql & " WHEN [M_食材店舗単価].[新仕入先開始日] IS NULL AND [M_食材地区単価].[旧食材ID] IS NOT NULL THEN [M_食材地区単価].[旧食材ID]"
	xSql = xSql & " ELSE [M_企業食材].[旧食材ID]"
	xSql = xSql & " END 旧食材ID"
	xSql = xSql & ",CASE"
	xSql = xSql & " WHEN [M_食材店舗単価].[新仕入先開始日] IS NOT NULL THEN [M_食材店舗単価].[新食材ID]"
	xSql = xSql & " WHEN [M_食材店舗単価].[新仕入先開始日] IS NULL AND [M_食材地区単価].[新食材ID] IS NOT NULL THEN [M_食材地区単価].[新食材ID]"
	xSql = xSql & " ELSE [M_企業食材].[新食材ID]"
	xSql = xSql & " END 新食材ID"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN [M_企業食材]"
	xSql = xSql & " ON [M_店舗].[企業CD]=[M_企業食材].[企業CD]"
	xSql = xSql & " LEFT JOIN [M_食材地区単価]"
	xSql = xSql & " ON [M_店舗].[企業CD]=[M_食材地区単価].[企業CD]"
	xSql = xSql & " AND [M_店舗].[地区CD]=[M_食材地区単価].[地区CD]"
	xSql = xSql & " AND [M_企業食材].[企業食材CD]=[M_食材地区単価].[企業食材CD]"
	xSql = xSql & " LEFT JOIN [M_食材店舗単価]"
	xSql = xSql & " ON [M_店舗].[企業CD]=[M_食材店舗単価].[企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD]=[M_食材店舗単価].[店舗CD]"
	xSql = xSql & " AND [M_企業食材].[企業食材CD]=[M_食材店舗単価].[企業食材CD]"
	xSql = xSql & " LEFT JOIN [M_配送店舗設定]"
	xSql = xSql & " ON [M_店舗].[企業CD]=[M_配送店舗設定].[企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD]=[M_配送店舗設定].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_店舗別食材終了日設定] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗別食材終了日設定].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_店舗別食材終了日設定].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " AND [M_店舗別食材終了日設定].[企業食材CD] = [M_企業食材].[企業食材CD]"
	xSql = xSql & ") AS TMP_企業店舗食材"
	xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者企業食材].[食材ID] = CASE WHEN TMP_企業店舗食材.新仕入先開始日 <= ? THEN TMP_企業店舗食材.新食材ID ELSE TMP_企業店舗食材.旧食材ID END"
	Call xParameterList.AddVarchar(apdateKijunDate, 10)					'aspitデータ終了日付, varchar(10)
	xSql = xSql & " LEFT JOIN [M_店舗仕入先選択] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗仕入先選択].[企業CD] = TMP_企業店舗食材.[企業CD]"
	xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = CASE WHEN TMP_企業店舗食材.配送部門CD = 0 THEN TMP_企業店舗食材.[店舗CD] ELSE TMP_企業店舗食材.配送部門CD END"
	xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_業者企業食材].[業者CD]"
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = TMP_企業店舗食材.[企業CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = TMP_企業店舗食材.[店舗CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_業者企業食材].[業者CD]"
	End If
	If apstrWkComType <> CON_SIIRE Then
		xSql = xSql & " WHERE ([M_店舗仕入先選択].[仕入先CD] IS NOT NULL OR TMP_企業店舗食材.[半製品区分] = 1)"
	End If
	xSql = xSql & ") AS TMP_企業店舗仕入先食材"
	'WHERE句
	xSql = xSql & " WHERE TMP_企業店舗仕入先食材.[企業CD] = ?"
	Select Case apstrWkComType
	Case CON_HONBU
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
		'企業では食材使用設定で使用不可の店舗を見せない・仕入先ではグレー表示
		xSql = xSql & " AND TMP_企業店舗仕入先食材.使用不可店舗 = 0"
	Case CON_TENPO
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
		xSql = xSql & " AND TMP_企業店舗仕入先食材.[店舗CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)	        '店舗CD…Numeric(4, 0)  
	Case CON_SIIRE
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)				'企業CD, numeric(8, 0)
		xSql = xSql & " AND TMP_企業店舗仕入先食材.[仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
		If apintTorihikiUmuKubun = P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO Then
			xSql = xSql & " AND TMP_企業店舗仕入先食材.[営業所CD] = ?"
			Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 8, 0)	'営業所CD, numeric(8, 0)
		End If
		xSql = xSql & " AND TMP_企業店舗仕入先食材.配送部門CD = 0"
	End Select
	xSql = xSql & " AND TMP_企業店舗仕入先食材.[企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)
	'閉店店舗対応（終了店舗表示期間を加味しない）
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_店舗詳細] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_店舗詳細].[企業CD] = TMP_企業店舗仕入先食材.[企業CD]"
	xSql = xSql & " AND [M_店舗詳細].[店舗CD] = TMP_企業店舗仕入先食材.[店舗CD]"
	xSql = xSql & " AND [M_店舗詳細].[aspitデータ終了日付] >= ?"
	Call xParameterList.AddVarchar(apdateKijunDate, 10)					'aspitデータ終了日付, varchar(10)
	xSql = xSql & ")"
	If apstrGyotaiCd <> "" And (InStr("," & apstrGyotaiCd & ",", ",0,") = 0) Then
		xSql = xSql & " AND TMP_企業店舗仕入先食材.[業態CD] IN ("
		xArray = Split(apstrGyotaiCd, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'業態CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
	End If
	If apstrChikuCd <> "" And (InStr("," & apstrChikuCd & ",", ",0,") = 0) Then
		xSql = xSql & " AND TMP_企業店舗仕入先食材.[地区CD] IN ("
		xArray = Split(apstrChikuCd, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'地区CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
	End If
	Select Case apintTenpoCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrTenpoCodeFrom <> "" Then
			xSql = xSql & " AND TMP_企業店舗仕入先食材.[店舗CD] = ?"
			Call xParameterList.AddNumeric(apstrTenpoCodeFrom, 8, 0)	'店舗CD…Numeric(4, 0)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrTenpoCodeFrom <> "" Then
			xSql = xSql & " AND CONVERT(Varchar, TMP_企業店舗仕入先食材.[店舗CD]) LIKE ?"
			Call xParameterList.AddVarchar(apstrTenpoCodeFrom & "%", 9)	'店舗CD…Numeric(4, 0)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrTenpoCodeFrom <> "" Then
			xSql = xSql & " AND TMP_企業店舗仕入先食材.[店舗CD] >= ?"
			Call xParameterList.AddNumeric(apstrTenpoCodeFrom, 8, 0)	'店舗CD…Numeric(4, 0)
		End If
		If apstrTenpoCodeTo <> "" Then
			xSql = xSql & " AND TMP_企業店舗仕入先食材.[店舗CD] <= ?"
			Call xParameterList.AddNumeric(apstrTenpoCodeTo, 8, 0)		'店舗CD…Numeric(4, 0)
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrTenpoCode <> "" Then
			xArray = Split(apstrTenpoCode, vbLf)
			xSql = xSql & " AND TMP_企業店舗仕入先食材.[店舗CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)		'店舗CD…Numeric(4, 0)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrTenpoName <> "" Then
		xSql = xSql & " AND TMP_企業店舗仕入先食材.[店舗名称] LIKE ?"
		Call xParameterList.AddVarchar("%" & apstrTenpoName & "%", 52)	'店舗名称…Varchar(50)
	End If
	Select Case apintFcKubun
	Case P_CON_FC_KUBUN_DIRECT
		xSql = xSql & " AND TMP_企業店舗仕入先食材.[FCｵｰﾅｰ企業CD] = 0 AND TMP_企業店舗仕入先食材.[FCｻﾞｰ企業CD] = 0"
	Case P_CON_FC_KUBUN_FC
		xSql = xSql & " AND (TMP_企業店舗仕入先食材.[FCｵｰﾅｰ企業CD] > 0 OR TMP_企業店舗仕入先食材.[FCｻﾞｰ企業CD] > 0)"
	End Select
	Dim xSql_EndDate  '取扱終了日_食材と取引終了日_店舗仕入先の最小値取得SQL
	xSql_EndDate = xSql_EndDate & " CASE WHEN TMP_企業店舗仕入先食材.取扱終了日_食材 < TMP_企業店舗仕入先食材.取引終了日_店舗仕入先" 
	xSql_EndDate = xSql_EndDate & "      THEN TMP_企業店舗仕入先食材.取扱終了日_食材"
	xSql_EndDate = xSql_EndDate & "      ELSE TMP_企業店舗仕入先食材.取引終了日_店舗仕入先" 
	xSql_EndDate = xSql_EndDate & " END "	
	Select Case apintToriatsukaiKubun
	Case G_CON_TORIATSUKAI_KUBUN_USABLE
		'xSql = xSql & " AND TMP_企業店舗仕入先食材.取扱終了日_食材 > ?"
		xSql = xSql & " AND CASE WHEN " & xSql_EndDate & " < TMP_企業店舗仕入先食材.取扱終了日_発注仕入" 
		xSql = xSql & "          THEN " & xSql_EndDate & "" 
		xSql = xSql & "          ELSE TMP_企業店舗仕入先食材.取扱終了日_発注仕入" 
		xSql = xSql & "     END >= ?"
		Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取扱終了日, varchar(10)
	Case G_CON_TORIATSUKAI_KUBUN_DISCON
		'xSql = xSql & " AND TMP_企業店舗仕入先食材.取扱終了日_食材 <= ?"
		xSql = xSql & " AND CASE WHEN " & xSql_EndDate & " < TMP_企業店舗仕入先食材.取扱終了日_発注仕入" 
		xSql = xSql & "          THEN " & xSql_EndDate & "" 
		xSql = xSql & "          ELSE TMP_企業店舗仕入先食材.取扱終了日_発注仕入" 
		xSql = xSql & "     END < ?"		
		Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取扱終了日, varchar(10)
	End Select
	Select Case apintZaikoToriatsukaiKubun
	Case G_CON_TORIATSUKAI_KUBUN_USABLE
		xSql = xSql & " AND TMP_企業店舗仕入先食材.取扱終了日_在庫 >= ?"
		Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取扱終了日_在庫, varchar(10)
	Case G_CON_TORIATSUKAI_KUBUN_DISCON
		xSql = xSql & " AND TMP_企業店舗仕入先食材.取扱終了日_在庫 < ?"
		Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取扱終了日_在庫, varchar(10)
	End Select
	If apblnExcludeDisconTenpo Then
		xSql = xSql & " AND TMP_企業店舗仕入先食材.取引終了日_店舗仕入先 >= ?"
		Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取引終了日, varchar(10)
	End If
	'要検討
	If apblnIncludeTenpoOrderbook Then
		xSql = xSql & " AND (EXISTS "
		xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TMP_企業店舗仕入先食材.[企業CD]"
		xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = TMP_企業店舗仕入先食材.[店舗CD]"
		xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = TMP_企業店舗仕入先食材.[企業食材CD]"
		If apintOrderbookKubun = P_CON_ORDERBOOK_KUBUN_HACCHU Or apintOrderbookKubun = P_CON_ORDERBOOK_KUBUN_ZAIKO Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_発注分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
			xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
			xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
			Select Case apintOrderbookKubun
			Case P_CON_ORDERBOOK_KUBUN_HACCHU
				xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 1)"
			Case P_CON_ORDERBOOK_KUBUN_ZAIKO
				xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 2)"
			End Select
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
		xSql = xSql & " OR EXISTS "
		xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TMP_企業店舗仕入先食材.[企業CD]"
		xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = TMP_企業店舗仕入先食材.[業態CD]"
		xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = TMP_企業店舗仕入先食材.[企業食材CD]"
		If apintOrderbookKubun = P_CON_ORDERBOOK_KUBUN_HACCHU Or apintOrderbookKubun = P_CON_ORDERBOOK_KUBUN_ZAIKO Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_業態発注分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
			xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
			xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
			Select Case apintOrderbookKubun
			Case P_CON_ORDERBOOK_KUBUN_HACCHU
				xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 1)"
			Case P_CON_ORDERBOOK_KUBUN_ZAIKO
				xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 2)"
			End Select
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
		xSql = xSql & ")"
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_search.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xlngKigyoCode
	Dim xintTenpoCode
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko_Edit
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False
	
	xlngKigyoCode				= apRequestDataMap.GetLng("lngKigyoCode_" & vIdx, 0)
	xintTenpoCode				= apRequestDataMap.GetInt("intTenpoCode_" & vIdx, 0)
	xdateEndDate_Hacchu_Edit	= apRequestDataMap.GetStrNullToDefault("dateEndDate_Hacchu_Edit_" & vIdx, "9999/99/99")
	If apblnEnabledZaiko Then
		xdateEndDate_Zaiko_Edit	= apRequestDataMap.GetStrNullToDefault("dateEndDate_Zaiko_Edit_" & vIdx, "9999/99/99")
	Else
		xdateEndDate_Zaiko_Edit	= "9999/99/99"
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_店舗別食材終了日設定] SET"
	xSql = xSql & " [取扱終了日_発注仕入_編集] = ?"
	Call xParameterList.AddVarchar(xdateEndDate_Hacchu_Edit, 10)	'取扱終了日_発注仕入_編集, varchar(10)
	xSql = xSql & ",[取扱終了日_在庫_編集] = ?"
	Call xParameterList.AddVarchar(xdateEndDate_Zaiko_Edit, 10)		'取扱終了日_在庫_編集, varchar(10)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)			'企業CD, numeric(8, 0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(xintTenpoCode, 4, 0)			'店舗CD, numeric(4, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_店舗別食材終了日設定] SET"
	xSql = xSql & " [行番号] = 0"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_店舗別食材終了日設定] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WM_店舗別食材終了日設定].[SESSIONID]"
	xSql = xSql & ",[WM_店舗別食材終了日設定].[作成日時]"
	xSql = xSql & ",[WM_店舗別食材終了日設定].[サーバー名]"
	xSql = xSql & ",[WM_店舗別食材終了日設定].[企業CD]"
	xSql = xSql & ",[WM_店舗別食材終了日設定].[店舗CD]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	Select Case apintSortOrder
	Case P_CON_SORT_ORDER_EIGYOSHO_CD
		xSql = xSql & " [WM_店舗別食材終了日設定].[営業所CD]"
		xSql = xSql & ",[WM_店舗別食材終了日設定].[店舗CD]"
	Case P_CON_SORT_ORDER_GYOTAI_CD
		xSql = xSql & " [WM_店舗別食材終了日設定].[業態CD]"
		xSql = xSql & ",[WM_店舗別食材終了日設定].[店舗CD]"
	Case P_CON_SORT_ORDER_TENPO_CD
		xSql = xSql & " [WM_店舗別食材終了日設定].[店舗CD]"
	End Select
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WM_店舗別食材終了日設定]"
	xSql = xSql & " WHERE [WM_店舗別食材終了日設定].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_店舗別食材終了日設定].[作成日時] = ?"
	xSql = xSql & " AND [WM_店舗別食材終了日設定].[サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_店舗別食材終了日設定].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WM_店舗別食材終了日設定].[作成日時]"
	xSql = xSql & " AND TMP.[サーバー名] = [WM_店舗別食材終了日設定].[サーバー名]"
	xSql = xSql & " AND TMP.[企業CD] = [WM_店舗別食材終了日設定].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [WM_店舗別食材終了日設定].[店舗CD]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WM_店舗別食材終了日設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文
	xSql = ""
	If apstrWkComType <> CON_SIIRE Then
		xSql = xSql & "SELECT TOP 1"
		xSql = xSql & " [M_企業食材].[企業食材CD] + ' ' + [M_企業食材].[企業食材名称] + CASE WHEN ISNULL([M_業者企業食材].[規格], '') = '' THEN '' ELSE + ' ' + [M_業者企業食材].[規格] END AS 食材指定"
		xSql = xSql & ",[M_仕入先].[仕入先略称]"
		xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK)"
		xSql = xSql & " ON [M_業者企業食材].[食材ID] = CASE WHEN [M_企業食材].[新仕入先開始日] <= ? THEN [M_企業食材].[新食材ID] ELSE [M_企業食材].[旧食材ID] END"
		Call xParameterList.AddVarchar(apdateKijunDate, 10)		'新仕入先開始日, varchar(10)
		xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
		xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
		xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)
	Else
		xSql = xSql & "SELECT TOP 1"
		xSql = xSql & " [M_企業食材].[企業食材CD] + ' ' + [M_企業食材].[企業食材名称] + ' ' + [M_業者企業食材].[規格] AS 食材指定"
		xSql = xSql & ",[M_企業].[企業略称]"
		xSql = xSql & " FROM [M_業者企業食材] WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業食材].[企業CD] = [M_業者企業食材].[企業CD]"
		xSql = xSql & " AND [M_企業食材].[企業食材CD] = [M_業者企業食材].[企業食材CD]"
		xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業].[企業CD] = [M_業者企業食材].[企業CD]"
		xSql = xSql & " WHERE [M_業者企業食材].[業者CD] = ?"
		xSql = xSql & " AND [M_業者企業食材].[企業CD] = ?"
		xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'業者CD, numeric(8, 0)
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)
	End If
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		apstrShokuzaiText = cfTryCStr(xTempTbl(0, 0))
		If apstrWkComType <> CON_SIIRE Then
			apstrShiiresakiText = cfTryCStr(xTempTbl(1, 0))
		Else
			apstrKigyoText = cfTryCStr(xTempTbl(1, 0))
		End If
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " ワーク.[企業CD]"					'0
	xSql = xSql & ",ワーク.[店舗CD]"					'1
	xSql = xSql & ",ワーク.[店舗名称]"					'2
	xSql = xSql & ",ワーク.[取扱終了日_食材ﾏｽﾀ]"		'3
	xSql = xSql & ",ワーク.[取扱終了日_店舗仕入先ﾏｽﾀ]"	'4
	xSql = xSql & ",ワーク.[取扱終了日_発注仕入]"		'5
	xSql = xSql & ",ワーク.[取扱終了日_発注仕入_編集]"	'6
	xSql = xSql & ",ワーク.[取扱終了日_在庫]"			'7
	xSql = xSql & ",ワーク.[取扱終了日_在庫_編集]"		'8
	xSql = xSql & ",ワーク.[行番号]"					'9
	xSql = xSql & ",ワーク.[企業食材CD]"				'10
	xSql = xSql & ",企業食材.[企業食材名称]"			'11
	Select Case apstrWkComType
	Case CON_HONBU,CON_TENPO
		xSql = xSql & ",0 AS [営業所CD]"				'12
		xSql = xSql & ",'' AS [営業所名称]"				'13
	Case CON_SIIRE
		xSql = xSql & ",ワーク.[営業所CD]"				'12
		xSql = xSql & ",営業所.[営業所名称]"			'13
	End Select
	xSql = xSql & ",ワーク.[業態CD]"					'14
	xSql = xSql & ",業態.[業態名称]"					'15
	Select Case apstrWkComType
	Case CON_HONBU,CON_TENPO
		xSql = xSql & ",CASE WHEN ワーク.[配送部門CD] = 0"
		xSql = xSql & " THEN [M_仕入先].[仕入先略称]"
		xSql = xSql & " ELSE '(配送)' + 配送部門.[店舗名称]"
		xSql = xSql & " END AS 仕入先"					'16
	Case CON_SIIRE
		xSql = xSql & ",ワーク.使用不可店舗"			'16
	End Select
	xSql = xSql & " FROM [WM_店舗別食材終了日設定] AS ワーク WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_企業食材]"
	xSql = xSql & " AS 企業食材 WITH(NOLOCK)"
	xSql = xSql & " ON 企業食材.[企業CD] = ワーク.[企業CD]"
	xSql = xSql & " AND 企業食材.[企業食材CD] = ワーク.[企業食材CD]"
	xSql = xSql & " LEFT JOIN [M_業態]"
	xSql = xSql & " AS 業態 WITH(NOLOCK)"
	xSql = xSql & " ON 業態.[企業CD] = ワーク.[企業CD]"
	xSql = xSql & " AND 業態.[業態CD] = ワーク.[業態CD]"
	Select Case apstrWkComType
	Case CON_HONBU,CON_TENPO
		xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先].[仕入先CD] = ワーク.[仕入先CD]"
		xSql = xSql & " LEFT JOIN [M_店舗] AS 配送部門 WITH(NOLOCK)"
		xSql = xSql & " ON 配送部門.[企業CD] = ワーク.[企業CD]"
		xSql = xSql & " AND 配送部門.[店舗CD] = ワーク.[配送部門CD]"
	Case CON_SIIRE
		xSql = xSql & " LEFT JOIN [M_仕入先営業所]"
		xSql = xSql & " AS 営業所 WITH(NOLOCK)"
		xSql = xSql & " ON 営業所.[仕入先CD] = ?"
		xSql = xSql & " AND 営業所.[営業所CD] = ワーク.[営業所CD]"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD, numeric(8, 0)
	End Select
	xSql = xSql & " WHERE ワーク.[SESSIONID] = ?"
	xSql = xSql & " AND ワーク.[作成日時] = ?"
	xSql = xSql & " AND ワーク.[サーバー名] = ?"
	xSql = xSql & " AND ワーク.[行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY ワーク.[行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)	'行番号, numeric(4, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)		'行番号, numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
		apblnRequireShiiresaki = False
		If apstrWkComType = CON_HONBU Or apstrWkComType = CON_TENPO Then
			'For xIdx = 0 To UBound(aparrRecordTbl, 2)
			'	If cfTryCStr(aparrRecordTbl(16, xIdx)) <> apstrShiiresakiText Then
			'		apblnRequireShiiresaki = True
			'	End If
			'Next
			apblnRequireShiiresaki = True
		End If
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Const IDX_ENDDATE_SHOKUZAI_CODE		= 10
	Const IDX_ENDDATE_SHOKUZAI_NAME		= 11
	Const IDX_EIGYOSHO_CODE				= 12
	Const IDX_EIGYOSHO_NAME				= 13
	Const IDX_GYOTAI_CODE				= 14
	Const IDX_GYOTAI_NAME				= 15
	Dim xstrShokuzaiText
	Dim xMaxPage			'総ページ数
	Dim xStyleBtnPrev		'前ページボタン表示スタイル
	Dim xStyleBtnNext		'次ページボタン表示スタイル
	Dim xKeyBreakCode
	Dim xKeyBreakName
	Dim xEndDateWidth
	Dim xMeisaiWidth
	Dim xIdx
	
	xstrShokuzaiText = cfHtmlEncode(aparrRecordTbl(IDX_ENDDATE_SHOKUZAI_CODE, 0)) & " " & cfHtmlEncode(aparrRecordTbl(IDX_ENDDATE_SHOKUZAI_NAME, 0)) & " ｛規格｝"
	
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xStyleBtnPrev = "display:none;"
	xStyleBtnNext = "display:none;"
	If apintCurrentPage > 1 Then
		xStyleBtnPrev = "display:inline;"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xStyleBtnNext = "display:inline;"
	End If
	If apstrWkComType <> CON_SIIRE Then
		If apblnEnabledZaiko Then
			xEndDateWidth = "715px"
			If apblnRequireShiiresaki Then
				xMeisaiWidth = "1300px"
			Else
				xMeisaiWidth = "1089px"
			End If
		Else
			xEndDateWidth = "515px"
			If apblnRequireShiiresaki Then
				xMeisaiWidth = "1099px"
			Else
				xMeisaiWidth = "888px"
			End If
		End If
	Else
		xEndDateWidth = "475px"
		xMeisaiWidth = "848px"
	End If
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons" style="margin-top:5px;">
	<table>
	<tr>
		<td colspan="8">
			<div class="divKensakuJyoken" style="margin : 5px;">
				<table>
				<% If apstrWkComType = CON_SIIRE Then %>
				<tr>
					<td>企業名</td>
					<td>：</td>
					<td><% = apstrKigyoText %></td>
				</tr>
				<% End If %>
				<tr>
					<td width="60px">食材指定</td>
					<td>：</td>
					<td><% = apstrShokuzaiText %></td>
				</tr>
				<% If apstrWkComType <> CON_SIIRE Then %>
				<tr>
					<td>仕入先</td>
					<td>：</td>
					<td><% = apstrShiiresakiText %></td>
				</tr>
				<% End If %>
				</table>
			</div>
		</td>
	</tr>
	<tr>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="<% = xStyleBtnPrev %>" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="<% = xStyleBtnPrev %>" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="<% = xStyleBtnNext %>" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="<% = xStyleBtnNext %>" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td width="*">
		</td>
	</tr>
	</table>
</div>
<div>
	<table style="width:<% = xEndDateWidth %>;">
	<tr>
		<td class="cell_right" colspan="7">
			<select id="dateMeisaiDate_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateKijunDate), NULL) %>
			</select>年
			<select id="dateMeisaiDate_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKijunDate), NULL) %>
			</select>月
			<select id="dateMeisaiDate_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateKijunDate), NULL) %>
			</select>日
			<span id="dateMeisaiDate_W">　</span>
			<img name="imgMeisaiDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border" style="width:<% = xMeisaiWidth %>;">
	<%
	xKeyBreakCode = 0
	xKeyBreakName = ""
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Select Case apintSortOrder
			Case P_CON_SORT_ORDER_EIGYOSHO_CD
				If xKeyBreakCode <> cfTryCInt(aparrRecordTbl(IDX_EIGYOSHO_CODE, xIdx), 0) Or xKeyBreakName <> cfTryCStr(aparrRecordTbl(IDX_EIGYOSHO_NAME, xIdx)) Then
					Call asCreateHtml_MeisaiSearch_TableFieldEigyosho(xIdx)
					xKeyBreakCode = cfTryCInt(aparrRecordTbl(IDX_EIGYOSHO_CODE, xIdx), 0)
					xKeyBreakName = cfTryCStr(aparrRecordTbl(IDX_EIGYOSHO_NAME, xIdx))
				End If
			Case P_CON_SORT_ORDER_GYOTAI_CD
				If xKeyBreakCode <> cfTryCInt(aparrRecordTbl(IDX_GYOTAI_CODE, xIdx), 0) Or xKeyBreakName <> cfTryCStr(aparrRecordTbl(IDX_GYOTAI_NAME, xIdx)) Then
					Call asCreateHtml_MeisaiSearch_TableFieldGyotai(xIdx)
					xKeyBreakCode = cfTryCInt(aparrRecordTbl(IDX_GYOTAI_CODE, xIdx), 0)
					xKeyBreakName = cfTryCStr(aparrRecordTbl(IDX_GYOTAI_NAME, xIdx))
				End If
			End Select
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
	<% If apstrWkComType = CON_SIIRE Then %>
	<div class="clearfix" style="margin-top:5px;">
		<div class="left">※</div>
		<div class="left cell_field_gray" style="width:20px;">&nbsp;</div>
		<div class="left">企業設定で使用不可の店舗</div>
	</div>
	<% End If %>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidKijunDate"			value="<% = apdateKijunDate %>" />
<input type="hidden" id="hidEnabledZaiko" 		value="<% = cfIIf(apblnEnabledZaiko, 1, 0) %>">
<input type="hidden" id="hidKigyoShokuzaiCd" 	value="<% = apstrKigyoShokuzaiCd %>">
<input type="hidden" id="hidSortOrder" 			value="<% = apintSortOrder %>">
<input type="hidden" id="hidKigyoCd" 			value="<% = aplngKigyoCd %>">
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
%>
<tr>
	<td class="cell_header cell_center" style="width:60px" nowrap>店舗コード</td>
	<td class="cell_header cell_center" nowrap>店舗名</td>
	<% If apstrWkComType <> CON_SIIRE Then %>
	<td class="cell_header cell_center cell_nopadding" style="width:240px" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
			    <% If apstrWkComType = CON_HONBU Then %>
				<img src="<% = G_CON_IMG_BTN_ALLSETTING %>" name="imgAllSetting_Hacchu" class="img_button" alt="一括設定" title="一括設定"
				 onclick="asSetEndDate(this);" />
				<% End If %>
			</td>
			<td class="cell_center" nowrap>
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'EndDate_Hacchu')">
					取扱終了日（発注・仕入）
				</span>
			</td>
		</tr>
		</table>
	</td>
	<% If apblnEnabledZaiko Then %>
	<td class="cell_header cell_center cell_nopadding" style="width:200px" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<% If apstrWkComType = CON_HONBU Then %>
				<img src="<% = G_CON_IMG_BTN_ALLSETTING %>" name="imgAllSetting_Zaiko" class="img_button" alt="一括設定" title="一括設定"
				 onclick="asSetEndDate(this);" />
                <% End If %>				 
			</td>
			<td class="cell_center" nowrap>
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'EndDate_Zaiko')">
					取扱終了日（在庫）
				</span>
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
	<% End If %>
	<% If apstrWkComType = CON_SIIRE Then %>
	<td class="cell_header cell_center cell_nopadding" style="width:200px" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% = G_CON_IMG_BTN_ALLSETTING %>" name="imgAllSetting_Hacchu" class="img_button" alt="一括設定" title="一括設定"
				 onclick="asSetEndDate(this);" />
			</td>
			<td class="cell_center" nowrap>
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'EndDate_Hacchu_Shiiresaki')">
					取扱終了日
				</span>
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
	<td class="cell_header cell_center" style="width:170px" nowrap>
		<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'EndDate_Shokuzai')">
			取扱終了日（食材マスタ）
		</span>
	</td>
	<td class="cell_header cell_center" style="width:180px" nowrap>
		<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'EndDate_TenpoShiiresaki')">
			取引終了日（店舗仕入先マスタ）
		</span>
	</td>
	<% If apstrWkComType <> CON_SIIRE Then %>
	<td class="cell_header cell_center" style="width:200px" nowrap>
		仕入先
	</td>
	<% End If %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableFieldEigyosho(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldEigyosho()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(表示順が営業所CDでのキーブレーク時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Const IDX_EIGYOSHO_CODE					= 12
	Const IDX_EIGYOSHO_NAME					= 13
	Dim xColSpan
	Dim xText
	xText = aparrRecordTbl(IDX_EIGYOSHO_CODE, vIdx) & "：" & aparrRecordTbl(IDX_EIGYOSHO_NAME, vIdx)
	xColSpan = 5
	If apblnEnabledZaiko Then
		xColSpan = xColSpan + 1
	End If
	If apblnRequireShiiresaki Then
		xColSpan = xColSpan + 1
	End If
%>
<tr>
	<td class="cell_break_level1 cell_left" colspan="<% = xColSpan %>" nowrap><% = xText %></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableFieldGyotai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldGyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(表示順が業態CDでのキーブレーク時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Const IDX_GYOTAI_CODE					= 14
	Const IDX_GYOTAI_NAME					= 15
	Dim xColSpan
	Dim xText
	xText = aparrRecordTbl(IDX_GYOTAI_CODE, vIdx) & "：" & aparrRecordTbl(IDX_GYOTAI_NAME, vIdx)
	xColSpan = 5
	If apblnEnabledZaiko Then
		xColSpan = xColSpan + 1
	End If
	If apblnRequireShiiresaki Then
		xColSpan = xColSpan + 1
	End If
%>
<tr>
	<td class="cell_break_level1 cell_left" colspan="<% = xColSpan %>" nowrap><% = xText %></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'************************************************************************
	Const IDX_KIGYO_CODE			= 0
	Const IDX_TENPO_CODE			= 1
	Const IDX_TENPO_NAME			= 2
	Const IDX_ENDDATE_SHOKUZAI		= 3
	Const IDX_ENDDATE_TENPO_SHIIRE	= 4
	Const IDX_ENDDATE_HACCHU		= 5
	Const IDX_ENDDATE_HACCHU_EDIT	= 6
	Const IDX_ENDDATE_ZAIKO			= 7
	Const IDX_ENDDATE_ZAIKO_EDIT	= 8
	Const IDX_SHIIRESAKI			= 16
	Const IDX_DISABLED				= 16
	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Edit
	Dim xblnModified_Hacchu
	Dim xblnModified_Zaiko
	Dim xFieldClass
	xdateEndDate_Hacchu		 = afFormat_Date(aparrRecordTbl(IDX_ENDDATE_HACCHU, vIdx))
	xdateEndDate_Hacchu_Edit = afFormat_Date(aparrRecordTbl(IDX_ENDDATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko		 = afFormat_Date(aparrRecordTbl(IDX_ENDDATE_ZAIKO, vIdx))
	xdateEndDate_Zaiko_Edit	 = afFormat_Date(aparrRecordTbl(IDX_ENDDATE_ZAIKO_EDIT, vIdx))
	xblnModified_Hacchu		 = (xdateEndDate_Hacchu <> xdateEndDate_Hacchu_Edit)
	xblnModified_Zaiko		 = (xdateEndDate_Zaiko <> xdateEndDate_Zaiko_Edit)
	xFieldClass = "cell_field"
	If apstrWkComType = CON_SIIRE Then
		If aparrRecordTbl(IDX_DISABLED, vIdx) Then
			'仕入先の使用不可店舗はグレー'
			xFieldClass = "cell_field cell_field_gray"
		End If
	End If
%>
<tr>
	<td class="<% = xFieldClass %> cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_TENPO_CODE, vIdx)) %>
		<input type="hidden" id="lngKigyoCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_KIGYO_CODE, vIdx) %>" />
		<input type="hidden" id="intTenpoCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_TENPO_CODE, vIdx) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_ENDDATE_SHOKUZAI, vIdx) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_ENDDATE_TENPO_SHIIRE, vIdx) %>" />
	</td>
	<td class="<% = xFieldClass %> cell_left" id="tdTenpoName_<% = vIdx %>" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_TENPO_NAME, vIdx)) %>
	</td>
	<td class="<% = xFieldClass %> cell_center <% = cfIIf(xblnModified_Hacchu, "cell_field_orange", "") %>" id="tdEndDate_Hacchu_<% = vIdx %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_left" style="width:80px" nowrap>
		    <% If apstrWkComType <> CON_TENPO Then %>
				<img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" id="imgSettingEndDate_Hacchu_Set_<% = vIdx %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="設定" title="設定"
				 onclick="asSetEndDate(this, <% = vIdx %>);" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "inline", "none") %>"
				 />
				<img src="<% = G_CON_IMG_BTN_CLEAR_MEDIUM %>" id="imgSettingEndDate_Hacchu_Clear_<% = vIdx %>" name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% = vIdx %>);" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "none", "inline") %>"
				 />		
			<% Else %>
				<img src="<% = G_CON_IMG_BTN_SUB_SETTING_OFF %>" id="imgSettingEndDate_Hacchu_Set_<% = vIdx %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="設定不可" title="設定不可"
				 onclick="" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "inline", "none") %>"
				 />
				<img src="<% = G_CON_IMG_BTN_CLEAR_MEDIUM_OFF %>" id="imgSettingEndDate_Hacchu_Clear_<% = vIdx %> name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア不可" title="クリア不可"
				 onclick="" style="display:<% = cfIIf(xdateEndDate_Hacchu_Edit = "", "none", "inline") %>"
				 />						
			<% End If %>
			</td>
			<td class="cell_center" nowrap>
				<input type="hidden" id="dateEndDate_Hacchu_<% = vIdx %>" value="<% = xdateEndDate_Hacchu %>" />
				<input type="hidden" id="dateEndDate_Hacchu_Edit_<% = vIdx %>" class="dateEndDate_Hacchu" value="<% = xdateEndDate_Hacchu_Edit %>" />
				<span id="lblEndDate_Hacchu_<% = vIdx %>" class="lblEndDate_Hacchu"><% = xdateEndDate_Hacchu_Edit %></span>
			</td>
		</tr>
		</table>
	</td>
	<% If apblnEnabledZaiko Then %>
	<td class="<% = xFieldClass %> cell_center <% = cfIIf(xblnModified_Zaiko, "cell_field_orange", "") %>" id="tdEndDate_Zaiko_<% = vIdx %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_left" style="width:80px" nowrap>
				<img src="<% = G_CON_IMG_BTN_SUB_SETTING %>" id="imgSettingEndDate_Zaiko_Set_<% = vIdx %>" name="imgSettingEndDate_Zaiko_Set" class="img_button" alt="設定" title="設定"
				 onclick="asSetEndDate(this, <% = vIdx %>);" style="display:<% = cfIIf(xdateEndDate_Zaiko_Edit = "", "inline", "none") %>"
				 />
				<img src="<% = G_CON_IMG_BTN_CLEAR_MEDIUM %>" id="imgSettingEndDate_Zaiko_Clear_<% = vIdx %>" name="imgSettingEndDate_Zaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% = vIdx %>);" style="display:<% = cfIIf(xdateEndDate_Zaiko_Edit = "", "none", "inline") %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<input type="hidden" id="dateEndDate_Zaiko_<% = vIdx %>" value="<% = xdateEndDate_Zaiko %>" />
				<input type="hidden" id="dateEndDate_Zaiko_Edit_<% = vIdx %>" class="dateEndDate_Zaiko" value="<% = xdateEndDate_Zaiko_Edit %>" />
				<span id="lblEndDate_Zaiko_<% = vIdx %>" class="lblEndDate_Zaiko"><% = xdateEndDate_Zaiko_Edit %></span>
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
	<td class="<% = xFieldClass %> cell_center" nowrap>
		<% = afFormat_Date(aparrRecordTbl(IDX_ENDDATE_SHOKUZAI, vIdx)) %>
	</td>
	<td class="<% = xFieldClass %> cell_center cell_nopadding" nowrap>
		<% = afFormat_Date(aparrRecordTbl(IDX_ENDDATE_TENPO_SHIIRE, vIdx)) %>
	</td>
	<% If apstrWkComType <> CON_SIIRE Then %>
	<td class="<% = xFieldClass %> cell_left" nowrap>
		<% = cfIIf(cfTryCStr(aparrRecordTbl(IDX_SHIIRESAKI, vIdx)) = apstrShiiresakiText, "", cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI, vIdx))) %>
	</td>
	<% End If %>
</tr>
<%
End Sub


Function afFormat_Date(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Date()
'*  機能概要    : 日付をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み日付
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	If vValue = "0000/00/00" Or vValue = "9999/99/99" Then
		afFormat_Date = ""
	Else
		afFormat_Date = cfHtmlEncode(vValue)
	End If
End Function


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
