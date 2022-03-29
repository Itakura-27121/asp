<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim aplngKigyo					'仕入先発注企業
	Dim apintTenpo					'仕入先発注店舗
	Dim apstrHacchuMotoDenpyoNo		'発注元伝票番号
	Dim apintNouhinbiKubun			'納品日指定区分
	Dim apdateNouhinbi				'納品日
	Dim apblnIsHoliday				'納品日が祝日の場合True
	Dim apstrNouhinbiWeek			'納品日曜日（？曜）
	Dim apstrShiiresakiCodeFrom		'仕入先コード(From)
	Dim apstrShiiresakiCodeTo		'仕入先コード(To)
	Dim apstrShiiresakiCode			'仕入先コード(複数)
	Dim apintShiiresakiCodeMethod	'仕入先コード(指定条件)
	Dim apstrShiiresakiName			'仕入先名
	Dim apintDaiBunrui				'大分類
	Dim apintChuBunrui				'中分類
	Dim apintShoBunrui				'小分類
	Dim apintShokuzaiCodeKubun		'食材コード指定区分
	Dim apstrShokuzaiCodeFrom		'食材コード(From)
	Dim apstrShokuzaiCodeTo			'食材コード(To)
	Dim apstrShokuzaiCode			'食材コード(複数)
	Dim apintShokuzaiCodeMethod		'食材コード(指定条件)
	Dim apintKeywordCount			'キーワード数
	Dim apstrKeyword()				'キーワード
	Dim apintOrderbookKubun			'オーダーブック区分
	Dim apblnIncludeDiscon			'取扱終了食材(含む場合True)
	Dim apintUseMonth				'入力実績(ｎか月以内に発注入力を使用)
	Dim apintDisplayCount			'表示件数
	Dim apintDisplayOrder			'表示順
	Dim apdateObKijunbi				'オーダーブック基準日
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrUpdateDate				'更新日付
	Dim apstrNouhinsakiName			'仕入先発注納品先名称
	Dim apstrNouhinsakiName_Layer	'仕入先発注納品先名称(レイヤ用)
	Dim apstrChokkinHacchuShimeDate	'直近発注締発注日
	Dim apstrChokkinHacchuShimeTime	'直近発注締時間
	Dim apstrChokkinHacchuShimeWeek	'直近発注締発注曜日（？曜）
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apintOrderExistsOnly        '発注有りのみの表示か否か
	Dim apstrSourceId				'イベント起動元ID
	Dim apstrObLastUpdateDateText	'オーダーブック最終更新日
	Dim apRequestDataMap

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 食材コード指定順への対応 by 藤本
'*              : Rev 22.3.18   No.318 レスポンス改善対応（s-1144） by 川上
'************************************************************************
	Dim xDate
	Dim xIdx
	
	'--------------------------------------------------
	'【tnf000】変数初期化処理
	'--------------------------------------------------
	xDate = Now
	If Hour(xDate) >= 4 Then
		xDate = DateAdd("d", 1, Now)
	End If
	aplngKigyo					= 0
	apintTenpo					= 0
	apstrHacchuMotoDenpyoNo		= ""
	apintNouhinbiKubun			= P_CON_NOUHINBI_KUBUN_SHITEIBI
	apdateNouhinbi				= cfFormatDateYMD(xDate)
	apstrShiiresakiCodeFrom		= ""
	apstrShiiresakiCodeTo		= ""
	apstrShiiresakiCode			= ""
	apintShiiresakiCodeMethod	= G_CON_SHITEI_METHOD_VALUE
	apstrShiiresakiName			= ""
	apintDaiBunrui				= 0
	apintChuBunrui				= 0
	apintShoBunrui				= 0
	apintShokuzaiCodeKubun		= P_CON_SHOKUZAI_CODE_KUBUN_JISHA
	apstrShokuzaiCodeFrom		= ""
	apstrShokuzaiCodeTo			= ""
	apstrShokuzaiCode			= ""
	apintShokuzaiCodeMethod		= G_CON_SHITEI_METHOD_VALUE
	apintKeywordCount			= 3
	ReDim apstrKeyword(apintKeywordCount - 1)
	For xIdx = 0 To apintKeywordCount - 1
		apstrKeyword(xIdx)		= ""
	Next
	apintOrderbookKubun			= P_CON_ORDERBOOK_KUBUN_INCLUDE
	apblnIncludeDiscon			= False
	apintUseMonth				= 0
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apintDisplayOrder			= P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT
	
	apdateObKijunbi				= cfFormatDateYMD(xDate)
	
	
	'--------------------------------------------------
	'【tnf000】存在チェック
	'--------------------------------------------------
	'仕入先関連付け設定の存在チェック
	Select Case afValidate_Exist_ShiiresakiKanren()
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Exit Sub
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 1
		Exit Sub
	End Select
	
	'営業所間取引設定の存在チェック
	Select Case afValidate_Exist_EigyoshoKanren()
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Exit Sub
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 2
		Exit Sub
	End Select
	
	'仕入先営業所設定の存在チェック
	'(１次仕入先)
	Select Case afValidate_Exist_ShiiresakiEigyoshoKanren()
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Exit Sub
	Case SQL_DATA_NONE
		'(２次仕入先)
		Select Case afValidate_Exist_ShiiresakiEigyoshoKanrenSecond()
		Case SQL_NG
			apintDefault_ErrCd = 9999
			Exit Sub
		Case SQL_DATA_NONE
			apintDefault_ErrCd = 3
			Exit Sub
		End Select
	End Select
	
	
	'--------------------------------------------------
	'【tnf000】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = 9999
		Exit Sub
	End If
	
End Sub


Function afValidate_Exist_ShiiresakiKanren()
'************************************************************************
'*  関数名      : Function afValidate_Exist_ShiiresakiKanren
'*  機能概要    : 仕入先関連付け設定の存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD, numeric(8, 0)
	
	afValidate_Exist_ShiiresakiKanren = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_ShiiresakiKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afValidate_Exist_EigyoshoKanren()
'************************************************************************
'*  関数名      : Function afValidate_Exist_EigyoshoKanren
'*  機能概要    : 営業所間取引設定の存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_仕入先発注_営業所関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD, numeric(3, 0)
	
	afValidate_Exist_EigyoshoKanren = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_EigyoshoKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_Exist_ShiiresakiEigyoshoKanren()
'************************************************************************
'*  関数名      : Function afValidate_Exist_ShiiresakiEigyoshoKanren
'*  機能概要    : 仕入先営業所設定の存在チェック（１次仕入先）
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 8, 0)		'営業所CD, numeric(8, 0)
	
	afValidate_Exist_ShiiresakiEigyoshoKanren = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_ShiiresakiEigyoshoKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_Exist_ShiiresakiEigyoshoKanrenSecond()
'************************************************************************
'*  関数名      : Function afValidate_Exist_ShiiresakiEigyoshoKanrenSecond
'*  機能概要    : 仕入先営業所設定の存在チェック（２次仕入先）
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_仕入先発注_営業所関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注先仕入先CD] = ?"
	xSql = xSql & " AND [発注先営業所CD] = ?"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先営業所設定].[仕入先CD] = [M_仕入先発注_営業所関連].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = [M_仕入先発注_営業所関連].[発注元営業所CD]"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 8, 0)		'営業所CD, numeric(8, 0)
	
	afValidate_Exist_ShiiresakiEigyoshoKanrenSecond = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_ShiiresakiEigyoshoKanrenSecond(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

'******
'*----- Ajax処理時に使う関数群
'******

Sub asGetChokkinHacchuShimeDateTime(ByRef rstrChokkinHacchuShimeDate, ByRef rstrChokkinHacchuShimeTime)
'************************************************************************
'*  関数名      : Sub asGetChokkinHacchuShimeDateTime
'*  機能概要    : 直近発注締の発注日・発注時間の取得処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xNow
	Dim xHour
	Dim xMinute
	xNow = Now
	xHour = Hour(xNow)
	xMinute = Minute(xNow)
	If xHour < 4 Then
		'00:00～03:59
		rstrChokkinHacchuShimeDate = cfFormatDateYMD(DateAdd("d", -1, xNow))
	Else
		'04:00～23:59
		rstrChokkinHacchuShimeDate = cfFormatDateYMD(xNow)
	End If
	If xMinute < 30 Then
		'00～29
		xMinute = 30
	Else
		'30～59
		xHour = xHour + 1
		If xHour = 24 Then
			xHour = 0
		End If
		xMinute = 00
	End If
	rstrChokkinHacchuShimeTime = Right("00" & xHour, 2) & ":" & Right("00" & xMinute, 2)
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "DELETE FROM [WTN_発注代行入力_明細] WHERE [SESSIONID] = ? AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	'SQL文
	xSql = "DELETE FROM [WTN_発注代行入力_締情報] WHERE [SESSIONID] = ? AND [作成日時] = ?"
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	'SQL文
	xSql = "DELETE FROM [WTN_発注代行入力_備考] WHERE [SESSIONID] = ? AND [作成日時] = ?"
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afValidateRequireDenpyoNo()
'************************************************************************
'*  関数名      : Function afValidateRequireDenpyoNo
'*  機能概要    : 発注元伝票番号の入力が必須かどうかをチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時および、発注元伝票番号の入力が必須の場合
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempTbl()
	
	afValidateRequireDenpyoNo = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [発注元伝票番号必須フラグ]"
	xSql = xSql & " FROM [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afValidateRequireDenpyoNo(inputBikou_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		If cfTryCInt(xTemp, 0) = 1 Then
			apintResultCode = P_CON_RESULT_CODE_REQUIRE_DENPYONO
			Set xParameterList = Nothing
			Exit Function
		End If
	End Select
	Set xParameterList = Nothing
	
	afValidateRequireDenpyoNo = True
	
End Function


Function afValidateShimeSumiDenpyoNo()
'************************************************************************
'*  関数名      : Function afValidateShimeSumiDenpyoNo
'*  機能概要    : 入力された番号が既に締済みでないかどうかをチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afValidateShimeSumiDenpyoNo = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元受信伝票番号] = ?"
	xSql = xSql & " AND [納品日] >= ?"
	xSql = xSql & " AND [締フラグ] = 1"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
	Call xParameterList.AddVarchar(apstrChokkinHacchuShimeDate, 10)	'納品日, varchar(10)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afValidateShimeSumiDenpyoNo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		'OK
	Case Else
		'SQL_SUCCESS
		apintResultCode = P_CON_RESULT_CODE_SHIME_SUMI_DENPYONO
		Set xParameterList = Nothing
		Exit Function
	End Select
	Set xParameterList = Nothing
	
	afValidateShimeSumiDenpyoNo = True
	
End Function


Function afInsertMeisaiWork_Code()
'************************************************************************
'*  関数名      : Function afInsertMeisaiWork_Code
'*  機能概要    : 明細ワーク登録（食材コード有り分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 食材コード指定順への対応 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xShokuzaiCodeColumnName
	Dim xArray
	Dim xIdx
	Dim xIdx2
	
	afInsertMeisaiWork_Code = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注代行入力_明細] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[ケース発注単位名称]"
	xSql = xSql & ",[バラ発注単位名称]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先仕入先表示CD]"
	xSql = xSql & ",[発注先仕入先名称]"
	xSql = xSql & ",[発注先仕入先表示CD_OB基準日]"
	xSql = xSql & ",[発注先仕入先名称_OB基準日]"
	xSql = xSql & ",[直倉区分マスタ値]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[発注入力時表示備考]"
	xSql = xSql & ",[取扱終了フラグ]"
	xSql = xSql & ",[オーダーブック出力順]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",TMP.[仕入先CD] AS [発注元仕入先CD]"
	xSql = xSql & ",TMP.[仕入先食材CD] AS [発注元仕入先食材CD]"
	xSql = xSql & ",TMP.[食材名] AS [食材名称]"
	xSql = xSql & ",TMP.[規格]"
	xSql = xSql & ",TMP.[入数]"
	xSql = xSql & ",TMP.[企業食材CD]"
	xSql = xSql & ",ケース単位.[単位名称] AS [ケース発注単位名称]"
	xSql = xSql & ",バラ単位.[単位名称] AS [バラ発注単位名称]"
	xSql = xSql & ",TMP.[発注先仕入先CD]"
	xSql = xSql & ",ISNULL(自社管理取引先.[取引仕入先自社管理CD], TMP.発注先仕入先CD) AS [発注先仕入先表示CD]"
	xSql = xSql & ",ISNULL([M_仕入先].[仕入先名称], '') AS [発注先仕入先名称]"
	xSql = xSql & ",ISNULL(OB基準自社管理取引先.[取引仕入先自社管理CD], TMP.OB基準_発注先仕入先CD) AS [発注先仕入先表示CD_OB基準日]"
	xSql = xSql & ",ISNULL(OB基準仕入先.[仕入先名称], ISNULL([M_仕入先].[仕入先名称], '')) AS [発注先仕入先名称_OB基準日]"
	xSql = xSql & ",TMP.[直倉区分マスタ値]"
	xSql = xSql & ",(CASE WHEN TMP.[直倉区分マスタ値] = 2 THEN 2 ELSE 0 END) AS [直倉区分]"
	xSql = xSql & ",TMP.[発注入力時表示備考]"
	xSql = xSql & ",(CASE WHEN TMP.[取扱終了日] <= TMP.[納品日] THEN 1 ELSE 0 END) AS [取扱終了フラグ]"
	xSql = xSql & ",TMP.[オーダーブック出力順]"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [M_業者食材].*"
	Select Case apintNouhinbiKubun
	Case P_CON_NOUHINBI_KUBUN_SHITEIBI
		xSql = xSql & ",? AS [納品日]"
		Call xParameterList.AddVarchar(apdateNouhinbi, 10)		'納品日, varchar(10)
		xSql = xSql & ",(CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ? THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END) AS 発注先仕入先CD"
		Call xParameterList.AddVarchar(apdateNouhinbi, 10)		'新発注先仕入先開始日, varchar(10)
	Case P_CON_NOUHINBI_KUBUN_CHOKKIN
		xSql = xSql & ",ISNULL(旧仕入先.[納品日], ISNULL(新仕入先.[納品日], '')) AS [納品日]"
		xSql = xSql & ",ISNULL(旧仕入先.[発注先仕入先CD], ISNULL(新仕入先.[発注先仕入先CD], 0)) AS 発注先仕入先CD"
	End Select
	xSql = xSql & ",(CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ? THEN [M_業者食材].[新発注先仕入先CD] ELSE [M_業者食材].[旧発注先仕入先CD] END) AS OB基準_発注先仕入先CD"
	Call xParameterList.AddVarchar(apdateObKijunbi, 10)			'新発注先仕入先開始日, varchar(10)
	xSql = xSql & ",ISNULL(オーダーブック.[選択フラグ], 0) AS オーダーブック選択フラグ"
	xSql = xSql & ",オーダーブック.[企業食材CD]"
	xSql = xSql & ",ISNULL(CONVERT(NUMERIC(5,0), オーダーブック.出力順), 99999) AS [オーダーブック出力順]"
	xSql = xSql & ",CASE WHEN ISNULL(オーダーブック.[個別直倉区分], 0) = 0"
	xSql = xSql & " THEN [M_業者食材].[直倉区分]"
	xSql = xSql & " ELSE オーダーブック.[個別直倉区分]"
	xSql = xSql & " END AS [直倉区分マスタ値]"
	xSql = xSql & " FROM [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_オーダーブック] AS オーダーブック WITH(NOLOCK)"
	xSql = xSql & " ON オーダーブック.[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND オーダーブック.[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND オーダーブック.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'企業CD:Numeric(8, 0)
	Select Case apintNouhinbiKubun
	Case P_CON_NOUHINBI_KUBUN_SHITEIBI
	Case P_CON_NOUHINBI_KUBUN_CHOKKIN
		xSql = xSql & " LEFT JOIN [WTN_発注代行入力_締情報] AS 旧仕入先 WITH(NOLOCK)"
		xSql = xSql & " ON 旧仕入先.[SESSIONID] = ?"
		xSql = xSql & " AND 旧仕入先.[作成日時] = ?"
		xSql = xSql & " AND 旧仕入先.[発注元仕入先CD] = [M_業者食材].[仕入先CD]"
		xSql = xSql & " AND 旧仕入先.[発注先仕入先CD] = [M_業者食材].[旧発注先仕入先CD]"
		xSql = xSql & " AND 旧仕入先.[納品日] IS NOT NULL"
		xSql = xSql & " AND 旧仕入先.[納品日] < [M_業者食材].[新発注先仕入先開始日]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		xSql = xSql & " LEFT JOIN [WTN_発注代行入力_締情報] AS 新仕入先 WITH(NOLOCK)"
		xSql = xSql & " ON 新仕入先.[SESSIONID] = ?"
		xSql = xSql & " AND 新仕入先.[作成日時] = ?"
		xSql = xSql & " AND 新仕入先.[発注元仕入先CD] = [M_業者食材].[仕入先CD]"
		xSql = xSql & " AND 新仕入先.[発注先仕入先CD] = [M_業者食材].[新発注先仕入先CD]"
		xSql = xSql & " AND 新仕入先.[納品日] IS NOT NULL"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		xSql = xSql & " WHERE ISNULL(旧仕入先.[発注先仕入先CD], ISNULL(新仕入先.[発注先仕入先CD], 0)) <> 0"
	End Select
	xSql = xSql & ") AS TMP"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = TMP.発注先仕入先CD"
	xSql = xSql & " LEFT JOIN [M_仕入先] AS OB基準仕入先 WITH(NOLOCK)"
	xSql = xSql & " ON OB基準仕入先.[仕入先CD] = TMP.OB基準_発注先仕入先CD"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理取引先 WITH(NOLOCK)"
	xSql = xSql & " ON 自社管理取引先.[仕入先CD] = TMP.[仕入先CD]"
	xSql = xSql & " AND 自社管理取引先.[取引仕入先CD] = TMP.発注先仕入先CD"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS OB基準自社管理取引先 WITH(NOLOCK)"
	xSql = xSql & " ON OB基準自社管理取引先.[仕入先CD] = TMP.[仕入先CD]"
	xSql = xSql & " AND OB基準自社管理取引先.[取引仕入先CD] = TMP.OB基準_発注先仕入先CD"
	xSql = xSql & " LEFT JOIN [M_単位] AS ケース単位 WITH(NOLOCK)"
	xSql = xSql & " ON ケース単位.[単位CD] = TMP.[ケース発注単位CD]"
	xSql = xSql & " LEFT JOIN [M_単位] AS バラ単位 WITH(NOLOCK)"
	xSql = xSql & " ON バラ単位.[単位CD] = TMP.[バラ発注単位CD]"
	xSql = xSql & " WHERE TMP.[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Select Case apintShiiresakiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], TMP.発注先仕入先CD) = ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], TMP.発注先仕入先CD) LIKE ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], TMP.発注先仕入先CD) >= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
		If apstrShiiresakiCodeTo <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], TMP.発注先仕入先CD) <= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)		'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShiiresakiCode <> "" Then
			xArray = Split(apstrShiiresakiCode, vbLf)
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], TMP.発注先仕入先CD) IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'取引仕入先自社管理CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrShiiresakiName <> "" Then
		xSql = xSql & " AND"
		xSql = xSql & " ([M_仕入先].[仕入先名称] LIKE ?"
		xSql = xSql & " OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ?"
		xSql = xSql & " OR [M_仕入先].[仕入先略称] LIKE ?"
		xSql = xSql & " )"
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先ｶﾅ名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先略称, varchar(30)
	End If
	If apintDaiBunrui > 0 Then
		xSql = xSql & " AND TMP.[大分類CD] = ?"
		Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)			'大分類CD, numeric(4, 0)
	End If
	If apintChuBunrui > 0 Then
		xSql = xSql & " AND TMP.[中分類CD] = ?"
		Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)			'中分類CD, numeric(4, 0)
	End If
	If apintShoBunrui > 0 Then
		xSql = xSql & " AND TMP.[小分類CD] = ?"
		Call xParameterList.AddNumeric(apintShoBunrui, 4, 0)			'小分類CD, numeric(4, 0)
	End If
	Select Case apintShokuzaiCodeKubun
	Case P_CON_SHOKUZAI_CODE_KUBUN_JISHA
		xShokuzaiCodeColumnName = "TMP.[仕入先食材CD]"
	Case P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI
		xShokuzaiCodeColumnName = "TMP.[企業食材CD]"
	End Select
	Select Case apintShokuzaiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " = ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " LIKE ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 21)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " >= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
		If apstrShokuzaiCodeTo <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " <= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 20)		'仕入先食材CD or 企業食材CD, varchar(20)
			xSql = xSql & " AND ISNULL(" & xShokuzaiCodeColumnName & ",'') <> '' "
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShokuzaiCode <> "" Then
			xArray = Split(apstrShokuzaiCode, vbLf)
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'仕入先食材CD or 企業食材CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apintKeywordCount > 0 Then
		xSql = xSql & " AND"
		xSql = xSql & " ("
		For xIdx = 0 To apintKeywordCount - 1
			xArray = Split(apstrKeyword(xIdx), " ")
			If xIdx > 0 Then
				xSql = xSql & " OR"
			End If
			xSql = xSql & " ("
			For xIdx2 = 0 To UBound(xArray)
				If xIdx2 > 0 Then
					xSql = xSql & " AND"
				End If
				xSql = xSql & " (TMP.[食材名] LIKE ? OR TMP.[食材ｶﾅ名] LIKE ? OR TMP.[規格] LIKE ? OR TMP.[検索用キーワード] LIKE ?)"
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'食材名, varchar(50)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'食材ｶﾅ名, varchar(50)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'規格, varchar(20)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'検索用キーワード, varchar(100)
			Next
			xSql = xSql & ")"
		Next
		xSql = xSql & " )"
	End If
	Select Case apintOrderbookKubun
	Case P_CON_ORDERBOOK_KUBUN_EXCLUDE
		xSql = xSql & " AND TMP.オーダーブック選択フラグ = 0"
	Case P_CON_ORDERBOOK_KUBUN_INCLUDE
		xSql = xSql & " AND TMP.オーダーブック選択フラグ = 1"
	End Select
	If Not(apblnIncludeDiscon) Then
		xSql = xSql & " AND TMP.[取扱終了日] >= TMP.[納品日]"
	End If
	If apintUseMonth > 0 Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [N_発注F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = TMP.[仕入先CD]"
		xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
		Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
		xSql = xSql & " AND [N_発注F].[発注元仕入先食材CD] = TMP.[仕入先食材CD]"
		xSql = xSql & " AND [N_発注F].[発注数量] > 0"
		xSql = xSql & " AND ([N_発注F].[締フラグ] = 0 OR [N_発注F].[更新日付] >= CONVERT(VARCHAR, DATEADD(month, -1 * ?, TMP.[納品日]), 111))"
		xSql = xSql & ")"
		Call xParameterList.AddInteger(apintUseMonth)
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMeisaiWork_Code(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertMeisaiWork_Code = True
	
End Function


Function afInsertMeisaiWork_NoCode()
'************************************************************************
'*  関数名      : Function afInsertMeisaiWork_NoCode
'*  機能概要    : 明細ワーク登録（食材コード無し分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 食材コード指定順への対応 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xIdx2
	
	afInsertMeisaiWork_NoCode = False
	
	'自社コードの検索かつコードが入力されている場合は、コード無しデータを見る必要はないため、処理を抜ける
	If apintShokuzaiCodeKubun = P_CON_SHOKUZAI_CODE_KUBUN_JISHA Then
		Select Case apintShokuzaiCodeMethod
		Case G_CON_SHITEI_METHOD_VALUE, G_CON_SHITEI_METHOD_PREFIX_SEARCH
			If apstrShokuzaiCodeFrom <> "" Then
				afInsertMeisaiWork_NoCode = True
				Exit Function
			End If
		Case G_CON_SHITEI_METHOD_RANGE
			If apstrShokuzaiCodeFrom <> "" Or apstrShokuzaiCodeTo <> "" Then
				afInsertMeisaiWork_NoCode = True
				Exit Function
			End If
		Case G_CON_SHITEI_METHOD_MULTIPLE
			If apstrShokuzaiCode <> "" Then
				afInsertMeisaiWork_NoCode = True
				Exit Function
			End If
		End Select
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注代行入力_明細] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[発注数量]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先仕入先表示CD]"
	xSql = xSql & ",[発注先仕入先名称]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[元仕入先発注ID]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[N_発注F].[発注元仕入先CD]"
	xSql = xSql & ",'' AS [発注元仕入先食材CD]"
	xSql = xSql & ",[N_発注F].[食材名称]"
	xSql = xSql & ",[N_発注F].[規格]"
	xSql = xSql & ",[N_発注F].[入数]"
	xSql = xSql & ",[N_発注F].[企業食材CD]"
	xSql = xSql & ",[N_発注F].[発注数量]"
	xSql = xSql & ",[N_発注F].[発注先仕入先CD]"
	xSql = xSql & ",ISNULL(自社管理取引先.[取引仕入先自社管理CD], [N_発注F].[発注先仕入先CD]) AS [発注先仕入先表示CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称] AS [発注先仕入先名称]"
	xSql = xSql & ",1 AS [直倉区分]"
	xSql = xSql & ",[N_発注F].[仕入先発注ID] AS [元仕入先発注ID]"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理取引先 WITH(NOLOCK)"
	xSql = xSql & " ON 自社管理取引先.[仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 自社管理取引先.[取引仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND [N_発注F].[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND [N_発注F].[発注元受信伝票番号] = ?"
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
	xSql = xSql & " AND [N_発注F].[発注元仕入先食材CD] = ''"
	xSql = xSql & " AND [N_発注F].[締フラグ] = 0"
	Select Case apintNouhinbiKubun
	Case P_CON_NOUHINBI_KUBUN_SHITEIBI
		xSql = xSql & " AND [N_発注F].[納品日] = ?"
		Call xParameterList.AddVarchar(apdateNouhinbi, 10)			'納品日, varchar(10)
	Case P_CON_NOUHINBI_KUBUN_CHOKKIN
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_締情報] WITH(NOLOCK)"
		xSql = xSql & " WHERE [WTN_発注代行入力_締情報].[SESSIONID] = ?"
		xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = ?"
		xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
		xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
		xSql = xSql & " AND [WTN_発注代行入力_締情報].[納品日] = [N_発注F].[納品日]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		xSql = xSql & ")"
	End Select
	Select Case apintShiiresakiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [N_発注F].[発注先仕入先CD]) = ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [N_発注F].[発注先仕入先CD]) LIKE ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [N_発注F].[発注先仕入先CD]) >= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
		If apstrShiiresakiCodeTo <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [N_発注F].[発注先仕入先CD]) <= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)		'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShiiresakiCode <> "" Then
			xArray = Split(apstrShiiresakiCode, vbLf)
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [N_発注F].[発注先仕入先CD]) IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'取引仕入先自社管理CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrShiiresakiName <> "" Then
		xSql = xSql & " AND"
		xSql = xSql & " ([M_仕入先].[仕入先名称] LIKE ?"
		xSql = xSql & " OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ?"
		xSql = xSql & " OR [M_仕入先].[仕入先略称] LIKE ?"
		xSql = xSql & " )"
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先ｶﾅ名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先略称, varchar(30)
	End If
	
	'食材コード指定
	Select Case apintShokuzaiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND [N_発注F].[企業食材CD] = ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND [N_発注F].[企業食材CD] LIKE ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 21)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND [N_発注F].[企業食材CD] >= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
		If apstrShokuzaiCodeTo <> "" Then
			xSql = xSql & " AND [N_発注F].[企業食材CD] <= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 20)		'仕入先食材CD or 企業食材CD, varchar(20)
			xSql = xSql & " AND ISNULL([N_発注F].[企業食材CD],'') <> '' "
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShokuzaiCode <> "" Then
			xArray = Split(apstrShokuzaiCode, vbLf)
			xSql = xSql & " AND [N_発注F].[企業食材CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'仕入先食材CD or 企業食材CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	
	If apintKeywordCount > 0 Then
		xSql = xSql & " AND"
		xSql = xSql & " ("
		For xIdx = 0 To apintKeywordCount - 1
			xArray = Split(apstrKeyword(xIdx), " ")
			If xIdx > 0 Then
				xSql = xSql & " OR"
			End If
			xSql = xSql & " ("
			For xIdx2 = 0 To UBound(xArray)
				If xIdx2 > 0 Then
					xSql = xSql & " AND"
				End If
				xSql = xSql & " ([N_発注F].[食材名称] LIKE ? OR [N_発注F].[規格] LIKE ?)"
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'食材名称, varchar(50)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'規格, varchar(20)
			Next
			xSql = xSql & ")"
		Next
		xSql = xSql & " )"
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMeisaiWork_NoCode(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertMeisaiWork_NoCode = True
	
End Function


Function afDeleteMeisaiWork_NoShiiresaki()
'************************************************************************
'*  関数名      : Function afDeleteMeisaiWork_NoShiiresaki
'*  機能概要    : 明細ワーク削除（仕入先ワークなし分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteMeisaiWork_NoShiiresaki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_締情報] AS 締情報"
	xSql = xSql & " WHERE 締情報.[SESSIONID] = ?"
	xSql = xSql & " AND 締情報.[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[SESSIONID] = 締情報.[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = 締情報.[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注元仕入先CD] = 締情報.[発注元仕入先CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = 締情報.[発注先仕入先CD]"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMeisaiWork_NoShiiresaki(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afDeleteMeisaiWork_NoShiiresaki = True
	
End Function


Function afDeleteMeisaiWork_ShiiresakiDisabledHacchu()
'************************************************************************
'*  関数名      : Function afDeleteMeisaiWork_ShiiresakiDisabledHacchu
'*  機能概要    : 明細ワーク削除（締区分が未締のもの以外）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteMeisaiWork_ShiiresakiDisabledHacchu = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_締情報] AS 締情報"
	xSql = xSql & " WHERE 締情報.[SESSIONID] = ?"
	xSql = xSql & " AND 締情報.[作成日時] = ?"
	xSql = xSql & " AND 締情報.[締区分] = " & P_CON_SHIME_KUBUN_FALSE
	xSql = xSql & " AND [WTN_発注代行入力_明細].[SESSIONID] = 締情報.[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = 締情報.[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注元仕入先CD] = 締情報.[発注元仕入先CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = 締情報.[発注先仕入先CD]"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMeisaiWork_ShiiresakiDisabledHacchu(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afDeleteMeisaiWork_ShiiresakiDisabledHacchu = True
	
End Function


Function afInsertShiiresakiWork_Siteibi(ByVal vlngShiiresakiCd)
'************************************************************************
'*  関数名      : Function afInsertShiiresakiWork_Siteibi
'*  機能概要    : 仕入先別ワーク登録(納品日：指定日)
'*  引数        : vlngShiiresakiCd:発注先仕入先コード
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   No.14_024 国分(受発注) 伝票データ変更機能追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertShiiresakiWork_Siteibi = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注代行入力_締情報] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[日曜納品リードタイム]"
	xSql = xSql & ",[月曜納品リードタイム]"
	xSql = xSql & ",[火曜納品リードタイム]"
	xSql = xSql & ",[水曜納品リードタイム]"
	xSql = xSql & ",[木曜納品リードタイム]"
	xSql = xSql & ",[金曜納品リードタイム]"
	xSql = xSql & ",[土曜納品リードタイム]"
	xSql = xSql & ",[日曜発注締時間]"
	xSql = xSql & ",[月曜発注締時間]"
	xSql = xSql & ",[火曜発注締時間]"
	xSql = xSql & ",[水曜発注締時間]"
	xSql = xSql & ",[木曜発注締時間]"
	xSql = xSql & ",[金曜発注締時間]"
	xSql = xSql & ",[土曜発注締時間]"
	xSql = xSql & ",[祝日受注配送フラグ]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[発注締時間]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[締区分]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & ",? AS [発注元営業所CD]"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & ",[M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & ",締設定.[発注先営業所CD]"
	xSql = xSql & ",締設定.[日曜納品リードタイム]"
	xSql = xSql & ",締設定.[月曜納品リードタイム]"
	xSql = xSql & ",締設定.[火曜納品リードタイム]"
	xSql = xSql & ",締設定.[水曜納品リードタイム]"
	xSql = xSql & ",締設定.[木曜納品リードタイム]"
	xSql = xSql & ",締設定.[金曜納品リードタイム]"
	xSql = xSql & ",締設定.[土曜納品リードタイム]"
	xSql = xSql & ",締設定.[日曜発注締時間]"
	xSql = xSql & ",締設定.[月曜発注締時間]"
	xSql = xSql & ",締設定.[火曜発注締時間]"
	xSql = xSql & ",締設定.[水曜発注締時間]"
	xSql = xSql & ",締設定.[木曜発注締時間]"
	xSql = xSql & ",締設定.[金曜発注締時間]"
	xSql = xSql & ",締設定.[土曜発注締時間]"
	xSql = xSql & ",締設定.[祝日受注配送フラグ]"
	xSql = xSql & ",CASE WHEN [N_直近納品日計算結果].[発注日] IS NULL"
	xSql = xSql & " THEN NULL"
	xSql = xSql & " ELSE [N_直近納品日計算結果].[発注日]"
	xSql = xSql & " END AS [発注日]"
	xSql = xSql & ",CASE WHEN [N_直近納品日計算結果].[発注日] IS NULL"
	xSql = xSql & " THEN NULL"
	xSql = xSql & " ELSE 締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間]"
	xSql = xSql & " END AS [発注締時間]"
	xSql = xSql & ",? AS [納品日]"
	Call xParameterList.AddVarchar(apdateNouhinbi, 10)			'納品日, varchar(10)
	xSql = xSql & ",CASE WHEN [N_直近納品日計算結果].[発注日] IS NULL"
	xSql = xSql & " THEN NULL"
	xSql = xSql & " ELSE (CASE WHEN [N_直近納品日計算結果].[納品日] <= ? THEN " & P_CON_SHIME_KUBUN_FALSE & " ELSE " & P_CON_SHIME_KUBUN_TRUE & " END)"
	xSql = xSql & " END AS [締区分]"
	Call xParameterList.AddVarchar(apdateNouhinbi, 10)			'納品日, varchar(10)
	xSql = xSql & " FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 基本発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 基本発注先選択.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 基本発注先選択.[納品先企業CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[納品先店舗CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 店舗別発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 店舗別発注先選択.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 店舗別発注先選択.[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗別発注先選択.[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND 店舗別発注先選択.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_締設定] AS 締設定 WITH(NOLOCK)"
	xSql = xSql & " ON 締設定.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 締設定.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 締設定.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 締設定.[発注先営業所CD] = ISNULL(店舗別発注先選択.[発注先営業所CD], 基本発注先選択.[発注先営業所CD])"
	xSql = xSql & " LEFT JOIN [N_直近納品日計算結果] WITH(NOLOCK)"
	xSql = xSql & " ON [N_直近納品日計算結果].[発注元仕入先CD] = 締設定.[発注元仕入先CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注元営業所CD] = 締設定.[発注元営業所CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注先仕入先CD] = 締設定.[発注先仕入先CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注先営業所CD] = 締設定.[発注先営業所CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注日] = ?"
	Call xParameterList.AddVarchar(apstrChokkinHacchuShimeDate, 10)		'発注日, varchar(10)
	If apstrChokkinHacchuShimeTime > "04:00" Then
		xSql = xSql & " AND (締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] <= '04:00' OR 締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] >= ?)"
	Else
		xSql = xSql & " AND (締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] <= '04:00' AND 締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] >= ?)"
	End If
	Call xParameterList.AddVarchar(apstrChokkinHacchuShimeTime, 5)		'？曜発注締時間, varchar(5)
	xSql = xSql & " WHERE [M_仕入先発注_仕入先関連].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	If vlngShiiresakiCd = 0 Then
	    xSql = xSql & " AND EXISTS "
	    xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細] AS 明細ワーク WITH(NOLOCK)"
	    xSql = xSql & " WHERE 明細ワーク.[SESSIONID] = ?"
	    xSql = xSql & " AND 明細ワーク.[作成日時] = ?"
	    xSql = xSql & " AND 明細ワーク.[発注先仕入先CD] = ISNULL(店舗別発注先選択.[発注先仕入先CD], 基本発注先選択.[発注先仕入先CD])"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	    xSql = xSql & ")"
	    xSql = xSql & " AND NOT EXISTS "
	    xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 店舗発注不可設定 WITH(NOLOCK)"
	    xSql = xSql & " WHERE 店舗発注不可設定.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	    xSql = xSql & " AND 店舗発注不可設定.[発注元営業所CD] = ?"
	    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	    xSql = xSql & " AND 店舗発注不可設定.[納品先企業CD] = ?"
	    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	    xSql = xSql & " AND 店舗発注不可設定.[納品先店舗CD] = ?"
	    Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	    xSql = xSql & " AND 店舗発注不可設定.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	    xSql = xSql & " AND 店舗発注不可設定.[発注不可ﾌﾗｸﾞ] = 1"
	    xSql = xSql & ")"
	Else                                                        '伝票データ変更時
	    xSql = xSql & " AND [M_仕入先発注_仕入先関連].[発注先仕入先CD] = ?"
	    Call xParameterList.AddNumeric(vlngShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)	
	End If
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertShiiresakiWork_Siteibi(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertShiiresakiWork_Siteibi = True
	
End Function

Function afInsertShiiresakiWork_Chokkin()
'************************************************************************
'*  関数名      : Function afInsertShiiresakiWork_Chokkin
'*  機能概要    : 仕入先別ワーク登録(納品日：直近納品可能日)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xShokuzaiCodeColumnName
	Dim xBaseDate
	Dim xArray
	Dim xIdx
	Dim xIdx2
	
	afInsertShiiresakiWork_Chokkin = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注代行入力_締情報] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[日曜納品リードタイム]"
	xSql = xSql & ",[月曜納品リードタイム]"
	xSql = xSql & ",[火曜納品リードタイム]"
	xSql = xSql & ",[水曜納品リードタイム]"
	xSql = xSql & ",[木曜納品リードタイム]"
	xSql = xSql & ",[金曜納品リードタイム]"
	xSql = xSql & ",[土曜納品リードタイム]"
	xSql = xSql & ",[日曜発注締時間]"
	xSql = xSql & ",[月曜発注締時間]"
	xSql = xSql & ",[火曜発注締時間]"
	xSql = xSql & ",[水曜発注締時間]"
	xSql = xSql & ",[木曜発注締時間]"
	xSql = xSql & ",[金曜発注締時間]"
	xSql = xSql & ",[土曜発注締時間]"
	xSql = xSql & ",[祝日受注配送フラグ]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[発注締時間]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[締区分]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & ",? AS [発注元営業所CD]"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & ",[M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & ",締設定.[発注先営業所CD]"
	xSql = xSql & ",締設定.[日曜納品リードタイム]"
	xSql = xSql & ",締設定.[月曜納品リードタイム]"
	xSql = xSql & ",締設定.[火曜納品リードタイム]"
	xSql = xSql & ",締設定.[水曜納品リードタイム]"
	xSql = xSql & ",締設定.[木曜納品リードタイム]"
	xSql = xSql & ",締設定.[金曜納品リードタイム]"
	xSql = xSql & ",締設定.[土曜納品リードタイム]"
	xSql = xSql & ",締設定.[日曜発注締時間]"
	xSql = xSql & ",締設定.[月曜発注締時間]"
	xSql = xSql & ",締設定.[火曜発注締時間]"
	xSql = xSql & ",締設定.[水曜発注締時間]"
	xSql = xSql & ",締設定.[木曜発注締時間]"
	xSql = xSql & ",締設定.[金曜発注締時間]"
	xSql = xSql & ",締設定.[土曜発注締時間]"
	xSql = xSql & ",締設定.[祝日受注配送フラグ]"
	xSql = xSql & ",CASE WHEN [N_直近納品日計算結果].[発注日] IS NULL"
	xSql = xSql & " THEN NULL"
	xSql = xSql & " ELSE [N_直近納品日計算結果].[発注日]"
	xSql = xSql & " END AS [発注日]"
	xSql = xSql & ",CASE WHEN [N_直近納品日計算結果].[発注日] IS NULL"
	xSql = xSql & " THEN NULL"
	xSql = xSql & " ELSE 締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間]"
	xSql = xSql & " END AS [発注締時間]"
	xSql = xSql & ",CASE WHEN [N_直近納品日計算結果].[発注日] IS NULL"
	xSql = xSql & " THEN NULL"
	xSql = xSql & " ELSE [N_直近納品日計算結果].[納品日]"
	xSql = xSql & " END AS [納品日]"
	xSql = xSql & ",CASE WHEN EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 店舗発注不可設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 店舗発注不可設定.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 店舗発注不可設定.[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗発注不可設定.[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND 店舗発注不可設定.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注不可ﾌﾗｸﾞ] = 1"
	xSql = xSql & ")"
	xSql = xSql & " THEN " & P_CON_SHIME_KUBUN_DISABLED & " ELSE "
	xSql = xSql & "(CASE WHEN [N_直近納品日計算結果].[発注日] IS NULL"
	xSql = xSql & " THEN NULL"
	xSql = xSql & " ELSE " & P_CON_SHIME_KUBUN_FALSE
	xSql = xSql & " END) END AS [締区分]"
	xSql = xSql & " FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 基本発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 基本発注先選択.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 基本発注先選択.[納品先企業CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[納品先店舗CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 店舗別発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 店舗別発注先選択.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 店舗別発注先選択.[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗別発注先選択.[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND 店舗別発注先選択.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_締設定] AS 締設定 WITH(NOLOCK)"
	xSql = xSql & " ON 締設定.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 締設定.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 締設定.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 締設定.[発注先営業所CD] = ISNULL(店舗別発注先選択.[発注先営業所CD], 基本発注先選択.[発注先営業所CD])"
	xSql = xSql & " LEFT JOIN [N_直近納品日計算結果] WITH(NOLOCK)"
	xSql = xSql & " ON [N_直近納品日計算結果].[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND [N_直近納品日計算結果].[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注先営業所CD] = ISNULL(店舗別発注先選択.[発注先営業所CD], 基本発注先選択.[発注先営業所CD])"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注日] = ?"
	Call xParameterList.AddVarchar(apstrChokkinHacchuShimeDate, 10)			'発注日, varchar(10)
	If apstrChokkinHacchuShimeTime > "04:00" Then
		xSql = xSql & " AND (締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] <= '04:00' OR 締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] >= ?)"
	Else
		xSql = xSql & " AND (締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] <= '04:00' AND 締設定.[" & apstrChokkinHacchuShimeWeek & "発注締時間] >= ?)"
	End If
	Call xParameterList.AddVarchar(apstrChokkinHacchuShimeTime, 5)			'？曜発注締時間, varchar(5)
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理取引先 WITH(NOLOCK)"
	xSql = xSql & " ON 自社管理取引先.[仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 自社管理取引先.[取引仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " WHERE [M_仕入先発注_仕入先関連].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 店舗発注不可設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 店舗発注不可設定.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 店舗発注不可設定.[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗発注不可設定.[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND 店舗発注不可設定.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注不可ﾌﾗｸﾞ] = 1"
	xSql = xSql & ")"
	Select Case apintShiiresakiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD]) = ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD]) LIKE ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD]) >= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
		End If
		If apstrShiiresakiCodeTo <> "" Then
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD]) <= ?"
			Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)		'取引仕入先自社管理CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShiiresakiCode <> "" Then
			xArray = Split(apstrShiiresakiCode, vbLf)
			xSql = xSql & " AND ISNULL(自社管理取引先.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD]) IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'取引仕入先自社管理CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrShiiresakiName <> "" Then
		xSql = xSql & " AND"
		xSql = xSql & " ([M_仕入先].[仕入先名称] LIKE ?"
		xSql = xSql & " OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ?"
		xSql = xSql & " OR [M_仕入先].[仕入先略称] LIKE ?"
		xSql = xSql & " )"
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先ｶﾅ名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)	'仕入先略称, varchar(30)
	End If
	xSql = xSql & " AND ("
	xSql = xSql & " EXISTS "
	xSql = xSql & "(SELECT * FROM [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_オーダーブック] AS オーダーブック WITH(NOLOCK)"
	xSql = xSql & " ON オーダーブック.[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND オーダーブック.[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND オーダーブック.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'企業CD:Numeric(8, 0)
	xSql = xSql & " WHERE [M_業者食材].[仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[旧発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[新発注先仕入先開始日] >= ?"
	Call xParameterList.AddVarchar(apstrChokkinHacchuShimeDate, 10)			'新発注先仕入先開始日, varchar(10)
	If apintDaiBunrui > 0 Then
		xSql = xSql & " AND [M_業者食材].[大分類CD] = ?"
		Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)			'大分類CD, numeric(4, 0)
	End If
	If apintChuBunrui > 0 Then
		xSql = xSql & " AND [M_業者食材].[中分類CD] = ?"
		Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)			'中分類CD, numeric(4, 0)
	End If
	If apintShoBunrui > 0 Then
		xSql = xSql & " AND [M_業者食材].[小分類CD] = ?"
		Call xParameterList.AddNumeric(apintShoBunrui, 4, 0)			'小分類CD, numeric(4, 0)
	End If
	Select Case apintShokuzaiCodeKubun
	Case P_CON_SHOKUZAI_CODE_KUBUN_JISHA
		xShokuzaiCodeColumnName = "[M_業者食材].[仕入先食材CD]"
	Case P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI
		xShokuzaiCodeColumnName = "オーダーブック.[企業食材CD]"
	End Select
	Select Case apintShokuzaiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " = ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " LIKE ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 21)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " >= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
		If apstrShokuzaiCodeTo <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " <= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 20)		'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShokuzaiCode <> "" Then
			xArray = Split(apstrShokuzaiCode, vbLf)
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'仕入先食材CD or 企業食材CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apintKeywordCount > 0 Then
		xSql = xSql & " AND"
		xSql = xSql & " ("
		For xIdx = 0 To apintKeywordCount - 1
			xArray = Split(apstrKeyword(xIdx), " ")
			If xIdx > 0 Then
				xSql = xSql & " OR"
			End If
			xSql = xSql & " ("
			For xIdx2 = 0 To UBound(xArray)
				If xIdx2 > 0 Then
					xSql = xSql & " AND"
				End If
				xSql = xSql & " ([M_業者食材].[食材名] LIKE ? OR [M_業者食材].[食材ｶﾅ名] LIKE ? OR [M_業者食材].[規格] LIKE ? OR [M_業者食材].[検索用キーワード] LIKE ?)"
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'食材名, varchar(50)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'食材ｶﾅ名, varchar(50)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'規格, varchar(20)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'検索用キーワード, varchar(100)
			Next
			xSql = xSql & ")"
		Next
		xSql = xSql & " )"
	End If
	Select Case apintOrderbookKubun
	Case P_CON_ORDERBOOK_KUBUN_EXCLUDE
		xSql = xSql & " AND オーダーブック.[企業CD] IS NULL"
	Case P_CON_ORDERBOOK_KUBUN_INCLUDE
		xSql = xSql & " AND オーダーブック.[企業CD] IS NOT NULL"
	End Select
	If Not(apblnIncludeDiscon) Then
		xSql = xSql & " AND [M_業者食材].[取扱終了日] >= ?"
		Call xParameterList.AddVarchar(apstrChokkinHacchuShimeDate, 10)			'取扱終了日, varchar(10)
	End If
	If apintUseMonth > 0 Then
		xBaseDate = cfFormatDateYMD(DateAdd("m", -1 * apintUseMonth, apstrChokkinHacchuShimeDate))
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [N_発注F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = [M_業者食材].[仕入先CD]"
		xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
		Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
		xSql = xSql & " AND [N_発注F].[発注元仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
		xSql = xSql & " AND [N_発注F].[発注数量] > 0"
		xSql = xSql & " AND ([N_発注F].[締フラグ] = 0 OR [N_発注F].[更新日付] >= ?)"
		xSql = xSql & ")"
		Call xParameterList.AddVarchar(xBaseDate, 10)
	End If
	xSql = xSql & ")"
	xSql = xSql & " OR EXISTS "
	xSql = xSql & "(SELECT * FROM [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_オーダーブック] AS オーダーブック WITH(NOLOCK)"
	xSql = xSql & " ON オーダーブック.[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND オーダーブック.[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND オーダーブック.[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'企業CD:Numeric(8, 0)
	xSql = xSql & " WHERE [M_業者食材].[仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[新発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[新発注先仕入先開始日] < ?"
	Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("d", P_CON_MAX_DIFF_DAY, apstrChokkinHacchuShimeDate)), 10)			'新発注先仕入先開始日, varchar(10)
	If apintDaiBunrui > 0 Then
		xSql = xSql & " AND [M_業者食材].[大分類CD] = ?"
		Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)			'大分類CD, numeric(4, 0)
	End If
	If apintChuBunrui > 0 Then
		xSql = xSql & " AND [M_業者食材].[中分類CD] = ?"
		Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)			'中分類CD, numeric(4, 0)
	End If
	If apintShoBunrui > 0 Then
		xSql = xSql & " AND [M_業者食材].[小分類CD] = ?"
		Call xParameterList.AddNumeric(apintShoBunrui, 4, 0)			'小分類CD, numeric(4, 0)
	End If
	Select Case apintShokuzaiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " = ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " LIKE ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 21)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " >= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 20)	'仕入先食材CD or 企業食材CD, varchar(20)
		End If
		If apstrShokuzaiCodeTo <> "" Then
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " <= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 20)		'仕入先食材CD or 企業食材CD, varchar(20)
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShokuzaiCode <> "" Then
			xArray = Split(apstrShokuzaiCode, vbLf)
			xSql = xSql & " AND " & xShokuzaiCodeColumnName & " IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'仕入先食材CD or 企業食材CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apintKeywordCount > 0 Then
		xSql = xSql & " AND"
		xSql = xSql & " ("
		For xIdx = 0 To apintKeywordCount - 1
			xArray = Split(apstrKeyword(xIdx), " ")
			If xIdx > 0 Then
				xSql = xSql & " OR"
			End If
			xSql = xSql & " ("
			For xIdx2 = 0 To UBound(xArray)
				If xIdx2 > 0 Then
					xSql = xSql & " AND"
				End If
				xSql = xSql & " ([M_業者食材].[食材名] LIKE ? OR [M_業者食材].[食材ｶﾅ名] LIKE ? OR [M_業者食材].[規格] LIKE ? OR [M_業者食材].[検索用キーワード] LIKE ?)"
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'食材名, varchar(50)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'食材ｶﾅ名, varchar(50)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'規格, varchar(20)
				Call xParameterList.AddVarchar("%" & xArray(xIdx2) & "%", 52)		'検索用キーワード, varchar(100)
			Next
			xSql = xSql & ")"
		Next
		xSql = xSql & " )"
	End If
	Select Case apintOrderbookKubun
	Case P_CON_ORDERBOOK_KUBUN_EXCLUDE
		xSql = xSql & " AND オーダーブック.[企業CD] IS NULL"
	Case P_CON_ORDERBOOK_KUBUN_INCLUDE
		xSql = xSql & " AND オーダーブック.[企業CD] IS NOT NULL"
	End Select
	If Not(apblnIncludeDiscon) Then
		xSql = xSql & " AND [M_業者食材].[取扱終了日] > ?"
		Call xParameterList.AddVarchar(apstrChokkinHacchuShimeDate, 10)			'新発注先仕入先開始日, varchar(10)
	End If
	If apintUseMonth > 0 Then
		xBaseDate = cfFormatDateYMD(DateAdd("m", -1 * apintUseMonth, apstrChokkinHacchuShimeDate))
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [N_発注F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = [M_業者食材].[仕入先CD]"
		xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
		Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
		xSql = xSql & " AND [N_発注F].[発注元仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
		xSql = xSql & " AND [N_発注F].[発注数量] > 0"
		xSql = xSql & " AND ([N_発注F].[締フラグ] = 0 OR [N_発注F].[更新日付] >= ?)"
		xSql = xSql & ")"
		Call xParameterList.AddVarchar(xBaseDate, 10)
	End If
	xSql = xSql & ")"
	xSql = xSql & " OR EXISTS "
	xSql = xSql & "(SELECT * FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND [N_発注F].[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND [N_発注F].[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'企業CD:Numeric(8, 0)
	xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND [N_発注F].[発注元仕入先食材CD] = ''"
	xSql = xSql & " AND [N_発注F].[締フラグ] = 0"
	xSql = xSql & ")"
	xSql = xSql & ")"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertShiiresakiWork_Chokkin(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertShiiresakiWork_Chokkin = True
	
End Function


Function afInsertShiiresakiWork_Specified(ByVal vlngHacchuSakiShiiresaki)
'************************************************************************
'*  関数名      : Function afInsertShiiresakiWork_Specified
'*  機能概要    : 仕入先別ワーク登録(仕入先指定)
'*  引数        : ByVal vlngHacchuSakiShiiresaki：発注先仕入先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertShiiresakiWork_Specified = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注代行入力_締情報] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[日曜納品リードタイム]"
	xSql = xSql & ",[月曜納品リードタイム]"
	xSql = xSql & ",[火曜納品リードタイム]"
	xSql = xSql & ",[水曜納品リードタイム]"
	xSql = xSql & ",[木曜納品リードタイム]"
	xSql = xSql & ",[金曜納品リードタイム]"
	xSql = xSql & ",[土曜納品リードタイム]"
	xSql = xSql & ",[日曜発注締時間]"
	xSql = xSql & ",[月曜発注締時間]"
	xSql = xSql & ",[火曜発注締時間]"
	xSql = xSql & ",[水曜発注締時間]"
	xSql = xSql & ",[木曜発注締時間]"
	xSql = xSql & ",[金曜発注締時間]"
	xSql = xSql & ",[土曜発注締時間]"
	xSql = xSql & ",[祝日受注配送フラグ]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[発注締時間]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[締区分]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & ",? AS [発注元営業所CD]"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & ",[M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & ",締設定.[発注先営業所CD]"
	xSql = xSql & ",締設定.[日曜納品リードタイム]"
	xSql = xSql & ",締設定.[月曜納品リードタイム]"
	xSql = xSql & ",締設定.[火曜納品リードタイム]"
	xSql = xSql & ",締設定.[水曜納品リードタイム]"
	xSql = xSql & ",締設定.[木曜納品リードタイム]"
	xSql = xSql & ",締設定.[金曜納品リードタイム]"
	xSql = xSql & ",締設定.[土曜納品リードタイム]"
	xSql = xSql & ",締設定.[日曜発注締時間]"
	xSql = xSql & ",締設定.[月曜発注締時間]"
	xSql = xSql & ",締設定.[火曜発注締時間]"
	xSql = xSql & ",締設定.[水曜発注締時間]"
	xSql = xSql & ",締設定.[木曜発注締時間]"
	xSql = xSql & ",締設定.[金曜発注締時間]"
	xSql = xSql & ",締設定.[土曜発注締時間]"
	xSql = xSql & ",締設定.[祝日受注配送フラグ]"
	xSql = xSql & ",NULL AS [発注日]"
	xSql = xSql & ",NULL AS [発注締時間]"
	Select Case apintNouhinbiKubun
	Case P_CON_NOUHINBI_KUBUN_SHITEIBI
		xSql = xSql & ",? AS [納品日]"
		Call xParameterList.AddVarchar(apdateNouhinbi, 10)			'納品日, varchar(10)
	Case P_CON_NOUHINBI_KUBUN_CHOKKIN
		xSql = xSql & ",NULL AS [納品日]"
	End Select
	xSql = xSql & ",NULL AS [締区分]"
	xSql = xSql & " FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 基本発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 基本発注先選択.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 基本発注先選択.[納品先企業CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[納品先店舗CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 店舗別発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 店舗別発注先選択.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 店舗別発注先選択.[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗別発注先選択.[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND 店舗別発注先選択.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_締設定] AS 締設定 WITH(NOLOCK)"
	xSql = xSql & " ON 締設定.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 締設定.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 締設定.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 締設定.[発注先営業所CD] = ISNULL(店舗別発注先選択.[発注先営業所CD], 基本発注先選択.[発注先営業所CD])"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理取引先 WITH(NOLOCK)"
	xSql = xSql & " ON 自社管理取引先.[仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 自社管理取引先.[取引仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " WHERE [M_仕入先発注_仕入先関連].[発注元仕入先CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_仕入先関連].[発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vlngHacchuSakiShiiresaki, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 店舗発注不可設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 店舗発注不可設定.[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND 店舗発注不可設定.[納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND 店舗発注不可設定.[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND 店舗発注不可設定.[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注不可ﾌﾗｸﾞ] = 1"
	xSql = xSql & ")"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertShiiresakiWork_Specified(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertShiiresakiWork_Specified = True
	
End Function

Function afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled()
'************************************************************************
'*  関数名      : Function afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled
'*  機能概要    : 締区分を指定日納品不可に更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_締情報] SET"
	xSql = xSql & " [締区分] = " & P_CON_SHIME_KUBUN_DISABLED
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND "
	xSql = xSql & "([" & apstrNouhinbiWeek & "納品リードタイム] IS NULL"
	xSql = xSql & " OR"
	xSql = xSql & " ([祝日受注配送フラグ] = 0 AND EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = ?))"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apdateNouhinbi, 10)				'納品日, varchar(10)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled = True
	
End Function


Function afUpdateShiiresakiWork_ShimeKubun_Shimesumi()
'************************************************************************
'*  関数名      : Function afUpdateShiiresakiWork_ShimeKubun_Shimesumi
'*  機能概要    : 締区分を締済に更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xLeadTime
	Dim xRcdCount
	
	afUpdateShiiresakiWork_ShimeKubun_Shimesumi = False
	
	xLeadTime = DateDiff("d", apstrChokkinHacchuShimeDate, apdateNouhinbi)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_締情報] SET"
	xSql = xSql & " [締区分] = " & P_CON_SHIME_KUBUN_TRUE
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [締区分] IS NULL"
	xSql = xSql & " AND ([" & apstrNouhinbiWeek & "納品リードタイム] > ?"
	xSql = xSql & " OR ([祝日受注配送フラグ] = 0"
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_祝祭日]"
	xSql = xSql & " WHERE [M_祝祭日].[年月日] = ?"
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddInteger(xLeadTime)						'？曜納品リードタイム, numeric(1,0)
	Call xParameterList.AddVarchar(apdateNouhinbi, 10)				'納品日, varchar(10)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShiiresakiWork_ShimeKubun_Shimesumi(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateShiiresakiWork_ShimeKubun_Shimesumi = True
	
End Function


Function afUpdateShiiresakiWork_Hacchubi()
'************************************************************************
'*  関数名      : Function afUpdateShiiresakiWork_Hacchubi
'*  機能概要    : 直近の発注可能日を算出する更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xHacchuDate
	Dim xHacchuWeek
	Dim xIdx
	
	afUpdateShiiresakiWork_Hacchubi = False
	
	Set xParameterList = New ParameterList
	For xIdx = 0 To P_CON_MAX_DIFF_DAY
		xHacchuDate = cfFormatDateYMD(DateAdd("d", xIdx, apstrChokkinHacchuShimeDate))
		xHacchuWeek = Left(WeekDayName(Weekday(xHacchuDate)), 2)
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WTN_発注代行入力_締情報] SET"
		xSql = xSql & " [発注日] = ?"
		xSql = xSql & ",[発注締時間] = [WTN_発注代行入力_締情報].[" & xHacchuWeek & "発注締時間]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [発注日] IS NULL"
		xSql = xSql & " AND [締区分] IS NULL"
		xSql = xSql & " AND ISNULL([" & xHacchuWeek & "発注締時間], '') <> ''"
		xSql = xSql & " AND (NOT EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = ?)"
		xSql = xSql & " OR [祝日受注配送フラグ] = 1"
		xSql = xSql & ")"
		Call xParameterList.AddVarchar(xHacchuDate, 10)					'発注日, varchar(10)
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		Call xParameterList.AddVarchar(xHacchuDate, 10)					'年月日, varchar(10)
		If xIdx = 0 Then
			If apstrChokkinHacchuShimeTime > "04:00" Then
				xSql = xSql & " AND ([" & xHacchuWeek & "発注締時間] <= '04:00' OR [" & xHacchuWeek & "発注締時間] >= ?)"
			Else
				xSql = xSql & " AND ([" & xHacchuWeek & "発注締時間] <= '04:00' AND [" & xHacchuWeek & "発注締時間] >= ?)"
			End If
			Call xParameterList.AddVarchar(apstrChokkinHacchuShimeTime, 5)	'？曜発注締時間, varchar(5)
		End If
		
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShiiresakiWork_Hacchubi(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
		
		'SQL文
		xSql = ""
		xSql = xSql & "SELECT * FROM [WTN_発注代行入力_締情報] WITH(NOLOCK)"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [発注日] IS NULL"
		xSql = xSql & " AND [締区分] IS NULL"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		'存在チェック
		Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdateShiiresakiWork_Hacchubi(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Function
		Case SQL_DATA_NONE
			'対象が無くなったのでループ脱出
			Exit For
		End Select
		xParameterList.Clear()
	Next
	
	Set xParameterList = Nothing
	
	afUpdateShiiresakiWork_Hacchubi = True
	
End Function

Function afUpdateShiiresakiWork_ShimeKubun()
'************************************************************************
'*  関数名      : Function afUpdateShiiresakiWork_ShimeKubun
'*  機能概要    : 直近の納品可能日を算出する更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   No.14_024 国分(受発注) 伝票データ変更機能追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xNouhinDate
	Dim xNouhinWeek
	Dim xShimeKubun
	Dim xIdx
	
	afUpdateShiiresakiWork_ShimeKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_締情報] SET"
	Select Case apintNouhinbiKubun
	Case P_CON_NOUHINBI_KUBUN_SHITEIBI
		xSql = xSql & " [締区分] = CASE WHEN [N_直近納品日計算結果].[納品日] <= ? THEN " & P_CON_SHIME_KUBUN_FALSE & " ELSE " & P_CON_SHIME_KUBUN_TRUE & " END"
    	Call xParameterList.AddVarchar(apdateNouhinbi, 10)			'納品日, varchar(10)
	Case P_CON_NOUHINBI_KUBUN_CHOKKIN
		xSql = xSql & " [納品日] = [N_直近納品日計算結果].[納品日]"
		xSql = xSql & ",[締区分] = " & P_CON_SHIME_KUBUN_FALSE
	End Select
	xSql = xSql & " FROM [N_直近納品日計算結果]"
	xSql = xSql & " WHERE [N_直近納品日計算結果].[発注日] = [WTN_発注代行入力_締情報].[発注日]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注元仕入先CD] = [WTN_発注代行入力_締情報].[発注元仕入先CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注元営業所CD] = [WTN_発注代行入力_締情報].[発注元営業所CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注先仕入先CD] = [WTN_発注代行入力_締情報].[発注先仕入先CD]"
	xSql = xSql & " AND [N_直近納品日計算結果].[発注先営業所CD] = [WTN_発注代行入力_締情報].[発注先営業所CD]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[締区分] = " & P_CON_SHIME_KUBUN_FALSE
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShiiresakiWork_ShimeKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	For xIdx = 0 To P_CON_MAX_DIFF_DAY
		'SQL文
		xSql = ""
		xSql = xSql & "SELECT * FROM [WTN_発注代行入力_締情報] WITH(NOLOCK)"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [発注日] IS NOT NULL"
		If apintNouhinbiKubun = P_CON_NOUHINBI_KUBUN_CHOKKIN Then
			xSql = xSql & " AND [納品日] IS NULL"
		End If
		xSql = xSql & " AND [締区分] IS NULL"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		'存在チェック
		Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdateShiiresakiWork_ShimeKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Function
		Case SQL_DATA_NONE
			'対象が無くなったのでループ脱出
			Exit For
		End Select
		xParameterList.Clear()
		
		xNouhinDate = cfFormatDateYMD(DateAdd("d", xIdx, apstrChokkinHacchuShimeDate))
		xNouhinWeek = Left(WeekDayName(Weekday(xNouhinDate)), 2)
		Select Case apintNouhinbiKubun
		Case P_CON_NOUHINBI_KUBUN_SHITEIBI
			xShimeKubun = cfIIf(xNouhinDate <= apdateNouhinbi, P_CON_SHIME_KUBUN_FALSE, P_CON_SHIME_KUBUN_TRUE)
		Case P_CON_NOUHINBI_KUBUN_CHOKKIN
			xShimeKubun = P_CON_SHIME_KUBUN_FALSE
		End Select
		
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WTN_発注代行入力_締情報] SET"
		xSql = xSql & " [締区分] = ?"
		Call xParameterList.AddNumeric(xShimeKubun, 1, 0)				'締区分, numeric(1,0)
		If apintNouhinbiKubun = P_CON_NOUHINBI_KUBUN_CHOKKIN Then
			xSql = xSql & ",[納品日] = ?"
			Call xParameterList.AddVarchar(xNouhinDate, 10)					'納品日, varchar(10)
		End If
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		xSql = xSql & " AND [発注日] IS NOT NULL"
		If apintNouhinbiKubun = P_CON_NOUHINBI_KUBUN_CHOKKIN Then
			xSql = xSql & " AND [納品日] IS NULL"
		End If
		xSql = xSql & " AND [締区分] IS NULL"
		xSql = xSql & " AND [" & xNouhinWeek & "納品リードタイム] IS NOT NULL"
		xSql = xSql & " AND [" & xNouhinWeek & "納品リードタイム] <= DATEDIFF(day, [発注日], ?)"
		xSql = xSql & " AND (NOT EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = ?)"
		xSql = xSql & " OR [祝日受注配送フラグ] = 1"
		xSql = xSql & ")"
		Call xParameterList.AddVarchar(xNouhinDate, 10)					'納品日, varchar(10)
		Call xParameterList.AddVarchar(xNouhinDate, 10)					'年月日, varchar(10)
		
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShiiresakiWork_ShimeKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	
	If apintNouhinbiKubun = P_CON_NOUHINBI_KUBUN_SHITEIBI Then
		'SQL文
		xParameterList.Clear()
		xSql = ""
		xSql = xSql & "UPDATE [WTN_発注代行入力_締情報] SET"
		xSql = xSql & " [締区分] = " & P_CON_SHIME_KUBUN_DISABLED
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [発注日] IS NOT NULL"
		xSql = xSql & " AND [納品日] IS NULL"
		xSql = xSql & " AND [締区分] IS NULL"
		Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateShiiresakiWork_ShimeKubun(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	Set xParameterList = Nothing
	
	afUpdateShiiresakiWork_ShimeKubun = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & ""
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function


Function afDeleteMeisaiWork(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afDeleteMeisaiWork
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngMotoShiiresaki
	Dim xstrShokuzaiCode
	Dim xstrShokuzaiName
	Dim xlngSakiShiiresaki
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteMeisaiWork = False
	
	xlngMotoShiiresaki		= apRequestDataMap.GetLng("lngMotoShiiresaki_" & vIdx, 0)
	xstrShokuzaiCode		= apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xstrShokuzaiName		= apRequestDataMap.GetStr("strShokuzaiName_" & vIdx)
	xlngSakiShiiresaki		= apRequestDataMap.GetLng("lngSakiShiiresaki_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文(発注IDありなら削除フラグ立てる)
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_明細] SET"
	xSql = xSql & " [変更フラグ] = 1"
	xSql = xSql & ",[削除フラグ] = 1"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngMotoShiiresaki, 8, 0)	'発注元仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [発注元仕入先食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCode, 20)		'発注元仕入先食材CD, varchar(20)
	xSql = xSql & " AND [食材名称] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiName, 50)		'食材名称, varchar(50)
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngSakiShiiresaki, 8, 0)	'発注先仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [元仕入先発注ID] IS NOT NULL"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMeisaiWork(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'SQL文(発注IDありなら削除)
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元仕入先食材CD] = ?"
	xSql = xSql & " AND [食材名称] = ?"
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	xSql = xSql & " AND [元仕入先発注ID] IS NULL"
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMeisaiWork(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteMeisaiWork = True
	
End Function



Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_vbs.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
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
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngMotoShiiresaki
	Dim xstrShokuzaiCode
	Dim xstrShokuzaiName
	Dim xlngSakiShiiresaki
	Dim xstrHacchuAmount
	Dim xintTaniKubun
	Dim xintChokuKuraKubun
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False
	
	xlngMotoShiiresaki		= apRequestDataMap.GetLng("lngMotoShiiresaki_" & vIdx, 0)
	xstrShokuzaiCode		= apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xstrShokuzaiName		= apRequestDataMap.GetStr("strShokuzaiName_" & vIdx)
	xlngSakiShiiresaki		= apRequestDataMap.GetLng("lngSakiShiiresaki_" & vIdx, 0)
	xstrHacchuAmount		= apRequestDataMap.GetStr("curHacchuAmount_" & vIdx)
	xintTaniKubun			= apRequestDataMap.GetInt("intTaniKubun_" & vIdx, P_CON_TANI_KUBUN_CASE)
	xintChokuKuraKubun		= apRequestDataMap.GetInt("intChokuKuraKubun_" & vIdx, P_CON_CHOKU_KURA_KUBUN_MASTER)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_明細] SET"
	If xstrHacchuAmount = "" Then
		xSql = xSql & " [発注数量] = NULL"
	Else
		xSql = xSql & " [発注数量] = ?"
		Call xParameterList.AddNumeric(xstrHacchuAmount, 10, 3)		'発注数量, numeric(10, 3)
	End If
	xSql = xSql & ",[発注単位区分] = ?"
	Call xParameterList.AddNumeric(xintTaniKubun, 1, 0)			'発注単位区分, numeric(1, 0)
	xSql = xSql & ",[直倉区分] = ?"
	Call xParameterList.AddNumeric(xintChokuKuraKubun, 1, 0)	'直倉区分, numeric(1, 0)
	If xstrHacchuAmount = "" Then
		xSql = xSql & ",[変更フラグ] = CASE WHEN [発注数量] IS NULL AND [発注単位区分] = ? AND [直倉区分] = ? THEN [変更フラグ] ELSE 1 END"
	Else
		xSql = xSql & ",[変更フラグ] = CASE WHEN [発注数量] = ? AND [発注単位区分] = ? AND [直倉区分] = ? THEN [変更フラグ] ELSE 1 END"
		Call xParameterList.AddNumeric(xstrHacchuAmount, 10, 3)		'発注数量, numeric(10, 3)
	End If
	Call xParameterList.AddNumeric(xintTaniKubun, 1, 0)			'発注単位区分, numeric(1, 0)
	Call xParameterList.AddNumeric(xintChokuKuraKubun, 1, 0)	'直倉区分, numeric(1, 0)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngMotoShiiresaki, 8, 0)	'発注元仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [発注元仕入先食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCode, 20)		'発注元仕入先食材CD, varchar(20)
	xSql = xSql & " AND [食材名称] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiName, 50)		'食材名称, varchar(50)
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngSakiShiiresaki, 8, 0)	'発注先仕入先CD, numeric(8, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afValidate_Exist_UpdateTarget()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateTarget
'*  機能概要    : 更新対象有無チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT * FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [変更フラグ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	
	afValidate_Exist_UpdateTarget = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateTarget(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	If afValidate_Exist_UpdateTarget = SQL_DATA_NONE Then
		xSql = "SELECT * FROM [WTN_発注代行入力_備考]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		afValidate_Exist_UpdateTarget = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateTarget(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	End If
	Set xParameterList = Nothing
	
End Function

Function afSelectUpdateShiiresakiList(ByRef rlngShiiresakiCnt, ByRef rarrShiiresakiTbl)
'************************************************************************
'*  関数名      : Function afSelectUpdateShiiresakiList
'*  機能概要    : 更新対象仕入先リストデータを取得
'*  引数        : ByRef rlngShiiresakiCnt : 更新対象仕入先件数
'*              : ByRef rarrShiiresakiTbl : 更新対象仕入先配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afSelectUpdateShiiresakiList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [WTN_発注代行入力_締情報].[発注先仕入先CD]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[発注日]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[発注締時間]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[納品日]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[締区分]"
	xSql = xSql & ",明細.[発注先仕入先名称]"
	xSql = xSql & ",明細.[発注先仕入先表示CD]"
	xSql = xSql & " FROM [WTN_発注代行入力_締情報]"
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & " [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & ",[WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先名称]"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先表示CD]"
	xSql = xSql & " FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & ") AS 明細"
	xSql = xSql & " ON 明細.[SESSIONID] = [WTN_発注代行入力_締情報].[SESSIONID]"
	xSql = xSql & " AND 明細.[作成日時] = [WTN_発注代行入力_締情報].[作成日時]"
	xSql = xSql & " AND 明細.[発注先仕入先CD] = [WTN_発注代行入力_締情報].[発注先仕入先CD]"
	xSql = xSql & " WHERE [WTN_発注代行入力_締情報].[締区分] = 1"
	xSql = xSql & " AND (EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[変更フラグ] = 1"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[SESSIONID] = [WTN_発注代行入力_締情報].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = [WTN_発注代行入力_締情報].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = [WTN_発注代行入力_締情報].[発注先仕入先CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & ") OR EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_備考]"
	xSql = xSql & " WHERE [WTN_発注代行入力_備考].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[SESSIONID] = [WTN_発注代行入力_締情報].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[作成日時] = [WTN_発注代行入力_締情報].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[発注先仕入先CD] = [WTN_発注代行入力_締情報].[発注先仕入先CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [WTN_発注代行入力_締情報].[発注日]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[発注締時間]"
	xSql = xSql & ",明細.[発注先仕入先名称]"
	xSql = xSql & ",明細.[発注先仕入先表示CD]"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rlngShiiresakiCnt, rarrShiiresakiTbl, "afSelectUpdateShiiresakiList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rarrShiiresakiTbl
		rlngShiiresakiCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afSelectUpdateShiiresakiList = True
	
End Function


Function afLockTable_HacchuData(ByVal vlngHacchusakiShiiresakiCd, ByRef rstrLastUpdateDate)
'************************************************************************
'*  関数名      : Function afLockTable_HacchuData
'*  機能概要    : 発注データ - 行ロック・排他ロック
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD(IN)
'*              : ByRef rstrLastUpdateDate         : 最終更新日時(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xIdx
    Dim objBASP
    Dim xResultCode
	
	afLockTable_HacchuData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT MAX([更新日付]) AS 最終更新日時 FROM [N_発注F] WITH(ROWLOCK, XLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " INNER JOIN [WTN_発注代行入力_締情報]"
	xSql = xSql & " ON [WTN_発注代行入力_締情報].[SESSIONID] = [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = [WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND ([WTN_発注代行入力_明細].[発注元仕入先食材CD] = [N_発注F].[発注元仕入先食材CD] OR [WTN_発注代行入力_明細].[食材名称] = [N_発注F].[食材名称])"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] < [N_発注F].[更新日付]"
	xSql = xSql & " AND ([N_発注F].[納品日] = '' OR [N_発注F].[納品日] = [WTN_発注代行入力_締情報].[納品日])"
	xSql = xSql & ")"
	xSql = xSql & " AND [N_発注F].[納品先企業CD] = ?"
	xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ?"
	xSql = xSql & " AND [N_発注F].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [N_発注F].[発注元受信伝票番号] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)					'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)					'納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)			'発注元受信伝票番号, varchar(18)
	
    For xIdx = 0 To P_CON_MAX_RETRY_COUNT
		If xIdx > 0 Then
			'数秒待機してリトライ
			Set objBASP = Server.CreateObject("BASP21")
			objBASP.Sleep P_CON_RETRY_SLEEP_TIME
			Set objBASP = Nothing
			Call csOutputLogTxt(0, "afLockTable_HacchuData(meisai_vbs.asp):リトライ開始[" & xIdx & "]回目", "Error", apstrLogName)
		End If
	    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrLastUpdateDate, "afLockTable_HacchuData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
		    rstrLastUpdateDate = cfTryCStr(rstrLastUpdateDate)
	        afLockTable_HacchuData = True
            Exit For
        
        Case SQL_DATA_NONE
            apintResultCode = G_CON_RESULT_CODE_NG
            Exit For

	    Case Else
		   If cfSystemRetryPossible(xResultCode) Then
                'リトライ数オーバーの場合 ⇒ 処理エラー終了
				If xIdx >= P_CON_MAX_RETRY_COUNT Then
					Call csOutputLogTxt(0, "afLockTable_HacchuData(meisai_vbs.asp):リトライ可能数オーバー", "Error", apstrLogName)
					apintResultCode = G_CON_RESULT_CODE_NG
					Exit For
				End If
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit For
            End If 
	    End Select 
	Next 

    Set xParameterList = Nothing
	
End Function

Function afLockTable_HacchuBikou(ByVal vlngHacchusakiShiiresakiCd, ByRef rstrLastUpdateDate)
'************************************************************************
'*  関数名      : Function afLockTable_HacchuBikou
'*  機能概要    : 発注備考データ - 行ロック・排他ロック
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD(IN)
'*              : ByRef rstrLastUpdateDate         : 最終更新日時(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xIdx
    Dim objBASP
    Dim xResultCode
	
	afLockTable_HacchuBikou = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT MAX([更新日付]) AS 最終更新日時 FROM [N_発注備考F] WITH(ROWLOCK, XLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [WTN_発注代行入力_締情報] WITH(NOLOCK)"
	xSql = xSql & " ON [WTN_発注代行入力_締情報].[SESSIONID] = [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = [WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注元仕入先CD] = [N_発注備考F].[発注元仕入先CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = [N_発注備考F].[発注先仕入先CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] < [N_発注備考F].[更新日付]"
	xSql = xSql & " AND ([N_発注備考F].[納品日] = '' OR [N_発注備考F].[納品日] = [WTN_発注代行入力_締情報].[納品日])"
	xSql = xSql & ")"
	xSql = xSql & " AND [N_発注備考F].[納品先企業CD] = ?"
	xSql = xSql & " AND [N_発注備考F].[納品先店舗CD] = ?"
	xSql = xSql & " AND [N_発注備考F].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [N_発注備考F].[発注元受信伝票番号] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)					'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)					'納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)			'発注元受信伝票番号, varchar(18)
	
    For xIdx = 0 To P_CON_MAX_RETRY_COUNT
		If xIdx > 0 Then
			'数秒待機してリトライ
			Set objBASP = Server.CreateObject("BASP21")
			objBASP.Sleep P_CON_RETRY_SLEEP_TIME
			Set objBASP = Nothing
			Call csOutputLogTxt(0, "afLockTable_HacchuBikou(meisai_vbs.asp):リトライ開始[" & xIdx & "]回目", "Error", apstrLogName)
		End If
	    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rstrLastUpdateDate, "afLockTable_HacchuBikou(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
		    rstrLastUpdateDate = cfTryCStr(rstrLastUpdateDate)
	        afLockTable_HacchuBikou = True
            Exit For
        
        Case SQL_DATA_NONE
            apintResultCode = G_CON_RESULT_CODE_NG
            Exit For

	    Case Else
		   If cfSystemRetryPossible(xResultCode) Then
                'リトライ数オーバーの場合 ⇒ 処理エラー終了
				If xIdx >= P_CON_MAX_RETRY_COUNT Then
					Call csOutputLogTxt(0, "afLockTable_HacchuBikou(meisai_vbs.asp):リトライ可能数オーバー", "Error", apstrLogName)
					apintResultCode = G_CON_RESULT_CODE_NG
					Exit For
				End If
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit For
            End If 
	    End Select 
	Next 

    Set xParameterList = Nothing
	
End Function


Function afValidate_Exist_UpdateOtherUser_Bikou(ByVal vlngHacchusakiShiiresakiCd)
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser_Bikou
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT * FROM [N_発注備考F] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [WTN_発注代行入力_締情報] WITH(NOLOCK)"
	xSql = xSql & " ON [WTN_発注代行入力_締情報].[SESSIONID] = [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = [WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注元仕入先CD] = [N_発注備考F].[発注元仕入先CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = [N_発注備考F].[発注先仕入先CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] < [N_発注備考F].[更新日付]"
	xSql = xSql & " AND ([N_発注備考F].[納品日] = '' OR [N_発注備考F].[納品日] = [WTN_発注代行入力_締情報].[納品日])"
	xSql = xSql & ")"
	xSql = xSql & " AND [N_発注備考F].[納品先企業CD] = ?"
	xSql = xSql & " AND [N_発注備考F].[納品先店舗CD] = ?"
	xSql = xSql & " AND [N_発注備考F].[発注元受信伝票番号] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)			'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)			'納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)	'発注元受信伝票番号, varchar(18)
	
	afValidate_Exist_UpdateOtherUser_Bikou = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser_Bikou(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afUpdateTable_InsertHacchuData(ByVal vlngHacchusakiShiiresakiCd)
'************************************************************************
'*  関数名      : Function afUpdateTable_InsertHacchuData
'*  機能概要    : 発注データ - INSERT
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_InsertHacchuData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_発注F] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[発注数量]"
	xSql = xSql & ",[発注単位区分]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[発注元受信伝票番号]"
	'xSql = xSql & ",[締フラグ]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [WTN_発注代行入力_締情報].[発注元仕入先CD]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[発注元営業所CD]"
	xSql = xSql & ",? AS [納品先企業CD]"
	xSql = xSql & ",? AS [納品先店舗CD]"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)			'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)			'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[納品日]"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[食材名称] ELSE NULL END AS 食材名称"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[規格] ELSE NULL END AS 規格"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[入数] ELSE NULL END AS 入数"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[企業食材CD] ELSE NULL END AS 企業食材CD"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注数量]"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注単位区分]"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[直倉区分] = 0 THEN [WTN_発注代行入力_明細].[直倉区分マスタ値] ELSE [WTN_発注代行入力_明細].[直倉区分] END AS [直倉区分]"
	xSql = xSql & ",? AS [発注元受信伝票番号]"
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)	'発注元受信伝票番号, varchar(18)
	'xSql = xSql & ",0 AS [締フラグ]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrUpdateDate, 19)					'更新日付, varchar(19)
	xSql = xSql & " FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " INNER JOIN [WTN_発注代行入力_締情報]"
	xSql = xSql & " ON [WTN_発注代行入力_締情報].[SESSIONID] = [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = [WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[変更フラグ] = 1"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注数量] IS NOT NULL"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[元仕入先発注ID] IS NULL"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_InsertHacchuData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateTable_InsertHacchuData = True
	
End Function

Function afUpdateTable_UpdateHacchuData(ByVal vlngHacchusakiShiiresakiCd)
'************************************************************************
'*  関数名      : Function afUpdateTable_UpdateHacchuData
'*  機能概要    : 発注データ - UPDATE
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_UpdateHacchuData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [N_発注F] SET"
	xSql = xSql & " [発注先仕入先CD] = TMP.[発注先仕入先CD]"
	xSql = xSql & ",[食材名称] = TMP.[食材名称]"
	xSql = xSql & ",[規格] = TMP.[規格]"
	xSql = xSql & ",[入数] = TMP.[入数]"
	xSql = xSql & ",[企業食材CD] = TMP.[企業食材CD]"
	xSql = xSql & ",[発注数量] = TMP.[発注数量]"
	xSql = xSql & ",[発注単位区分] = TMP.[発注単位区分]"
	xSql = xSql & ",[直倉区分] = TMP.[直倉区分]"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrUpdateDate, 19)					'更新日付, varchar(19)
	xSql = xSql & " FROM ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " [WTN_発注代行入力_明細].[元仕入先発注ID]"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[食材名称] ELSE NULL END AS 食材名称"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[規格] ELSE NULL END AS 規格"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[入数] ELSE NULL END AS 入数"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN [WTN_発注代行入力_明細].[企業食材CD] ELSE NULL END AS 企業食材CD"
	xSql = xSql & ",ISNULL([WTN_発注代行入力_明細].[発注数量], 0) AS 発注数量"
	xSql = xSql & ",[WTN_発注代行入力_明細].[発注単位区分]"
	xSql = xSql & ",CASE WHEN [WTN_発注代行入力_明細].[直倉区分] = 0 THEN [WTN_発注代行入力_明細].[直倉区分マスタ値] ELSE [WTN_発注代行入力_明細].[直倉区分] END AS [直倉区分]"
	xSql = xSql & " FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[変更フラグ] = 1"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[元仕入先発注ID] IS NOT NULL"
	Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE [N_発注F].[仕入先発注ID] = TMP.[元仕入先発注ID]"
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_UpdateHacchuData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateTable_UpdateHacchuData = True
	
End Function

Function afUpdateTable_DeleteHacchuData(ByVal vlngHacchusakiShiiresakiCd)
'************************************************************************
'*  関数名      : Function afUpdateTable_DeleteHacchuData
'*  機能概要    : 発注データ - DELETE ※食材コード無しのみ
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_DeleteHacchuData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [N_発注F] "
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[元仕入先発注ID] = [N_発注F].[仕入先発注ID]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[削除フラグ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	xSql = xSql & ")"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_DeleteHacchuData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateTable_DeleteHacchuData = True
	
End Function

Function afUpdateTable_InsertHacchuBikou(ByVal vlngHacchusakiShiiresakiCd)
'************************************************************************
'*  関数名      : Function afUpdateTable_InsertHacchuBikou
'*  機能概要    : 発注備考データ - INSERT
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_InsertHacchuBikou = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_発注備考F] "
	xSql = xSql & "([発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[中帳合仕入先CD]"
	xSql = xSql & ",[中帳合営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	'xSql = xSql & ",[備考1]" 'TNF000では扱わなくなった
	'xSql = xSql & ",[備考2]" 'TNF000では扱わなくなった
	xSql = xSql & ",[備考3]"
	xSql = xSql & ",[納品備考]"
	'xSql = xSql & ",[締フラグ]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [WTN_発注代行入力_備考].[発注元仕入先CD]"
	xSql = xSql & ",[WTN_発注代行入力_備考].[発注元営業所CD]"
	xSql = xSql & ",[WTN_発注代行入力_備考].[中帳合仕入先CD]"
	xSql = xSql & ",[WTN_発注代行入力_備考].[中帳合営業所CD]"
	xSql = xSql & ",[WTN_発注代行入力_備考].[納品先企業CD]"
	xSql = xSql & ",[WTN_発注代行入力_備考].[納品先店舗CD]"
	xSql = xSql & ",[WTN_発注代行入力_備考].[発注先仕入先CD]"
	xSql = xSql & ",[WTN_発注代行入力_備考].[発注元受信伝票番号]"
	xSql = xSql & ",[WTN_発注代行入力_締情報].[納品日]"
	'xSql = xSql & ",ISNULL([WTN_発注代行入力_備考].[備考1],'') AS 備考1" 'TNF000では扱わなくなった
	'xSql = xSql & ",ISNULL([WTN_発注代行入力_備考].[備考2],'') AS 備考2" 'TNF000では扱わなくなった
	xSql = xSql & ",ISNULL([WTN_発注代行入力_備考].[備考3],'') AS 備考3"
	xSql = xSql & ",ISNULL([WTN_発注代行入力_備考].[納品備考],'') AS 納品備考"
	'xSql = xSql & ",0 AS [締フラグ]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrUpdateDate, 19)					'更新日付, varchar(19)
	xSql = xSql & " FROM [WTN_発注代行入力_備考]"
	xSql = xSql & " INNER JOIN [WTN_発注代行入力_締情報]"
	xSql = xSql & " ON [WTN_発注代行入力_締情報].[SESSIONID] = [WTN_発注代行入力_備考].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = [WTN_発注代行入力_備考].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [WTN_発注代行入力_備考].[発注先仕入先CD]"
	xSql = xSql & " WHERE [WTN_発注代行入力_備考].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[仕入先発注備考ID] IS NULL"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_InsertHacchuBikou(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateTable_InsertHacchuBikou = True
	
End Function

Function afUpdateTable_UpdateHacchuBikou(ByVal vlngHacchusakiShiiresakiCd)
'************************************************************************
'*  関数名      : Function afUpdateTable_UpdateHacchuBikou
'*  機能概要    : 発注備考データ - UPDATE
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateTable_UpdateHacchuBikou = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [N_発注備考F] SET"
	xSql = xSql & " [備考3] = TMP.[備考3]"
	xSql = xSql & ",[納品備考] = TMP.[納品備考]"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrUpdateDate, 19)					'更新日付, varchar(19)
	xSql = xSql & " FROM ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " [WTN_発注代行入力_備考].[仕入先発注備考ID]"
	xSql = xSql & ",ISNULL([WTN_発注代行入力_備考].[備考3],'') AS 備考3"
	xSql = xSql & ",ISNULL([WTN_発注代行入力_備考].[納品備考],'') AS 納品備考"
	xSql = xSql & " FROM [WTN_発注代行入力_備考]"
	xSql = xSql & " WHERE [WTN_発注代行入力_備考].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_備考].[仕入先発注備考ID] IS NOT NULL"
	Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE [N_発注備考F].[仕入先発注備考ID] = TMP.[仕入先発注備考ID]"
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateTable_UpdateHacchuBikou(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateTable_UpdateHacchuBikou = True
	
End Function


Function afExistShiiresakiKuradashi(ByVal vlngHacchusakiShiiresakiCd)
'************************************************************************
'*  関数名      : Function afExistShiiresakiKuradashi
'*  機能概要    : 倉出発注の存在チェック
'*  引数        : ByVal vlngHacchusakiShiiresakiCd : 発注先仕入先CD
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xIdx
    Dim objBASP
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT * FROM [N_発注F]"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	xSql = xSql & " AND [ﾕｰｻﾞID] = ?"
	xSql = xSql & " AND [更新日付] = ?"
	xSql = xSql & " AND [直倉区分] = 2"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'発注元仕入先CD, numeric(8, 0)
	Call xParameterList.AddNumeric(vlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(apstrUpdateDate, 19)					'更新日付, varchar(19)

    For xIdx = 0 To P_CON_MAX_RETRY_COUNT
		If xIdx > 0 Then
			'数秒待機してリトライ
			Set objBASP = Server.CreateObject("BASP21")
			objBASP.Sleep P_CON_RETRY_SLEEP_TIME
			Set objBASP = Nothing
			Call csOutputLogTxt(0, "afExistShiiresakiKuradashi(meisai_vbs.asp):リトライ開始[" & xIdx & "]回目", "Error", apstrLogName)
		End If
	    afExistShiiresakiKuradashi = cfIsExistData_CPT(xSql, xParameterList, "afExistShiiresakiKuradashi(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        
        Select Case afExistShiiresakiKuradashi
        Case SQL_SUCCESS
            Exit For
        
        Case SQL_DATA_NONE
            Exit For

	    Case Else
		   If cfSystemRetryPossible(afExistShiiresakiKuradashi) Then
                'リトライ数オーバーの場合 ⇒ 処理エラー終了
				If xIdx >= P_CON_MAX_RETRY_COUNT Then
					Call csOutputLogTxt(0, "afExistShiiresakiKuradashi(meisai_vbs.asp):リトライ可能数オーバー", "Error", apstrLogName)
					afExistShiiresakiKuradashi = SQL_NG
                    Exit For
				End If
            Else
                afExistShiiresakiKuradashi = SQL_NG
                Exit For
            End If 
	    End Select 
	Next 

    Set xParameterList = Nothing
	
End Function




Function afInsertCaluclateResult()
'************************************************************************
'*  関数名      : Function afInsertCaluclateResult
'*  機能概要    : 発注日・納品日の計算結果を再利用可能なよう保存する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 仕様漏れ修正(エラー時処理) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertCaluclateResult = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [N_直近納品日計算結果] "
	xSql = xSql & "([発注日]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " 締情報.[発注日]"
	xSql = xSql & ",締情報.[発注元仕入先CD]"
	xSql = xSql & ",締情報.[発注元営業所CD]"
	xSql = xSql & ",締情報.[発注先仕入先CD]"
	xSql = xSql & ",締情報.[発注先営業所CD]"
	xSql = xSql & ",締情報.[納品日]"
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'ﾕｰｻﾞID, varchar(8)
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)					'更新日付, varchar(19)
	xSql = xSql & " FROM [WTN_発注代行入力_締情報] AS 締情報"
	xSql = xSql & " WHERE 締情報.[SESSIONID] = ?"
	xSql = xSql & " AND 締情報.[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND ISNULL(締情報.[発注日], '') > ''"
	xSql = xSql & " AND ISNULL(締情報.[発注締時間], '') > ''"
	xSql = xSql & " AND ISNULL(締情報.[納品日], '') > ''"
	xSql = xSql & " AND 締情報.[締区分] = " & P_CON_SHIME_KUBUN_FALSE
	xSql = xSql & " AND NOT EXISTS"
	xSql = xSql & "(SELECT * FROM [N_直近納品日計算結果] AS TMP"
	xSql = xSql & " WHERE TMP.[発注日] = 締情報.[発注日]"
	xSql = xSql & " AND TMP.[発注元仕入先CD] = 締情報.[発注元仕入先CD]"
	xSql = xSql & " AND TMP.[発注元営業所CD] = 締情報.[発注元営業所CD]"
	xSql = xSql & " AND TMP.[発注先仕入先CD] = 締情報.[発注先仕入先CD]"
	xSql = xSql & " AND TMP.[発注先営業所CD] = 締情報.[発注先営業所CD]"
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS"
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_締設定] AS TMP"
	xSql = xSql & " WHERE TMP.[発注元仕入先CD] = 締情報.[発注元仕入先CD]"
	xSql = xSql & " AND TMP.[発注元営業所CD] = 締情報.[発注元営業所CD]"
	xSql = xSql & " AND TMP.[発注先仕入先CD] = 締情報.[発注先仕入先CD]"
	xSql = xSql & " AND TMP.[発注先営業所CD] = 締情報.[発注先営業所CD]"
	xSql = xSql & " AND TMP.[更新日付] >= 締情報.[作成日時]"
	xSql = xSql & ")"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertCaluclateResult(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		'エラーの場合、結果変数(apintResultCode)にはNGを入れない
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertCaluclateResult = True
	
End Function


Function afGetIllegalDataList()
'************************************************************************
'*  関数名      : Function afGetIllegalDataList
'*  機能概要    : 発注元受信伝票番号のイレギュラーデータ存在をチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetIllegalDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [発注元受信伝票番号]"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = ?"
	xSql = xSql & " AND [N_発注F].[納品先企業CD] = ?"
	xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ?"
	xSql = xSql & " AND [N_発注F].[発注元受信伝票番号] <> ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [WTN_発注代行入力_明細] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [WTN_発注代行入力_締情報] WITH(NOLOCK)"
	xSql = xSql & " ON [WTN_発注代行入力_締情報].[SESSIONID] = [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = [WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [WTN_発注代行入力_明細].[発注先仕入先CD]"
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[変更フラグ] = 1"
	xSql = xSql & " AND [WTN_発注代行入力_締情報].[納品日] = [N_発注F].[納品日]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注元仕入先食材CD] = [N_発注F].[発注元仕入先食材CD]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[食材名称] = [N_発注F].[食材名称]"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[発注数量] <> 0"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintIllegalDataCnt, aparrIllegalDataTbl, "afGetIllegalDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintIllegalDataCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetIllegalDataList = True
	
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 食材コード指定順への対応 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_明細] SET"
	xSql = xSql & " [行番号] = 0"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_明細] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	
	xSql = xSql & " FROM "
	xSql = xSql & " (SELECT"
	xSql = xSql & "  [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " ,[WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " ,[WTN_発注代行入力_明細].[発注元仕入先CD]"
	xSql = xSql & " ,[WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	xSql = xSql & " ,[WTN_発注代行入力_明細].[食材名称]"
	
	xSql = xSql & " ,ROW_NUMBER() OVER "
	xSql = xSql & " (ORDER BY "
	
	If apintDisplayOrder = P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI AND apstrShokuzaiCode <> "" Then
		'「食材コード指定順」でなおかつ食材コードが複数指定されている場合
		xArray = Split(apstrShokuzaiCode, vbLf)
		Select Case apintShokuzaiCodeKubun
		Case P_CON_SHOKUZAI_CODE_KUBUN_JISHA
			xSql = xSql & " CASE [WTN_発注代行入力_明細].発注元仕入先食材CD "
		Case P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI
			xSql = xSql & " CASE [WTN_発注代行入力_明細].企業食材CD "
		End Select
		For xIdx = 0 To UBound(xArray)
			xSql = xSql & "       WHEN ? "
			xSql = xSql & "       THEN ? "
			Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'仕入先食材CD or 企業食材CD, varchar(20)
			Call xParameterList.AddNumeric(xIdx+1, 8 , 0)				'インデックス, numeric(8,0)
		Next
		xSql = xSql & " ELSE 99999999 END "
		xSql = xSql & " , "
	End If
	
	Select Case apintDisplayOrder
	Case P_CON_DISPLAY_ORDER_SHOKUZAI_CODE , P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI	'食材コード
		xSql = xSql & " [WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	Case P_CON_DISPLAY_ORDER_SHIIRESAKI		'仕入先
		xSql = xSql & " [WTN_発注代行入力_明細].[発注先仕入先名称]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先表示CD]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先表示CD_OB基準日]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先CD]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	Case P_CON_DISPLAY_ORDER_SHOKUZAI_NAME	'食材名
		xSql = xSql & " CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN 0 ELSE 1 END"
		xSql = xSql & ",[M_業者食材].[食材ｶﾅ名]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[食材名称]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	Case P_CON_DISPLAY_ORDER_KIGYO_SHOKUZAI_CODE	'企業食材コード
	    xSql = xSql & " CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN 0 ELSE 1 END"
		xSql = xSql & ",CASE WHEN [M_仕入先発注_オーダーブック].[企業食材CD] = '' THEN 1 ELSE 0 END"
		xSql = xSql & ",[M_仕入先発注_オーダーブック].[企業食材CD]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[食材名称]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注元仕入先食材CD]"		
	Case P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT	'オーダーブック出力順
		xSql = xSql & " CASE WHEN [WTN_発注代行入力_明細].[発注元仕入先食材CD] = '' THEN 0 ELSE 1 END"
		xSql = xSql & ",[WTN_発注代行入力_明細].[オーダーブック出力順]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先名称_OB基準日]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注先仕入先表示CD_OB基準日]"
		xSql = xSql & ",[WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	End Select
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WTN_発注代行入力_明細]"
	xSql = xSql & " LEFT JOIN [M_業者食材]"
	xSql = xSql & " ON [M_業者食材].[仕入先CD] = [WTN_発注代行入力_明細].[発注元仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	If apintDisplayOrder = P_CON_DISPLAY_ORDER_KIGYO_SHOKUZAI_CODE Then
	    xSql = xSql & " LEFT JOIN [M_仕入先発注_オーダーブック]"
	    xSql = xSql & " ON [M_仕入先発注_オーダーブック].[仕入先CD] = [WTN_発注代行入力_明細].[発注元仕入先CD]"
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
	    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
    End If
	xSql = xSql & " WHERE [WTN_発注代行入力_明細].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注代行入力_明細].[削除フラグ] = 0"
	If apintOrderExistsOnly = 1 Then
	    xSql = xSql & " AND (IsNull([WTN_発注代行入力_明細].[発注数量], 0) <> 0"
	    xSql = xSql & " OR IsNull([WTN_発注代行入力_明細].[発注済数量], 0) <> 0 )"
	End If
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)

	xSql = xSql & ") AS TMP "
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " AND TMP.[発注元仕入先CD] = [WTN_発注代行入力_明細].[発注元仕入先CD]"
	xSql = xSql & " AND TMP.[発注元仕入先食材CD] = [WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	xSql = xSql & " AND TMP.[食材名称] = [WTN_発注代行入力_明細].[食材名称]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function


Function afGetNouhinsakiName()
'************************************************************************
'*  関数名      : Function afGetNouhinsakiName
'*  機能概要    : 納品先名称取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   No.14_024 国分(受発注) 納品先店舗が空白時の処理追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetNouhinsakiName = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	If apintTenpo <> 0 Then     '納品先店舗選択時	
	    xSql = xSql & " CASE WHEN ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業自社管理CD],'') = ''"
	    xSql = xSql & " THEN"
	    xSql = xSql & " CASE WHEN ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD],'') = ''"
	    xSql = xSql & " THEN CAST([M_企業].[企業CD] AS VARCHAR) + '　' + [M_企業].[企業名称] + "
	    xSql = xSql & " '　店舗　： ' + CAST([M_店舗].[店舗CD] AS VARCHAR) + '　' + [M_店舗].[店舗名称]"
	    xSql = xSql & " ELSE CAST([M_企業].[企業CD] AS VARCHAR) + '　' + [M_企業].[企業名称] + "
	    xSql = xSql & " '　店舗　： ' + CAST([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD] AS VARCHAR) + '　' + [M_店舗].[店舗名称]"
	    xSql = xSql & " END"
	    xSql = xSql & " ELSE CASE WHEN ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD],'') = ''"
	    xSql = xSql & " THEN CAST([M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業自社管理CD] AS VARCHAR) + '　' + [M_企業].[企業名称] + "
	    xSql = xSql & " '　店舗　： ' + CAST([M_店舗].[店舗CD] AS VARCHAR) + '　' + [M_店舗].[店舗名称]"
	    xSql = xSql & " ELSE CAST([M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業自社管理CD] AS VARCHAR) + '　' + [M_企業].[企業名称] + "
	    xSql = xSql & " '　店舗　： ' + CAST([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗自社管理CD] AS VARCHAR) + '　' + [M_店舗].[店舗名称]"
	    xSql = xSql & " END"	    
	    xSql = xSql & " END AS 納品先名称"
	    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
	    xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_企業].[企業CD] = [M_店舗].[企業CD]"
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[仕入先CD] = ?"
	    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[企業CD] = [M_店舗].[企業CD]"
	    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗CD] = [M_店舗].[店舗CD]"
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_企業] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[仕入先CD] = ?"
	    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業CD] = [M_店舗].[企業CD]"
	    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
	    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'店舗CD:Numeric(4, 0)	    
	Else                        '納品先店舗空白時
	    xSql = xSql & " CAST([M_企業].[企業CD] AS VARCHAR) + '　' + [M_企業].[企業名称] AS 納品先名称"
		xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'企業CD:Numeric(8, 0)
	End If
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetNouhinsakiName(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apstrNouhinsakiName = ""
	Case Else
		'SQL_SUCCESS
		apstrNouhinsakiName = cfTryCStr(xTemp)
	End Select
	Set xParameterList = Nothing
	
	afGetNouhinsakiName = True
	
End Function

Function afUpdateWorkDataList()
'************************************************************************
'*  関数名      : Function afUpdateWorkDataList
'*  機能概要    : 実績データをワークテーブルに更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xIdx
    Dim objBASP
    Dim xResultCode
	
	afUpdateWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	

	'SQL文(実績データ取得)
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注代行入力_明細] SET"
	xSql = xSql & " [発注数量] = TMP.発注数量"
	xSql = xSql & ",[発注済数量] = TMP.発注済数量"
	xSql = xSql & ",[発注単位区分] = ISNULL(TMP.発注単位区分, [WTN_発注代行入力_明細].[発注単位区分])"
	xSql = xSql & ",[直倉区分] = (CASE WHEN [WTN_発注代行入力_明細].[直倉区分マスタ値] = 1 AND TMP.直倉区分 = 1 THEN 0 ELSE ISNULL(TMP.直倉区分, [WTN_発注代行入力_明細].[直倉区分]) END)"
	xSql = xSql & ",[実績取得フラグ] = 1"
	xSql = xSql & ",[元仕入先発注ID] = TMP.元仕入先発注ID"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " 明細.[SESSIONID]"
	xSql = xSql & ",明細.[作成日時]"
	xSql = xSql & ",明細.[発注元仕入先CD]"
	xSql = xSql & ",明細.[発注元仕入先食材CD]"
	xSql = xSql & ",明細.[食材名称]"
	xSql = xSql & ",明細.[発注先仕入先CD]"
	xSql = xSql & ",未締実績.発注数量"
	xSql = xSql & ",締済実績.発注済数量"
	xSql = xSql & ",ISNULL(締済実績.発注単位区分, 未締実績.発注単位区分) AS 発注単位区分"
	xSql = xSql & ",未締実績.直倉区分"
	xSql = xSql & ",未締実績.元仕入先発注ID"
	xSql = xSql & " FROM [WTN_発注代行入力_明細] AS 明細 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [WTN_発注代行入力_締情報] AS 締情報 WITH(NOLOCK)"
	xSql = xSql & " ON 締情報.[SESSIONID] = 明細.[SESSIONID]"
	xSql = xSql & " AND 締情報.[作成日時] = 明細.[作成日時]"
	xSql = xSql & " AND 締情報.[発注先仕入先CD] = 明細.[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",MAX([発注単位区分]) AS 発注単位区分"
	xSql = xSql & ",MAX([直倉区分]) AS 直倉区分"
	xSql = xSql & ",MAX([仕入先発注ID]) AS 元仕入先発注ID"
	xSql = xSql & ",SUM([発注数量]) AS 発注数量"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [納品先企業CD] = ?"
	xSql = xSql & " AND [納品先店舗CD] = ?"
	xSql = xSql & " AND [発注元営業所CD] = ?"
	xSql = xSql & " AND [発注元受信伝票番号] = ?"
	xSql = xSql & " AND [締フラグ] = 0"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[納品日]"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
	xSql = xSql & ") AS 未締実績"
	xSql = xSql & " ON 未締実績.[発注元仕入先CD] = 明細.[発注元仕入先CD]"
	xSql = xSql & " AND 未締実績.[発注元仕入先食材CD] = 明細.[発注元仕入先食材CD]"
	xSql = xSql & " AND (未締実績.[食材名称] = 明細.[食材名称] OR 明細.[発注元仕入先食材CD] <> '')"
	xSql = xSql & " AND 未締実績.[納品日] = 締情報.[納品日]"
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",MAX([発注単位区分]) AS 発注単位区分"
	xSql = xSql & ",SUM([発注数量]) AS 発注済数量"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [納品先企業CD] = ?"
	xSql = xSql & " AND [納品先店舗CD] = ?"
	xSql = xSql & " AND [発注元営業所CD] = ?"
	xSql = xSql & " AND [発注元受信伝票番号] = ?"
	xSql = xSql & " AND [発注数量] <> 0"
	xSql = xSql & " AND [締フラグ] = 1"
	xSql = xSql & " GROUP BY [発注元仕入先CD]"
	xSql = xSql & ",[発注元仕入先食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[納品日]"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)		'発注元受信伝票番号, varchar(18)
	xSql = xSql & ") AS 締済実績"
	xSql = xSql & " ON 締済実績.[発注元仕入先CD] = 明細.[発注元仕入先CD]"
	xSql = xSql & " AND 締済実績.[発注元仕入先食材CD] = 明細.[発注元仕入先食材CD]"
	xSql = xSql & " AND (締済実績.[食材名称] = 明細.[食材名称] OR 明細.[発注元仕入先食材CD] <> '')"
	xSql = xSql & " AND 締済実績.[納品日] = 締情報.[納品日]"
	xSql = xSql & " WHERE 明細.[SESSIONID] = ?"
	xSql = xSql & " AND 明細.[作成日時] = ?"

	xSql = xSql & " AND 明細.[実績取得フラグ] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	If apstrSourceId <> "" And apintOrderExistsOnly = 0 Then
		xSql = xSql & " AND 明細.[行番号] BETWEEN ? AND ?"
		Call xParameterList.AddNumeric(xlngRecordFrom, 8, 0)	'行番号, numeric(8, 0)
		Call xParameterList.AddNumeric(xlngRecordTo, 8, 0)		'行番号, numeric(8, 0)
	End If
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTN_発注代行入力_明細].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTN_発注代行入力_明細].[作成日時]"
	xSql = xSql & " AND TMP.[発注元仕入先CD] = [WTN_発注代行入力_明細].[発注元仕入先CD]"
	xSql = xSql & " AND TMP.[発注元仕入先食材CD] = [WTN_発注代行入力_明細].[発注元仕入先食材CD]"
	xSql = xSql & " AND TMP.[食材名称] = [WTN_発注代行入力_明細].[食材名称]"
	xSql = xSql & " AND TMP.[発注先仕入先CD] = [WTN_発注代行入力_明細].[発注先仕入先CD]"
	
	'UPDATE実行
    For xIdx = 0 To P_CON_MAX_RETRY_COUNT
		If xIdx > 0 Then
			'数秒待機してリトライ
			Set objBASP = Server.CreateObject("BASP21")
			objBASP.Sleep P_CON_RETRY_SLEEP_TIME
			Set objBASP = Nothing
			Call csOutputLogTxt(0, "afGetWorkDataList(meisai_vbs.asp):リトライ開始[" & xIdx & "]回目", "Error", apstrLogName)
		End If
	    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
	        afUpdateWorkDataList = True
            Exit For
        
        Case SQL_DATA_NONE
            apintResultCode = G_CON_RESULT_CODE_NG
            Exit For

	    Case Else
		   If cfSystemRetryPossible(xResultCode) Then
                'リトライ数オーバーの場合 ⇒ 処理エラー終了
				If xIdx >= P_CON_MAX_RETRY_COUNT Then
					Call csOutputLogTxt(0, "afGetWorkDataList(meisai_vbs.asp):リトライ可能数オーバー", "Error", apstrLogName)
					apintResultCode = G_CON_RESULT_CODE_NG
					Exit For
				End If
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit For
            End If 
	    End Select 
	Next 

	xParameterList.Clear()
	
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 発注有データのみの表示機能追加 by 末永
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	afGetWorkDataList = False
	Set xParameterList = New ParameterList
	
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTN_発注代行入力_明細] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()	

	Call afGetNouhinsakiName()
	
	If apintNouhinbiKubun = P_CON_NOUHINBI_KUBUN_SHITEIBI Then
		'SQL文(納品日祝祭日判定)
		xSql = "SELECT * FROM [M_祝祭日] WITH(NOLOCK)"
		xSql = xSql & " WHERE [年月日] = ?"
		Call xParameterList.AddVarchar(apdateNouhinbi, 10)	'年月日, varchar(10)
		
		Select Case cfIsExistData_Param(xSql, xParameterList, "afGetWorkDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apblnIsHoliday = True
		End Select
		xParameterList.Clear()
	End If
	
	'SQL文(オーダーブック最終更新日取得処理)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " MAX([更新日付]) AS 更新日付"
	xSql = xSql & " FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'企業CD:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, apstrObLastUpdateDateText, "afGetWorkDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		If apstrObLastUpdateDateText <> "" Then
			apstrObLastUpdateDateText = cfFormatDateTime_NenGatsuHi_HH_MM(apstrObLastUpdateDateText)
		End If
	End Select
	xParameterList.Clear()
	
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 明細.[発注元仕入先CD]"					'0
	xSql = xSql & ",明細.[発注元仕入先食材CD]"				'1
	xSql = xSql & ",明細.[食材名称]"						'2
	xSql = xSql & ",明細.[規格]"							'3
	xSql = xSql & ",明細.[入数]"							'4
	xSql = xSql & ",明細.[企業食材CD]"						'5
	xSql = xSql & ",明細.[発注数量]"						'6
	xSql = xSql & ",明細.[発注済数量]"						'7
	xSql = xSql & ",明細.[ケース発注単位名称]"				'8
	xSql = xSql & ",明細.[バラ発注単位名称]"				'9
	xSql = xSql & ",明細.[発注単位区分]"					'10
	xSql = xSql & ",明細.[発注先仕入先CD]"					'11
	xSql = xSql & ",明細.[発注先仕入先表示CD]"				'12
	xSql = xSql & ",明細.[発注先仕入先名称]"				'13
	xSql = xSql & ",明細.[発注先仕入先表示CD_OB基準日]"		'14
	xSql = xSql & ",明細.[直倉区分マスタ値]"				'15
	xSql = xSql & ",明細.[直倉区分]"						'16
	xSql = xSql & ",明細.[発注入力時表示備考]"				'17
	xSql = xSql & ",明細.[取扱終了フラグ]"					'18
	xSql = xSql & ",明細.[オーダーブック出力順]"			'19
	xSql = xSql & ",明細.[実績取得フラグ]"					'20
	xSql = xSql & ",明細.[元仕入先発注ID]"					'21
	xSql = xSql & ",明細.[行番号]"							'22
	xSql = xSql & ",明細.[変更フラグ]"						'23
	xSql = xSql & ",締情報.[祝日受注配送フラグ]"			'24
	xSql = xSql & ",締情報.[発注日]"						'25
	xSql = xSql & ",締情報.[発注締時間]"					'26
	xSql = xSql & ",締情報.[納品日]"						'27
	xSql = xSql & ",ISNULL(締情報.[締区分], 3)"				'28
	xSql = xSql & " FROM [WTN_発注代行入力_明細] AS 明細 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [WTN_発注代行入力_締情報] AS 締情報 WITH(NOLOCK)"
	xSql = xSql & " ON 締情報.[SESSIONID] = 明細.[SESSIONID]"
	xSql = xSql & " AND 締情報.[作成日時] = 明細.[作成日時]"
	xSql = xSql & " AND 締情報.[発注先仕入先CD] = 明細.[発注先仕入先CD]"
	xSql = xSql & " WHERE 明細.[SESSIONID] = ?"
	xSql = xSql & " AND 明細.[作成日時] = ?"
	xSql = xSql & " AND 明細.[行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY 明細.[行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 8, 0)	'行番号, numeric(8, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 8, 0)		'行番号, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function

Function afCreateWorkData_HacchuKakutei()
'************************************************************************
'*  関数名      : Function afCreateWorkData_HacchuKakutei
'*  機能概要    : 発注確定用のワークテーブル作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   No.14_024 国分(受発注) 納品先店舗が空白時の処理追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xHacchuDate
	Dim xHacchuWeek
	Dim xIdx
	
	afCreateWorkData_HacchuKakutei = False
	
	Set xParameterList = New ParameterList
	'SQL文(事前削除)
	xSql = "DELETE FROM [WTN_発注手動確定] WHERE [SESSIONID] = ? AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateWorkData_HacchuKakutei(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	'SQL文(ワークテーブル登録)
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_発注手動確定] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[発注日]"
	xSql = xSql & ",[締時間]"
	xSql = xSql & ",[残時間]"
	xSql = xSql & ",[確定対象フラグ]"
	xSql = xSql & ",[発注書送信方法区分]"
	xSql = xSql & ",[発注行数_ｺｰﾄﾞ有]"
	xSql = xSql & ",[発注行数_ｺｰﾄﾞ無]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[N_発注F].[発注元仕入先CD]"
	xSql = xSql & ",[N_発注F].[発注元営業所CD]"
	xSql = xSql & ",[N_発注F].[発注先仕入先CD]"
	xSql = xSql & ",ISNULL(店舗別発注先選択.[発注先営業所CD], 基本発注先選択.[発注先営業所CD]) AS [発注先営業所CD]"
	xSql = xSql & ",[N_発注F].[納品先企業CD]"
	xSql = xSql & ",[N_発注F].[納品先店舗CD]"
	xSql = xSql & ",[N_発注F].[発注元受信伝票番号]"
	xSql = xSql & ",[N_発注F].[納品日]"
	xSql = xSql & ",'9999/99/99' AS [発注日]"
	xSql = xSql & ",'99:99' AS [締時間]"
	xSql = xSql & ",9999 AS [残時間]"
	xSql = xSql & ",1 AS [確定対象フラグ]"
	xSql = xSql & ",発注書送信方法.[送信方法区分] AS [発注書送信方法区分]"
	xSql = xSql & ",コード有り発注集計.発注行数 AS [発注行数_ｺｰﾄﾞ有]"
	xSql = xSql & ",コード無し発注集計.発注行数 AS [発注行数_ｺｰﾄﾞ無]"
	xSql = xSql & ",0 AS [行番号]"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 基本発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 基本発注先選択.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 基本発注先選択.[納品先企業CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[納品先店舗CD] = 0"
	xSql = xSql & " AND 基本発注先選択.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 基本発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注先選択] AS 店舗別発注先選択 WITH(NOLOCK)"
	xSql = xSql & " ON 店舗別発注先選択.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 店舗別発注先選択.[納品先企業CD] = [N_発注F].[納品先企業CD]"
	xSql = xSql & " AND 店舗別発注先選択.[納品先店舗CD] = [N_発注F].[納品先店舗CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗別発注先選択.[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注書送信方法] AS 発注書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON 発注書送信方法.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 発注書送信方法.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 発注書送信方法.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 発注書送信方法.[発注先営業所CD] = ISNULL(店舗別発注先選択.[発注先営業所CD], 基本発注先選択.[発注先営業所CD])"
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",ISNULL(COUNT(*),0) AS 発注行数"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE ISNULL([発注元仕入先食材CD],'') > ''"
	xSql = xSql & " AND [締フラグ] = 0"
	xSql = xSql & " AND [直倉区分] = 1"
	xSql = xSql & " AND [発注数量] <> 0"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ") AS コード有り発注集計"
	xSql = xSql & " ON コード有り発注集計.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND コード有り発注集計.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND コード有り発注集計.[納品先企業CD] = [N_発注F].[納品先企業CD]"
	xSql = xSql & " AND コード有り発注集計.[納品先店舗CD] = [N_発注F].[納品先店舗CD]"
	xSql = xSql & " AND コード有り発注集計.[発注元受信伝票番号] = [N_発注F].[発注元受信伝票番号]"
	xSql = xSql & " AND コード有り発注集計.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND コード有り発注集計.[納品日] = [N_発注F].[納品日]"
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",ISNULL(COUNT(*),0) AS 発注行数"
	xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE ISNULL([発注元仕入先食材CD],'') = ''"
	xSql = xSql & " AND [締フラグ] = 0"
	xSql = xSql & " AND [直倉区分] = 1"
	xSql = xSql & " AND [発注数量] <> 0"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [発注元仕入先CD]"
	xSql = xSql & ",[発注元営業所CD]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先店舗CD]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ") AS コード無し発注集計"
	xSql = xSql & " ON コード無し発注集計.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND コード無し発注集計.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND コード無し発注集計.[納品先企業CD] = [N_発注F].[納品先企業CD]"
	xSql = xSql & " AND コード無し発注集計.[納品先店舗CD] = [N_発注F].[納品先店舗CD]"
	xSql = xSql & " AND コード無し発注集計.[発注元受信伝票番号] = [N_発注F].[発注元受信伝票番号]"
	xSql = xSql & " AND コード無し発注集計.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND コード無し発注集計.[納品日] = [N_発注F].[納品日]"
	xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = ?"
	xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
	xSql = xSql & " AND [N_発注F].[納品先企業CD] = ?"
	If apintTenpo <> 0 Then
	    xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ?"
	End If
	xSql = xSql & " AND [N_発注F].[締フラグ] = 0"
	xSql = xSql & " AND [N_発注F].[直倉区分] = 1"
	xSql = xSql & " AND [N_発注F].[発注数量] <> 0"
	xSql = xSql & " AND ISNULL(店舗別発注先選択.[発注先営業所CD], 基本発注先選択.[発注先営業所CD]) IS NOT NULL"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 店舗発注不可設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 店舗発注不可設定.[発注元仕入先CD] = [N_発注F].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注元営業所CD] = [N_発注F].[発注元営業所CD]"
	xSql = xSql & " AND 店舗発注不可設定.[納品先企業CD] = [N_発注F].[納品先企業CD]"
	xSql = xSql & " AND 店舗発注不可設定.[納品先店舗CD] = [N_発注F].[納品先店舗CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注不可ﾌﾗｸﾞ] = 1"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	If apintTenpo <> 0 Then
    	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	End If
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateWorkData_HacchuKakutei(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	For xIdx = 0 To 1
		xHacchuDate = cfFormatDateYMD(DateAdd("d", xIdx, apstrChokkinHacchuShimeDate))
		xHacchuWeek = Left(WeekDayName(Weekday(xHacchuDate)), 2)
		'SQL文(仕入先毎に直近発注日、発注締時間を計算・取得する)
		xSql = ""
		xSql = xSql & "UPDATE [WTN_発注手動確定] SET"
		xSql = xSql & " [発注日] = ?"
		xSql = xSql & ",[締時間] = [M_仕入先発注_締設定].[" & xHacchuWeek & "発注締時間]"
		xSql = xSql & ",[残時間] = DATEDIFF(minute, GETDATE(), ? + ' ' + [M_仕入先発注_締設定].[" & xHacchuWeek & "発注締時間])"
		Call xParameterList.AddVarchar(xHacchuDate, 10)			'発注日, varchar(10)
		Call xParameterList.AddVarchar(xHacchuDate, 10)			'発注日, varchar(10)
		xSql = xSql & " FROM [M_仕入先発注_締設定]"
		xSql = xSql & " WHERE [WTN_発注手動確定].[SESSIONID] = ?"
		xSql = xSql & " AND [WTN_発注手動確定].[作成日時] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
		xSql = xSql & " AND ISNULL([WTN_発注手動確定].[発注日], '') = '9999/99/99'"
		xSql = xSql & " AND [M_仕入先発注_締設定].[発注元仕入先CD] = [WTN_発注手動確定].[発注元仕入先CD]"
		xSql = xSql & " AND [M_仕入先発注_締設定].[発注元営業所CD] = [WTN_発注手動確定].[発注元営業所CD]"
		xSql = xSql & " AND [M_仕入先発注_締設定].[発注先仕入先CD] = [WTN_発注手動確定].[発注先仕入先CD]"
		xSql = xSql & " AND [M_仕入先発注_締設定].[発注先営業所CD] = [WTN_発注手動確定].[発注先営業所CD]"
		If xIdx = 0 Then
			xSql = xSql & " AND [M_仕入先発注_締設定].[" & xHacchuWeek & "発注締時間] >= ?"
			Call xParameterList.AddVarchar(apstrChokkinHacchuShimeTime, 5)		'？曜発注締時間, varchar(5)
		Else
			xSql = xSql & " AND [M_仕入先発注_締設定].[" & xHacchuWeek & "発注締時間] > ''"
		End If
		xSql = xSql & " AND ([M_仕入先発注_締設定].[祝日受注配送フラグ] = 1 OR NOT EXISTS (SELECT * FROM [M_祝祭日] WHERE [年月日] = ?))"
		Call xParameterList.AddVarchar(xHacchuDate, 10)			'年月日, varchar(10)
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateWorkData_HacchuKakutei(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	
	'SQL文(行番号更新)
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注手動確定] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WTN_発注手動確定].[SESSIONID]"
	xSql = xSql & ",[WTN_発注手動確定].[作成日時]"
	xSql = xSql & ",[WTN_発注手動確定].[発注先仕入先CD]"
	xSql = xSql & ",[WTN_発注手動確定].[納品日]"
	xSql = xSql & ",[WTN_発注手動確定].[発注元受信伝票番号]"
	xSql = xSql & ",[WTN_発注手動確定].[納品先店舗CD]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " [WTN_発注手動確定].[納品先店舗CD]"
	xSql = xSql & ",[WTN_発注手動確定].[残時間]"
	xSql = xSql & ",[WTN_発注手動確定].[発注先仕入先CD]"
	xSql = xSql & ",[WTN_発注手動確定].[納品日]"
	xSql = xSql & ",[WTN_発注手動確定].[発注元受信伝票番号]"
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WTN_発注手動確定]"
	xSql = xSql & " WHERE [WTN_発注手動確定].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注手動確定].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTN_発注手動確定].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTN_発注手動確定].[作成日時]"
	xSql = xSql & " AND TMP.[発注先仕入先CD] = [WTN_発注手動確定].[発注先仕入先CD]"
	xSql = xSql & " AND TMP.[納品日] = [WTN_発注手動確定].[納品日]"
	xSql = xSql & " AND TMP.[発注元受信伝票番号] = [WTN_発注手動確定].[発注元受信伝票番号]"
	xSql = xSql & " AND TMP.[納品先店舗CD] = [WTN_発注手動確定].[納品先店舗CD]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateWorkData_HacchuKakutei(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afCreateWorkData_HacchuKakutei = True
	
End Function

Function afUpdateWork_HacchuKakutei()
'************************************************************************
'*  関数名      : Function afUpdateWork_HacchuKakutei
'*  機能概要    : 画面の内容を発注確定用のワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_HacchuKakutei = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_HacchuKakutei(meisai_vbs.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_HacchuKakutei_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_HacchuKakutei = True
	
End Function

Function afUpdateWork_HacchuKakutei_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_HacchuKakutei_Sub
'*  機能概要    : 画面の内容を発注確定用のワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 納品先店舗CDを追加 by 末永
'************************************************************************
	Dim xlngSakiShiiresaki
	Dim xintNouhinsakiTenpoCd
	Dim xstrHacchuMotoDenpyoNo
	Dim xstrNouhinbi
	Dim xintKakuteiFlg
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_HacchuKakutei_Sub = False
	
	xlngSakiShiiresaki		= apRequestDataMap.GetLng("lngSakiShiiresaki_" & vIdx, 0)
	xintNouhinsakiTenpoCd   = apRequestDataMap.GetInt("intNouhinsakiTenpoCd_" & vIdx, 0)
	xstrHacchuMotoDenpyoNo	= apRequestDataMap.GetStr("strHacchuMotoDenpyoNo_" & vIdx)
	xstrNouhinbi			= apRequestDataMap.GetStr("strNouhinbi_" & vIdx)
	xintKakuteiFlg			= apRequestDataMap.GetInt("blnKakuteiFlg_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注手動確定] SET"
	xSql = xSql & " [確定対象フラグ] = ?"
	Call xParameterList.AddNumeric(xintKakuteiFlg, 1, 0)		'確定対象フラグ, numeric(1, 0)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngSakiShiiresaki, 8, 0)	'発注先仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(xintNouhinsakiTenpoCd, 4, 0)	'納品先店舗CD, numeric(4,0)
	xSql = xSql & " AND [発注元受信伝票番号] = ?"
	Call xParameterList.AddVarchar(xstrHacchuMotoDenpyoNo, 18)	'発注元受信伝票番号, varchar(18)
	xSql = xSql & " AND [納品日] = ?"
	Call xParameterList.AddVarchar(xstrNouhinbi, 10)			'納品日, varchar(10)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_HacchuKakutei_Sub(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_HacchuKakutei_Sub = True
	
End Function


Function afGetWorkData_HacchuKakutei()
'************************************************************************
'*  関数名      : Function afGetWorkData_HacchuKakutei
'*  機能概要    : 発注確定用の明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   納品先店舗が空白時の処理追加 by 末永
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	
	afGetWorkData_HacchuKakutei = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTN_発注手動確定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkData_HacchuKakutei(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	Call afGetNouhinsakiName()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [WTN_発注手動確定].[確定対象フラグ]"		'0
	xSql = xSql & ",[WTN_発注手動確定].[発注先仕入先CD]"		'1
	xSql = xSql & ",[WTN_発注手動確定].[納品日]"				'2
	xSql = xSql & ",[M_仕入先].[仕入先名称]"					'3
	xSql = xSql & ",[WTN_発注手動確定].[残時間]"				'4
	xSql = xSql & ",[WTN_発注手動確定].[発注書送信方法区分]"	'5
	xSql = xSql & ",[WTN_発注手動確定].[発注行数_ｺｰﾄﾞ有]"		'6
	xSql = xSql & ",[WTN_発注手動確定].[発注行数_ｺｰﾄﾞ無]"		'7
	xSql = xSql & ",[WTN_発注手動確定].[発注元受信伝票番号]"	'8
	xSql = xSql & ",[WTN_発注手動確定].[納品先店舗CD]"	        '9
	xSql = xSql & ",[M_店舗].[店舗名称]"	        '10
	xSql = xSql & " FROM [WTN_発注手動確定] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [WTN_発注手動確定].[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " ON  [M_店舗].[企業CD] = [WTN_発注手動確定].[納品先企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = [WTN_発注手動確定].[納品先店舗CD]"
	xSql = xSql & " WHERE [WTN_発注手動確定].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注手動確定].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注手動確定].[行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [WTN_発注手動確定].[行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)	'行番号, numeric(4, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)		'行番号, numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkData_HacchuKakutei(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		aplngDataCount = 0
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkData_HacchuKakutei = True
	
End Function

Function afGetNouhinsaki_ChangeDenpyoLayer(ByVal vKigyoCD, Byval vTenpoCD, ByVal vShiiresakiCD)
'************************************************************************
'*  関数名      : Function afGetNouhinsaki_ChangeDenpyoLayer
'*  機能概要    : 納品先名称取得
'*  引数        : ByVal vKigyoCD:企業CD
'*  引数        : ByVal vTenpoCD:店舗CD
'*  引数        : ByVal vShiiresakiCD:仕入先CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetNouhinsaki_ChangeDenpyoLayer = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
    xSql = xSql & " CASE WHEN ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[宛先表示名称],'') = ''"
    xSql = xSql & " THEN [M_企業].[企業名称] + '　' + [M_店舗].[店舗名称]"
    xSql = xSql & " ELSE [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[宛先表示名称]"
    xSql = xSql & " END AS 納品先名称"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[仕入先CD] = ?"
    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)				'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)				'店舗CD:Numeric(4, 0)	    
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetNouhinsakiName_ChangeDenpyoLayer(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apstrNouhinsakiName_Layer = ""
	Case Else
		'SQL_SUCCESS
		apstrNouhinsakiName_Layer = cfTryCStr(xTemp)
	End Select
	Set xParameterList = Nothing
	
	afGetNouhinsaki_ChangeDenpyoLayer = True
	
End Function

Function afFormatAmount(ByVal vcurValue)
'************************************************************************
'*  関数名      : Function afFormatAmount()
'*  機能概要    : 数量・入数のフォーマット処理
'*  引数        : ByVal vcurValue : 金額
'*  戻り値      : 数量のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
On Error Resume Next
	afFormatAmount = ""
	afFormatAmount = FormatNumber(vcurValue, 0, -1, 0, -1)
End Function


Function afGetChokuKuraKubunName(ByVal vintChokuKuraKubun)
'************************************************************************
'*  関数名      : Function afGetChokuKuraKubunName()
'*  機能概要    : 直倉区分の名称を返却する
'*  引数        : ByVal vintChokuKuraKubun : 直倉区分
'*  戻り値      : 直倉区分の名称
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
On Error Resume Next
	afGetChokuKuraKubunName = ""
	Select Case cfTryCInt(vintChokuKuraKubun, P_CON_CHOKU_KURA_KUBUN_CHOKUSOU)
	Case P_CON_CHOKU_KURA_KUBUN_CHOKUSOU
		afGetChokuKuraKubunName = "直送"
	Case P_CON_CHOKU_KURA_KUBUN_KURADASHI
		afGetChokuKuraKubunName = "倉出"
	End Select
End Function

Function afGetSendMethodName(ByVal vintSendMethod)
'************************************************************************
'*  関数名      : Function afGetSendMethodName()
'*  機能概要    : 送信方法区分の名称を返却する
'*  引数        : ByVal vintSendMethod : 送信方法区分
'*  戻り値      : 送信方法区分の名称
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
On Error Resume Next
	afGetSendMethodName = ""
	Select Case CInt(vintSendMethod)
	Case P_CON_SEND_METHOD_FAX
		afGetSendMethodName = "FAX"
	Case P_CON_SEND_METHOD_MAIL
		afGetSendMethodName = "MAIL"
	Case P_CON_SEND_METHOD_CSVDL
		afGetSendMethodName = "手動"
	End Select
End Function
%>
