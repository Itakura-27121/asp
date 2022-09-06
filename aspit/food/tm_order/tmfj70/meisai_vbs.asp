<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrCodeFrom		        '食材コード(From)
	Dim apstrCodeTo		            '食材コード(To)
	Dim apstrCode                   '食材コード(複数指定)
	Dim apintCodeMethod	            'コード(指定条件)
	Dim apstrName			        '食材名称
	
	Dim apintDisplayCount			'表示件数
	Dim apstrShiiresakiCd			'仕入先CD
	
	Dim apHacchuShienHoushikiCnt    '発注支援方式 件数
	Dim apHacchuShienHoushikiTbl()  '発注支援方式 取得データテーブル
	Dim apintHacchuTenHacchuAvailableFlg  '発注点発注が利用できるかどうかの判断
	
	Dim apHacchuTenSuryouPatternCnt	  '発注点数量ﾊﾟﾀｰﾝ 件数
	Dim apHacchuTenSuryouPatternTbl() '発注点数量ﾊﾟﾀｰﾝ 取得データテーブル
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrUpdateDate				'更新日付
	Dim aplngDataCount				'データ件数
	Dim apRequestDataMap
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID

'--tmfj70用	
	Dim aplngSelTenpoCd			'--- 店舗選択
	Dim aplngSelGyotaiCd		'--- 業態選択
	Dim apstrSelHacchuBunrui	'--- 発注分類選択
	Dim aplngSelDaiBunrui		'--- 大分類選択	
	Dim aplngSelChuBunrui		'--- 中分類選択	
	
	Dim apintSettei             '--- 設定

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】変数初期化処理
	'--------------------------------------------------
	apstrCodeFrom		= ""
	apstrCodeTo		= ""
	apintCodeMethod	= G_CON_SHITEI_METHOD_VALUE
	apstrName			= ""
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apstrShiiresakiCd			= ""
	apintSettei 				= P_CON_RDO_SETTEI_SETTEIZUMI
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If	

	'食材大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		'Call csOutputLogDebug("asInitialize_Sample(sample_vbs.asp)", "食材大分類リスト", apblnConst_DebugMode)
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	apintHacchuTenHacchuAvailableFlg = 0
	
	'発注支援区分のセレクトボックス用データ取得
	If Not afGetHacchuShienHoushiki() Then
		apintDefault_ErrCd = 5
		Exit Sub
	End If
	
	If( apintHacchuTenHacchuAvailableFlg = 1 )Then
		'発注点数量パターン  データ取得
		If Not afGetHacchuTenSuryouPattern() Then
		'	apintDefault_ErrCd = 1
			Exit Sub
		End If
	End If
		
End Sub



Function afGetHacchuShienHoushiki()
'************************************************************************
'*  関数名      : Sub afGetHacchuShienHoushiki()
'*  機能概要    : 発注支援区分データ取得
'*  引数        : 無し
'*  備考        : apHacchuShienHoushikiCnt , apHacchuShienHoushikiTbl にそれぞれデータ格納
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
Dim xSql
Dim xParameterList
	
	afGetHacchuShienHoushiki = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     発注支援区分 "
	xSql = xSql & "    ,発注支援方式_発注点発注方式 "
	xSql = xSql & "    ,発注支援方式_週間必要数量発注方式 "
	xSql = xSql & " FROM"
	xSql = xSql & "   M_発注ｺﾝﾄﾛｰﾙ "
	xSql = xSql & " WHERE "
	xSql = xSql & "   企業CD = ? "
	xSql = xSql & " AND 発注支援区分 = 1 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apHacchuShienHoushikiCnt, apHacchuShienHoushikiTbl, "asGetHacchuShienHoushiki(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_KUBUN_HACCHUTEN,0)) = 1 )Then
			apintHacchuTenHacchuAvailableFlg = 1
		End If
	End Select

    Set xParameterList = Nothing
    
	afGetHacchuShienHoushiki = True
End Function



Function afGetHacchuTenSuryouPattern()
'************************************************************************
'*  関数名      : Sub afGetHacchuTenSuryouPattern()
'*  機能概要    : 発注点数量パターン データ取得
'*  引数        : 無し
'*  備考        : apHacchuTenSuryouPatternCnt , apHacchuTenSuryouPatternTbl にそれぞれデータ格納
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
Dim xSql
Dim xParameterList
	
	afGetHacchuTenSuryouPattern = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     企業CD "
	xSql = xSql & "    ,発注点数量ﾊﾟﾀｰﾝCD "
	xSql = xSql & "    ,発注点数量ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " FROM M_発注点数量パターン "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apHacchuTenSuryouPatternCnt, apHacchuTenSuryouPatternTbl, "afGetHacchuTenSuryouPattern(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select

    Set xParameterList = Nothing
    
	afGetHacchuTenSuryouPattern = True
End Function


Function afGetSqlShokuzaiTanka(ByVal vintSetteiTanni)
'************************************************************************
'*  関数名      : Sub afGetSqlShokuzaiTanka()
'*  機能概要    : 食材の単価を出すSQL項目抽出のSQLを書きだす
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.5 新規作成 by 藤本
'************************************************************************
    Dim xSql
    xSql = ""

    If( vintSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        xSql = xSql & ",CASE WHEN [WK_食材一覧].半製品区分 = 1  "
        xSql = xSql & "      THEN CASE WHEN ISNULL([M_企業食材].新半製品開始日,'9999/99/99') <= CONVERT(VARCHAR, GETDATE(), 111) "
        xSql = xSql & "                THEN [M_企業食材].新半製品原価 "
        xSql = xSql & "                ELSE [M_企業食材].半製品原価 END "
        xSql = xSql & "      ELSE CASE WHEN ISNULL([WK_食材一覧].新単価開始日 ,'9999/99/99')  <= CONVERT(VARCHAR, GETDATE(), 111) "
        xSql = xSql & "                THEN [WK_食材一覧].本部新売価 "
        xSql = xSql & "                ELSE [WK_食材一覧].本部旧売価 END "
        xSql = xSql & "      END  AS 単価 "
    Else
        xSql = xSql & ",CASE WHEN [WK_食材一覧].半製品区分 = 1  "
        xSql = xSql & "      THEN CASE WHEN ISNULL([WK_食材一覧].新半製品開始日,'9999/99/99') <= CONVERT(VARCHAR, GETDATE(), 111) "
        xSql = xSql & "                THEN [WK_食材一覧].新半製品原価 "
        xSql = xSql & "                ELSE [WK_食材一覧].半製品原価 END "
        If Cstr(Session("Wk_ComType")) = CON_HONBU Then
            xSql = xSql & "      ELSE 本部売価 "
        Else
            xSql = xSql & "      ELSE 店舗売価 "
        End If
        xSql = xSql & "      END  AS 単価 "
	End If

    afGetSqlShokuzaiTanka = xSql

End Function

%>
