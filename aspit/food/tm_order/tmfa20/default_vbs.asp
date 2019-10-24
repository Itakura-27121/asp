<!-- default_vbs.asp -->

<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'処理モード
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
		
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	Dim apstrStartUpDateTime		'-- 画面起動時の現在日時
	
	Dim apUpdateDayCount            '最終更新日カウント
	Dim apUpdateDayTbl()            '最終更新日リスト
	Dim apUpdateYear                '最終更新日(年)
	Dim apUpdateMonth               '最終更新日(月)
	Dim apUpdateDay	                '最終更新日(日)
	
	'■引継値
	Dim apstrKigyoCd                '企業CD
	Dim apstrShokuzaiCd             '食材CD
    Dim apstrFoodName               '食材名称
    Dim apstrStartMode              '起動モード(2:ﾎﾟｯﾌﾟｱｯﾌﾟ）
    Dim apblnGyomuShowFlg           '登録状況表示ﾌﾗｸﾞ(T/F)
    
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
		
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
		
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_Kensaku
	
	'-- 画面起動時の現在日時をセット
	apstrStartUpDateTime = cfSetDatetime()
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		apstrTitle = "オーダーブックマスタ（食材指定）"	
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_KENSAKU
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Kensaku()
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If

	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
		
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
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
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = " & aplngLogonKigyoCd
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	    'エラーメッセージ###
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afGetLastUpdateDate(ByRef apUpdateYear, ByRef apUpdateMonth, ByRef apUpdateDay)
'************************************************************************
'*  関数名      : Function afGetLastUpdateDate
'*  機能概要    : 最終更新日取得
'*  引数        : ByRef apUpdateYear  : 年(OUT)
'*              : ByRef apUpdateMonth : 月(OUT)
'*              : ByRef apUpdateDay   : 日(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetLastUpdateDate = False
	
	Set xParameterList = New ParameterList	
	
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 更新日付 AS OB最終更新日時 "
    
    xSql = xSql & " FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
    
    xSql = xSql & " UNION ALL "
    xSql = xSql & " SELECT "
    xSql = xSql & " 更新日付 AS OB最終更新日時 "
    
    xSql = xSql & " FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
    
    xSql = xSql & " ORDER BY OB最終更新日時 DESC "
    
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetLastUpdateDate(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Call csOutputSqlLogError_Param("afGetLastUpdateDate(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case SQL_DATA_NONE
		apUpdateYear	    = Year(apstrStartUpDateTime)
	    apUpdateMonth 	    = Month(apstrStartUpDateTime)
        apUpdateDay	        = Day(apstrStartUpDateTime)
        afGetLastUpdateDate = True
	Case SQL_SUCCESS
		apUpdateYear	    = CInt(Left(xTempTbl(0,0), 4))
	    apUpdateMonth 	    = CInt(Mid (xTempTbl(0,0), 6, 2))
        apUpdateDay	        = CInt(Mid (xTempTbl(0,0), 9, 2))
        afGetLastUpdateDate = True
	End Select

	Set xParameterList = Nothing
	
End Function
%>