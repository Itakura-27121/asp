<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = P_CON_ERR_CODE_SUCCESS
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'処理モード
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用

	'■変数宣言（データ更新時に使用）
	Dim aplngSelTenpo			'選択店舗Idx
	Dim aplngTenpoCd			'選択店舗CD
	Dim aplngEndofMonth			'月末日
	Dim apstrUriagebi()			'売上日
	Dim apstrUriageNendo		'売上年度
	Dim apintWeekCode()			'週CD
	Dim apintYoubiKbn()			'曜日区分
	Dim apintHolidayKbn()		'休日区分
	Dim aplngSouUriage()		'総売上
	Dim aplngJunUriage()		'純売上
	Dim aplngSyouhizei()		'消費税
	Dim aplngGroupNum()			'組数
	Dim aplngKyakuNum()			'客数
	Dim apintChgFlg()			'変更フラグ
	
	
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apintKessanMonth			'決算月
	Dim apstrWStartDate				'週初日
	Dim apintWStartDay				'週初曜日
	Dim apintNendoFlg				'年度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	
	
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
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
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
		

	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
	'If cfConnectDatabaseNCLI Then
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			
			Case P_CON_SHORI_MODE_MEISAI
				
				'StartModeの取得
				apstrStartMode  = CStr(Request("hidStartMode"))
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
				
			Case P_CON_SHORI_MODE_KOUSHIN
				'前画面の引継値を取得
				asInitialize_Koushin()	
		
				If Not afTourokuMain() Then 
					apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
					
				End If
				
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg, ByRef rintKessanMonth, ByRef rstrWStartDate, ByRef rintWStartDay, ByRef rintNendoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*              : ByRef rintKessanMonth : 決算月(OUT)
'*              : ByRef rintWStartDate : 週初日(OUT)
'*              : ByRef rintWStartDay : 週初曜日(OUT)
'*              : ByRef rintNendoFlg : 年度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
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
	xSql = xSql & ",[M_企業].[決算月]"
	xSql = xSql & ",[M_企業].[週初日]"
	xSql = xSql & ",[M_企業].[週初曜日]"
	xSql = xSql & ",[M_企業].[年度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERR_CODE_KESSAN_FAILED
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = P_CON_ERR_CODE_KIGYO_NONE
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		rintKessanMonth    = CInt(xTempTbl(2,0))
		rstrWStartDate    = (xTempTbl(3,0))
		rintWStartDay    = CInt(xTempTbl(4,0))
		rintNendoFlg    = CInt(xTempTbl(5,0))
		
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function
%>
