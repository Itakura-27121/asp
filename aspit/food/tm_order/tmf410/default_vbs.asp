<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'【エラーコード】
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'【処理モード】
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
	
	'【クッキー保存値】
	Dim apintMaxCount               '表示件数
	Dim apintDefaultHBTanni         '発注分類設定単位
	Dim apintUseEnd                 '使用期間：使用終了【0:チェックなし 1:チェックあり】
	Dim apintUseNow                 '使用期間：使用中【0:チェックなし 1:チェックあり】
	Dim apintUseBefore              '使用期間：使用開始前【0:チェックなし 1:チェックあり】
	Dim apintUseZaikoHacchu         '使用業務区分：在庫・発注で使用【0:チェックなし 1:チェックあり】
	Dim apintUseHacchuOnly          '使用業務区分：発注でのみ使用【0:チェックなし 1:チェックあり】
	Dim apintUseZaikoOnly           '使用業務区分：在庫でのみ使用【0:チェックなし 1:チェックあり】
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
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
	
	    '表示タイトル設定
        Select Case apintDefault_ShoriMode
	        Case P_CON_SHORI_MODE_MEISAI
		        apstrTitle = "発注分類マスタ"
	        Case P_CON_SHORI_MODE_TOUROKU_COPY
		        apstrTitle = "発注分類マスタ（複写登録）"
	        
        End Select
	    apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			Case P_CON_SHORI_MODE_TOUROKU_COPY
				'複写登録画面の表示前処理を実行
				asInitialize_TourokuCopy()
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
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

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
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
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_ERR_CODE_KESSAN_FAILED    
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = P_CON_ERR_CODE_KIGYO_NONE
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetHBDispCtrlFlg(ByRef rintShiiresaki_Flg, ByRef rintBumon_Flg)
'************************************************************************
'*  関数名      : Function afGetHBDispCtrlFlg()
'*  機能概要    : M_発注コントロールから発注分類表示制御使用フラグを取得
'*  引数        : ByRef rintShiiresaki_Flg：発注分類制御使用フラグ_仕入先(OUT)
'*              : ByRef rintBumon_Flg     ：発注分類制御使用フラグ_部門  (OUT)
'*  備考        : 検索時・登録時に使用
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetHBDispCtrlFlg = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先, "
    xSql = xSql & " M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_部門 "
    xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ " 
    xSql = xSql & " WHERE "
    xSql = xSql & " 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)    
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHBDispCtrlFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    Exit Function    
	Case SQL_DATA_NONE
		rintShiiresaki_Flg = 0
		rintBumon_Flg      = 0
	Case Else
		'SQL_SUCCESS
		rintShiiresaki_Flg   = CInt(xTempTbl(0,0))
		rintBumon_Flg        = CInt(xTempTbl(1,0))
	End Select
    
    Set xParameterList = Nothing
    
    afGetHBDispCtrlFlg = True        

End Function

Function afIsExistBumon(ByRef rintBumon_Flg)
'********************************************************************************************
'*  関数名      : Function afIsExistBumon
'*  機能概要    : 部門マスタの存在チェック
'*  引数        : ByRef rintBumon_Flg     ：M_部門存在ﾌﾗｸﾞ (OUT)【0:存在しない 1:存在する】 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'********************************************************************************************
    Dim xSql
    Dim xParameterlist
    
    afIsExistBumon = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " M_部門.部門CD "
    xSql = xSql & " FROM M_部門 " 
    xSql = xSql & " WHERE "
    xSql = xSql & " M_部門.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)         
    If apstrwkComType = CON_TENPO Then
        xSql = xSql & " AND "
        xSql = xSql & " M_部門.店舗CD = ? "    
            Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
    End If
        
    Select Case cfIsExistData_Param(xSql,xParameterList,"afIsExistBumon(default_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
	    Exit Function    
	Case SQL_DATA_NONE
		rintBumon_Flg      = 0
	Case Else
		'SQL_SUCCESS
		rintBumon_Flg      = 1
	End Select
	
	Set xParameterList = Nothing
    
    afIsExistBumon = True
    
End Function

%>
