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
	
	'■変数宣言（項目設定画面）
	Dim apHeaderDefaultFlg          'ﾃﾞﾌｫﾙﾄヘッダ出力フラグ
	Dim apHeaderSetteingFlg         '設定ヘッダ出力フラグ
	Dim apTokusyuFlg                '特殊項目表示フラグ
	Dim apTokusyuFlg2               '特殊項目表示フラグ2
	Dim apTokusyuFlg3               '特殊項目表示フラグ3(食材親CD)
	Dim apTokusyuFlg4               '特殊項目表示フラグ4(N価)
    Dim apintUseSafetyFoodKubun     '食の安心情報ｻｰﾋﾞｽ使用区分
	Dim apDefaultFlg                'ﾃﾞﾌｫﾙﾄ項目表示ﾌﾗｸﾞ	
	Dim apLeft_Default_Cnt          'ﾃﾞﾌｫﾙﾄ表示項目数
	Dim apLeft_Default_Tbl()        'ﾃﾞﾌｫﾙﾄ表示項目
	Dim apLeft_Setting_Cnt          '表示項目数
	Dim apLeft_Setting_Tbl()        '表示項目
	Dim apRight_Default_Cnt         'ﾃﾞﾌｫﾙﾄ設定項目数
	Dim apRight_Default_Tbl()       'ﾃﾞﾌｫﾙﾄ設定項目
	Dim apRight_Setting_Cnt         '設定項目数
	Dim apRight_Setting_Tbl()       '設定項目

Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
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
	' ユーザー操作履歴出力
	'--------------------------------------------------
    If Trim(CStr(Request("hidShoriMode"))) = "" Then
        Call csCollectOperationLog("初期表示")
    Else
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
                Call csCollectOperationLog("検索画面表示")
		    Case P_CON_SHORI_MODE_KOUMOKU
                Call csCollectOperationLog("表示項目設定画面表示")
		    Case P_CON_SHORI_MODE_KOUMOKU_DL
                Call csCollectOperationLog("ダウンロード出力項目設定画面表示")
		End Select
    End If
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'表示タイトル設定
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI,P_CON_SHORI_MODE_DOWNLOAD_ERROR
				apstrTitle = P_CON_TITLE_SEARCH
			Case P_CON_SHORI_MODE_KOUMOKU
				apstrTitle = P_CON_TITLE_KOUMOKU
		    Case P_CON_SHORI_MODE_KOUMOKU_DL
				apstrTitle = P_CON_TITLE_KOUMOKU_DL
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索画面の表示前処理を実行
				asInitialize_Meisai()
		    Case P_CON_SHORI_MODE_KOUMOKU
				'表示項目設定画面の表示前処理を実行
				asInitialize_Koumoku()
		    Case P_CON_SHORI_MODE_KOUMOKU_DL
				'ダウンロード表示項目設定画面の表示前処理を実行
				asInitialize_Koumoku_DL()
			Case P_CON_SHORI_MODE_DOWNLOAD_ERROR
				'ダウンロード処理中にエラーが発生
                apintDefault_ErrCd = CInt(Trim(CStr(Request("hidDownloadResult"))))
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = 1
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
		    apintDefault_ErrCd = 99
        End If
    End Select

	Set xParameterList = Nothing
	
End Function
%>
<% '食の安心情報ｻｰﾋﾞｽ使用区分の取得%>
<%
Function afGetSafetyFoodKubun(ByRef rintUseSafetyFoodKubun)
'************************************************************************
'*  関数名      : Function afGetSafetyFoodKubun
'*  機能概要    : 食の安心情報ｻｰﾋﾞｽ使用区分の取得
'*  引数        : ByRef rintUseSafetyFoodKubun 食の安心情報ｻｰﾋﾞｽ使用区分(OUT)
'*	戻り値		: True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempResult
    Dim xResultCode

    afGetSafetyFoodKubun = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_企業修正].[食の安心情報ｻｰﾋﾞｽ使用区分]"
    xSql = xSql & " FROM [M_企業修正] " 
    xSql = xSql & " WHERE [M_企業修正].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTempResult, "afGetSafetyFoodKubun(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    rintUseSafetyFoodKubun = cfTryCInt(xTempResult,0)
		afGetSafetyFoodKubun = True
    Case SQL_DATA_NONE
	    apintDefault_ErrCd = 99
	    Call csOutputSqlLogError_Param("afGetSafetyFoodKubun(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select

    Set xParameterList = Nothing
	
End Function
%>
