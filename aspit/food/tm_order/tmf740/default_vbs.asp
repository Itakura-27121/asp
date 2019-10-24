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
	
	'【クッキー保存値】
	Dim apintC_MaxCount         '--表示件数
	Dim apintC_Unit             '--発注分類設定単位
	Dim apintC_Range            '--発注分類コード検索方法指定
    Dim apstrC_Or               '--在庫・発注で表示
    Dim apstrC_Hacchu           '--発注でのみ表示
    Dim apstrC_Zaiko            '--在庫でのみ表示
    Dim apintC_Status           '--登録状況
    Dim apintC_Misyou           '--企業未承認
    
    '----登録状況DL用------------------------------
    Dim apintC_UnitZ            '-- 表示対象
    Dim apintC_rdoNoneZ         '-- 未設定食材
    Dim apintC_rdoAssyuku       '-- 圧縮形式
    
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	Dim apblnGyomuShowFlg           '使用業務区分表示ﾌﾗｸﾞ(T/F)
			
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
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
				apstrTitle = "オーダーブックダウンロード"			
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()			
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
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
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

Function afGetDLDisplayPattern()
'************************************************************************
'*  関数名      : Function afGetDLDisplayPattern
'*  機能概要    : 表示順を取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.16 No.16_041 オーダーブックダウンロード機能追加（出力順) 新規作成 by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetDLDisplayPattern = False	
    
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & " SELECT [表示順CD] "
    xSql = xSql & "   , [表示順名称] "
    xSql = xSql & " FROM [MNT_ｵｰﾀﾞｰﾌﾞｯｸDL表示順] "
    xSql = xSql & " ORDER BY [表示順] "

	
    Set apResultDisplayPattern = cfSelectArrayData(xSql, xParameterList, "afGetDLDisplayPattern(default_vbs.asp)")
    Select Case apResultDisplayPattern.Code
    Case SQL_SUCCESS
	    afGetDLDisplayPattern = True	
    Case SQL_DATA_NONE
	    Set xParameterList = Nothing
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
	    Set xParameterList = Nothing
        Exit Function
    End Select
	Set xParameterList = Nothing

	
End Function
%>
