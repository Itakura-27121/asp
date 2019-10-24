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
	
	Dim apintTenpoIndex				'店舗コード表示順
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
	' 変数設定
	'--------------------------------------------------
	'-- 処理モード
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("TransitFlag"))) <> "" Then
		apintDefault_ShoriMode = CLng(Trim(CStr(Request("TransitFlag"))))
	End If
	
	'-- 画面起動時の現在日時をセット
	apstrStartUpDateTime = cfSetDatetime()
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			Case P_CON_SHORI_MODE_TRANSIT
				'明細検索・表示画面の表示前処理を実行
				If afGetTenpoIndex() Then  '取得した店舗コードをIndexに変換
    				asInitialize_Meisai()		
				End If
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
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
	xSql = xSql & " FROM [M_企業] WITH (NOLOCK)"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True    
	Case SQL_DATA_NONE
	    Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintDefault_ErrCd = 1
	Case Else
        'SQL_NG_TIMEOUT, SQL_NG_DEADLOCK, SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afGetTenpoKbn(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpoKbn
'*  機能概要    : 店舗名称を取得
'*  引数        : ByRef vKigyoCd	: ﾛｸﾞｲﾝ企業CD(IN)
'*		        : ByRef vTenpoCd	: 選択店舗CD(IN)
'*		        : ByRef rTenpoKbn	: 選択店舗区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
		
	afGetTenpoKbn = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "		[店舗区分]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)		'-- 企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)		'-- 店舗CD:Numeric(4, 0)
	

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoKbn(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rTenpoKbn	= CLng(xTempTbl(0,0))
		afGetTenpoKbn = True
    Case SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetTenpoIndex()
'************************************************************************
'*  関数名      : Function afGetTenpoIndex
'*  機能概要    : 店舗Indexを取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.5 新規作成 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTenpoCd
	Dim xIdx
	Dim xResultCode
	
	afGetTenpoIndex = False
	
    xTenpoCd = CLng(Request("Tempo"))

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " 表示順 "
	xSql = xSql & " FROM MT_店舗選択表示 "
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
	xSql = xSql & " AND 表示店舗CD = ? "
	Call xParameterList.AddNumeric(xTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoIndex(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apintTenpoIndex = CLng(xTempTbl(0,0))
		afGetTenpoIndex = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	
	Set xParameterList = Nothing
	
End Function

%>
