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
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	Dim apTenpoIndex
	
	Dim apintDefaultTenpo			'店舗セレクトボックス初期値変数
	Dim apintDefaultBumon			'部門セレクトボックス初期値変数
	Dim apintDefaultHaikiDay		'廃棄日
	
	Dim apTransitedFromTGF480		'在庫照会から新しいウインドウで遷移してきている画面遷移かどうか(検索データの引き継ぎ判断に使用)
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*				: Rev 15.3.30 WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄのデータ作成(一覧⇒入力への遷移に使用するﾒﾆｭｰ内の食材CD）を追加 by 藤本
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
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("TransitFlag"))) <> "" Then
		apintDefault_ShoriMode = CLng(Request("TransitFlag"))
	End If
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
					
				'店舗・部門セレクトボックス初期値
				apintDefaultTenpo   = 0
				apintDefaultBumon   = 0
				apintDefaultHaikiDay = 0
				asInitialize_Meisai()
			Case P_CON_SHORI_MODE_AUTOMATIC , P_CON_SHORI_MODE_SEARCH
				asGetTenpoIndex() '取得した店舗コードをIndexに変換
				'明細検索・表示画面の表示前処理を実行
				apTransitedFromTGF480 = cfRequestToCLng("TransitFlag_TGF440", cfIIf(cfRequestToCLng("TransitFlag", 0)=2,1,0))
				'店舗・部門セレクトボックス初期値
				apintDefaultTenpo   = apTenpoIndex
				apintDefaultBumon   = cfTryCLng(CStr(Request("tgf440HaikiBumon")), Trim(CLng(Request("Bumon"))))
				apintDefaultHaikiDay = cfIIf( CStr(Request("Haikibi")) <> "" , Trim(CStr(Request("Haikibi"))) , 0)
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
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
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
	xSql = xSql & " FROM [M_企業]"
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
		
End Function



Sub asGetTenpoIndex()
'************************************************************************
'*  関数名      : Function asGetTenpoIndex
'*  機能概要    : 店舗Indexを取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*				: Rev 15.3.30 WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄのデータ作成(一覧⇒入力への遷移に使用するﾒﾆｭｰ内の食材CD）を追加 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	Dim xTenpoCd
	Dim xintResult
	Dim xIdx

    xTenpoCd = cfTryCLng(CStr(Request("tgf440HaikiTenpo")), CLng(Request("Tempo")))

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

	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asGetTenpoKbn(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apTenpoIndex = CLng(xTempTbl(0,0))
    Case SQL_DATA_NONE
		apTenpoIndex = 0
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
	
	Set xParameterList = Nothing
	
End Sub
%>
