<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	
	Dim apintDefault_DispMode
	'　⇒【画面フェーズとして使用】
	Dim apintDefault_DataMode
	' ⇒【データフェーズとして使用】
	Dim agintUpdPhase
	' ⇒【追加ﾌﾗｸﾞ(更新区分)として使用】
	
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
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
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
    If Trim(CStr(Request("hidPhase"))) = "" Then
        	Call csCheckUseFunction(SESSION("PROCID"))
    End If

	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	'-- 画面起動時の現在日時をセット
	apstrStartUpDateTime = cfSetDatetime()
	
	
	'--------------------------------------------------
	' 画面表示モード設定
	'--------------------------------------------------
	'-- 画面表示モード変数を「新規登録」定数で初期化
	apintDefault_DispMode    = CON_PHASE_NEW_MENU
	
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidPhase"))) <> "" Then
		apintDefault_DispMode = CLng(Trim(CStr(Request("hidPhase"))))
	End If
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'PCのみタイトル表示
		If cfEqDeviceType(G_CON_DEVICE_PC) Then
			'表示タイトル設定
			Select Case apintDefault_DispMode
				Case CON_PHASE_NEW_MENU, CON_PHASE_NEW_LIST
					apstrTitle = "伝票登録 (仕入伝票)"
					apstrTitleColor = ""
				Case CON_PHASE_NEWHEN, CON_PHASE_HENPIN
					apstrTitle = "伝票登録 (返品伝票)"
				    apstrTitleColor = "color:red;"
				Case CON_PHASE_TEISEI, CON_PHASE_KAIKAKE, CON_PHASE_MIKENPIN
					apstrTitle = "伝票訂正"
					apstrTitleColor = ""
				Case CON_PHASE_SABUN
				    apstrTitle = "伝票登録 (差分伝票)"
				    apstrTitleColor = ""
			End Select
			
			'表示サブタイトル設定
			apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		End If
		
		'画面表示モードによって行う処理を制御
		Select Case apintDefault_DispMode
			Case CON_PHASE_NEW_MENU, CON_PHASE_NEW_LIST, CON_PHASE_NEWHEN, CON_PHASE_HENPIN, CON_PHASE_SABUN
				asInitialize_Meisai()

			Case CON_PHASE_TEISEI, CON_PHASE_KAIKAKE, CON_PHASE_MIKENPIN
				asInitialize_Meisai()
				
				If apintDefault_ErrCd = 0 And cfEqDeviceType(G_CON_DEVICE_PC) Then
					If CLng(apCheckTbl(CON_HEDDER_S_DENPYO_KUBUN, 0)) <> 1 Then
						apstrTitle = "伝票訂正 (仕入伝票)"
					Else
						apstrTitle = "伝票訂正 (返品伝票)"
						apstrTitleColor = "color:red;"
					End If
				End If
		End Select
		'表示サブタイトル設定
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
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
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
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
	xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = 1        
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function
%>