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
'	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
	
	'画面フェーズ
	Dim agDispPhase
	
	'データフェーズ
	Dim agDataPhase
	
	'更新フェーズ
	Dim agKoushinPhase
	
	
	''■変数宣言(セレクト・レイヤ向け)
	' ⇒共通セレクトボックスで使用する変数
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
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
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
	' 処理モード設定(データフェーズ)
	'--------------------------------------------------
	agDispPhase    = CON_PHASE_NEW
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidPhase"))) <> "" Then
		agDispPhase = CLng(Trim(CStr(Request("hidPhase"))))
	End If
		
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'表示タイトル設定
		Select Case agDispPhase
			Case  CON_PHASE_NEW, CON_PHASE_NEWLIST, CON_PHASE_MINEWLIST
				apstrTitle = "伝票登録（売上伝票）"
				apstrTitleColor = ""
			Case CON_PHASE_NEWHEN ,CON_PHASE_NEWHENLIST, CON_PHASE_MINEWHENLIST
				apstrTitle = "伝票登録（返品伝票）"
				apstrTitleColor = "color:red;"
			Case CON_PHASE_ISAN, CON_PHASE_ISAN_MI
				apstrTitle = "伝票訂正（売上伝票）"
				apstrTitleColor = ""
			Case CON_PHASE_NOMAL, CON_PHASE_MISYUKKA,CON_PHASE_URIKAGE
				apstrTitle = "伝票訂正"
				apstrTitleColor = ""
			Case CON_PHASE_HENPIN
				apstrTitle = "伝票登録（返品伝票）"
				apstrTitleColor = "color:red;"
			Case CON_PHASE_SABUN
				apstrTitle = "伝票登録（差分伝票）"
				apstrTitleColor = ""
			Case CON_PHASE_UPDNEW
				if Request("hidDenKbn") = "1" Then
					apstrTitle = "伝票登録（返品伝票）"
					apstrTitleColor = "color:red;"
				else
					apstrTitle = "伝票登録（売上伝票）"
					apstrTitleColor = ""
				End If
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case agDispPhase
			Case CON_PHASE_NOMAL, CON_PHASE_MISYUKKA, CON_PHASE_URIKAGE
				asInitialize_Meisai()
				If apintDefault_ErrCd = 0 And cfEqDeviceType(G_CON_DEVICE_PC) Then
					If CLng(aparrHedderData(CON_HEDDER_S_DEN_KUBUN, 0)) <> 1 Then
						apstrTitle = "伝票訂正 (売上伝票)"
						apstrTitleColor = ""
					Else
						apstrTitle = "伝票訂正 (返品伝票)"
						apstrTitleColor = "color:red;"
					End If
				End If
			Case  CON_PHASE_NEW, CON_PHASE_NEWLIST, CON_PHASE_MINEWLIST, CON_PHASE_UPDNEW
				asInitialize_Meisai()
			Case CON_PHASE_NEWHEN ,CON_PHASE_NEWHENLIST, CON_PHASE_MINEWHENLIST
				asInitialize_Meisai()
			Case CON_PHASE_ISAN, CON_PHASE_ISAN_MI
				asInitialize_Meisai()
			Case CON_PHASE_HENPIN
				asInitialize_Meisai()
			Case CON_PHASE_SABUN
				asInitialize_Meisai()
			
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
%>
