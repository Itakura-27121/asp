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
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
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
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_KIHON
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
			Case P_CON_SHORI_MODE_KIHON
				apstrTitle = "発注基本設定"
			Case P_CON_SHORI_MODE_HATYU
				apstrTitle = "発注入力項目制御設定"
			Case P_CON_SHORI_MODE_SYUKAN
				apstrTitle = "週間発注入力項目制御設定"
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_KIHON
				'発注基本設定の表示前処理を実行
				asInitialize_Kihon()
			Case P_CON_SHORI_MODE_HATYU
				'発注入力項目制御設定の表示前処理を実行
				asInitialize_Hatyu()
				asInitialize_HatyuHyojiKoumoku()
				asInitialize_HyojiKoumoku()
				asZenbumon_Check()
			Case P_CON_SHORI_MODE_SYUKAN
				'週間発注入力項目制御設定の表示前処理を実行
				asInitialize_Syukan()
				asInitialize_HatyuHyojiKoumoku_Syukan()
				asInitialize_HyojiKoumoku_Syukan()
				asZenbumon_Check_Syukan()
			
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
