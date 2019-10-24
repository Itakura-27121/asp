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
	
	'利用者区分
	Dim apstrComType
	apstrComType		 = Trim(Session("ComType"))
	
	'ログ出力用名称
	Dim apstrLogName
	apstrLogName		= SESSION("PROCID")
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apintFcMode					'FC区分
	Dim aplngLogonKigyoCd			'ログオン企業CD
	Dim apstrLogonUserId			'ログオンユーザID
	Dim apintTenpoKbn				'店舗区分
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	apintFcMode			= 0			'0:通常（※次Verで定数と入れ替え予定）
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= 9			'店舗区分(9:全て)（※次Verで定数と入れ替え予定）
	
	Dim apstrDetail					'メッセージ詳細
	
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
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
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	else
		apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	End If
	

	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			
			Case P_CON_SHORI_MODE_MEISAI
				'初期表示画面の表示前処理を実行
				asInitialize_Meisai()
				
			Case P_CON_SHORI_MODE_UPLOAD
				'アップロード処理実行
				asInitialize_Upload()
				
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

Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", SESSION("PROCID"))
End Sub

%>
