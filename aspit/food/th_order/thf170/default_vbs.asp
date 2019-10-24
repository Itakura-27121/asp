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

	'------------------------------------------------
	'【取得データ】
	 Dim apstrReqHatchuSoteibi						 '発注想定日
	 Dim apstrCurrentTime                            '現在時刻
	'【画面表示用変数】
	 Dim apHatchuSoteibiForDisplay                   '発注想定日(表示用)
	 Dim apShokuzaiChubunruiDisplayFlag              '食材中分類表示フラグ(True：表示、False：非表示)発注ｺﾝﾄﾛｰﾙ
	 Dim apKamokuDisableFlg							 '科目指定 発注ｺﾝﾄﾛｰﾙ
	 Dim aparrHyojijun()	                         '表示順配列
	 Dim apHyojijunSql                               '表示順Sql
	 Dim apNouhinDateLbl                             '納品日ﾗﾍﾞﾙ
	
	'------------------------------------------------
	 '【引継値】
    Dim apintReqTenpoCd                             '店舗CD(仕入先セレクト存在チェック)
    Dim apintTenpoCD								'店舗CD(企業ログイン時初期：先頭店舗CD)
    Dim apintTenpoIndex								'店舗Index
    Dim apstrReqWorkCreateDateTime_THF100           '発注状況一覧から遷移時の発注状況一覧のワーク作成日時

    '【共通変数】
     Dim apMaxDisplayCount                           '抽出最大件数

Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by 安田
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
				apstrTitle = "マルチ発注入力"
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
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
