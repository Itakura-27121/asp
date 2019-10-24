<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言

	'処理モード
	Dim apintDefault_ShoriMode


Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default() 
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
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
	        apstrTitle = P_CON_TITLE_BROWSER	'単一画面の為
	    End Select
	    apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
	    
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
		Case P_CON_SHORI_MODE_MEISAI
			'明細検索・表示画面の表示前処理を実行(meisai_vbs.asp)
			Call asInitialize_Meisai()
		End Select
				
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行(default_html.asp)
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub
%>
