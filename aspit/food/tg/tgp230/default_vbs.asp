<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	
	Dim aplngLogonKigyoCd			'ログオン企業CD
	Dim apstrSimeNengetu			'締年月
	Dim apintKessanDay				'決算日
	Dim apintSimeDay				'締日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apintSimeChk				'在庫締チェック結果
	Dim apstrSyoriMsg				'処理メッセージ
	Dim apstrSyoriStatus			'処理ステータス
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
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
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		
		'明細検索・表示画面の表示前処理を実行
		Call asInitialize_Meisai()
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = SQL_NG
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub

Function afGetSimeNengetu()
'************************************************************************
'*  関数名      : Function afGetSimeNengetu
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrSimeNow				'現在の締年月
	
	afGetSimeNengetu = False
	
	Set xParameterList = New ParameterList
	
	'--------------------------------
	' 企業情報を取得
	'--------------------------------
	'SQL文
	xSql = ""
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetSimeNengetu(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		'企業マスタが登録されていません。
		apintDefault_ErrCd = P_CON_NO_EXIST_KIGYO
		Exit Function
	Case Else
		'SQL_SUCCESS
		apintKessanDay     = CInt(xTempTbl(0,0))
		apintGatsudoFlg    = CInt(xTempTbl(1,0))
	End Select
	
	'パラメータのクリア
	xParameterList.Clear

	'--------------------------------
	' 在庫コントロール情報を取得
	'--------------------------------
	'SQL文
	xSql = ""
	xSql = "SELECT"
	xSql = xSql & " [M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetSimeNengetu(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		'在庫基本マスタが登録されていません。
		apintDefault_ErrCd = P_CON_NO_EXIST_ZAIKO
		Exit Function
	Case Else
		'SQL_SUCCESS
		xstrSimeNow = xTempTbl(0,0)
	End Select
	
	If xTempTbl(0,0) <> "" Then
		'現在の締年月＋１月
		apstrSimeNengetu = Left(Cstr(DateAdd("m", 1, xTempTbl(0,0) & "/01")) ,7)
	Else
		'在庫基本マスタに締日が設定されていません。
		apintDefault_ErrCd = P_CON_NO_SIME_ZAIKO
	End If

	afGetSimeNengetu = True
	
End Function

%>
