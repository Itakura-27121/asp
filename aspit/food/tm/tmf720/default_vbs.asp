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
	' ⇒共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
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
				apstrTitle = "仕入先食材マスタ"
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



Function afGetShiiresakiInfo(ByRef rlngShiiresakiCode, ByRef rlngHacchuShiireStringKbn, ByRef rstrKaikeiTani)
'************************************************************************
'*  関数名      : Function afGetShiiresakiInfo()
'*  機能概要    : 仕入先CD・発注先仕入先紐付項目区分(メーカーコード/仕入先コード)・会計単位取得処理
'*  引数        : ByRef rlngShiiresakiCode        : 仕入先CD(OUT)
'*              : ByRef rlngHacchuShiireStringKbn : 発注先仕入先紐付項目区分(OUT)
'*              : ByRef rstrKaikeiTani            : 会計単位(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetShiiresakiInfo = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 1"
	xSql = xSql & " [MNT_仕入先発注_商品情報関連].[商品情報仕入先CD]"
	xSql = xSql & ",[MNT_仕入先発注_商品情報関連].[発注先仕入先紐付項目区分]"
	xSql = xSql & ",[MNT_仕入先発注_商品情報関連].[会計単位]"
	xSql = xSql & " FROM [MNT_仕入先発注_商品情報関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [MNT_仕入先発注_商品情報関連].[ログオン仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'ログオン仕入先CD, numeric(8,0)
	xSql = xSql & " AND [MNT_仕入先発注_商品情報関連].[ログオン営業所CD] IN (0, ?)"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	    'ログオン営業所CD, numeric(3,0)
	xSql = xSql & " ORDER BY [MNT_仕入先発注_商品情報関連].[ログオン営業所CD] DESC"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShiiresakiInfo(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetShiiresakiInfo(default_vbs.asp)", xSql, xParameterList)
		apintDefault_ErrCd = 2
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		rlngShiiresakiCode        = cfTryCLng(xTempTbl(0, 0), 0)
		rlngHacchuShiireStringKbn = cfTryCLng(xTempTbl(1, 0), 0)
		rstrKaikeiTani            = cfTryCStr(xTempTbl(2, 0))
	End Select
	Set xParameterList = Nothing
	
	afGetShiiresakiInfo = True
	
End Function
%>
