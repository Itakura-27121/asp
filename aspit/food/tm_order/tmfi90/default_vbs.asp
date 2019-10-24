<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'表示メッセージ
	Dim apintDefault_Message
	
	'■変数宣言(セレクト・レイヤ向け)
	Dim apstrStartDay	    '基点日(月度開始日)
	Dim apintTanaoroshiKbn	'棚卸実施区分(1:部門単位、2：店舗単位)
	
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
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
	' メッセージ設定
	'--------------------------------------------------
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidMessage"))) <> "" Then
		apintDefault_Message = Trim(CStr(Request("hidMessage")))
	End If
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
	
		'明細検索・表示画面の表示前処理を実行
		asInitialize_Meisai()
		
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
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afGetTanaoroshiKbn()
'************************************************************************
'*  関数名      : Function afGetTanaoroshiKbn
'*  機能概要    : M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.4.2 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xParameterList

    afGetTanaoroshiKbn = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示対象店舗企業のM_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分を取得)
    xSql = ""
    xSql = xSql & "SELECT 棚卸実施区分 "
    xSql = xSql & "FROM M_在庫ｺﾝﾄﾛｰﾙ "
    xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD (Numeric , 8,0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, apintTanaoroshiKbn, "afGetTanaoroshiKbn(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afGetTanaoroshiKbn = True
End Function


%>
