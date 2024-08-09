<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : meisai_vbs.asp
'*  機能概要    : 
'*  備考        : 
'*  更新履歴    : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
	'■変数宣言
	Dim apstrSysDate			'-- システム日付
	Dim apstrSessionID			'-- SESSIONID
	Dim aplngTenpoCd			'-- ﾛｸﾞｵﾝ店舗CD

	Dim apintResult				'-- 処理結果
	Dim apstrResultItems		'-- 処理結果表示用
	Dim apintOutputPDFFlg		'-- 帳票出力ﾌﾗｸﾞ（0：検索実行、1：プレビュー、2：更新）
	Dim apintSelKensu			'-- 表示件数
	Dim apintInputType			'-- 生産数入力方法
	Dim apintSort				'-- 表示順
    Dim apintZeihyoji           '-- 税表示区分
		
	Dim apintHanseihinListCnt	'-- 検索結果表示件数
	Dim apstrHanseihinList()	'-- 検索結果リスト配列
	
	Dim apstrZaikoShimeYM		'-- 在庫締年月（取得値＋１ヶ月度）
	Dim apstrZaikoShimeNextYMD	'-- 在庫締年月の翌月開始日
	Dim apintMZaikoCtrlFlg		'-- 在庫ｺﾝﾄﾛｰﾙﾏｽﾀの有無（0:なし、1:あり）
	Dim apstrNextZaikoShimeDay	'-- 次回在庫締日
	
	Dim apintTanaoroshiJisshiKbn	'M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分
	Dim apblnExistBumonFlg			'部門存在フラグ

	'＜ワークテーブル更新用＞
	Dim xstrDataList_SyokuzaiCd		'-- 企業食材CD
	Dim xstrDataList_Input_Recip	'-- レシピ登録単位（生産数）
	Dim xstrDataList_Input_Zaiko	'-- 在庫単位（生産数）

	'在庫締状況
	Dim apstrZaikoShimeJyokyoYM     '-- 在庫締状況年月
	Dim apstrZaikoShimeJyokyoStatus '-- 在庫締状況ｽﾃｰﾀｽ

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************	

	Dim xSql
	Dim xParameterList
	Dim aparrMeisai_ZaikoCtrl()		'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ配列
	Dim apintMeisai_ZaikoCtrlCnt	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ配列件数
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTempEndDay
	Dim xResultCode
	If cfRequestToCLng("TransitFlag",0) = P_CON_SHORI_MODE_TRANSIT Then
        Call csCollectOperationLog("初期表示(在庫照会から表示)")
    Else
    	Call csCollectOperationLog("初期表示")
    End If
	'--------------------------------------------------
	' セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If

	'部門存在フラグ取得
	apblnExistBumonFlg = cfIsExistBumonList_Param(RIGHT(Session("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode)
	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀの値を取得
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [棚卸実施区分]"
	xSql = xSql & ",[締年月]"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'棚卸実施区分を取得
		apintTanaoroshiJisshiKbn = CLng(xTempTbl(0,0))
		'締年月の翌月の開始日を取得
        Call csGetGetudoDate(Left(DateAdd("m","1",CStr(xTempTbl(1,0))),7), apintKessanDay, apintGatsudoFlg, apstrZaikoShimeNextYMD , xTempEndDay)
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 7
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

	
End Sub


Function afGetZaikoShimeJyokyo(ByRef vZaikoShimeJyokyoYM, ByRef vZaikoShimeJyokyoStatus)
'************************************************************************
'*  関数名      : Function afGetZaikoShimeJyokyo()
'*  機能概要    : 在庫締処理状況の取得
'*  引数        : vZaikoShimeJyokyoYM, vZaikoShimeJyokyoStatus
'*  備考        : 
'*  更新履歴    : Rev 21.1.21  新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	afGetZaikoShimeJyokyo = False
	
	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀの値を取得
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "  FROM VG_在庫締最新状況 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)    '企業CD:Numeric(8, 0)
	'SQL実行
	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoShimeJyokyo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xResultCode
		Case SQL_DATA_NONE
			Call csOutputSqlLogError_Param("afGetZaikoShimeJyokyo(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
			apintResult = P_CON_MEISAI_RESULT_DATA_NONE
			Set xParameterList = Nothing
			Exit Function
		Case SQL_SUCCESS
			vZaikoShimeJyokyoYM     = CStr(xTempTbl(1, 0))
			vZaikoShimeJyokyoStatus = CStr(xTempTbl(2, 0))
		Case Else 'SQL_NG
			apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
			Set xParameterList = Nothing
			Exit Function
	End Select
	
	'正常終了
	afGetZaikoShimeJyokyo = True
	
End Function


Function afUpdateWK_Seisansu(ByVal vstrSessionID, _
							 ByVal vstrStartUpDateTime, _
							 ByVal vstrDataList_SyokuzaiCd, _
							 ByVal vstrDataList_Input_Recip, _
							 ByVal vstrDataList_Input_Zaiko, _
							 ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afUpdateWK_Seisansu()
'*  機能概要    : 画面表示の生産数をワークテーブルに更新
'*  引数        : ByVal vstrSessionID				: SessionID(IN)
'*		        : ByVal vstrStartUpDateTime			: 作成日時(IN)
'*              : ByVal vstrDataList_SyokuzaiCd		: 食材コード(IN)
'*              : ByVal vstrDataList_Input_Recip	: レシピ登録単位（生産数入力）(IN)
'*              : ByVal vstrDataList_Input_Zaiko	: 在庫単位（生産数入力）(IN)
'*              : ByVal vstrLogName					: ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xResultCode	

	Dim xIdx
	Dim xSyokuzaiCd
	Dim xarrInput_Recip
	Dim xarrInput_Zaiko
	Dim xInput_Recip
	Dim xInput_Zaiko
	
	afUpdateWK_Seisansu = False
	
	Set xParameterList = New ParameterList
	
	xIdx = 0
	For Each xSyokuzaiCd In Split(vstrDataList_SyokuzaiCd, vbLf)
		'入力がない場合、０セット
		'-- 生産数_レシピ登録単位
		If vstrDataList_Input_Recip = "" Then 
			xInput_Recip = 0
		Else
			xarrInput_Recip = Split(vstrDataList_Input_Recip, vbLf)
		
			xInput_Recip = Trim(xarrInput_Recip(xIdx))
			if xInput_Recip = "" Then xInput_Recip = 0
		End If
		'-- 生産数_在庫単位
		If vstrDataList_Input_Zaiko = "" Then 
			xInput_Zaiko = 0
		Else
			xarrInput_Zaiko = Split(vstrDataList_Input_Zaiko, vbLf)
		
			xInput_Zaiko = Trim(xarrInput_Zaiko(xIdx))
			if xInput_Zaiko = "" Then xInput_Zaiko = 0
		End If

		'SQL文
		xSql = "UPDATE [SVG_半製品生産入力] SET"
		xSql = xSql & "  [生産数_レシピ登録単位] = ?"
		xSql = xSql & " ,[生産数_在庫単位] = ?"
		Call xParameterList.AddMoney(xInput_Recip)		'-- 生産数_レシピ登録単位…money
		Call xParameterList.AddMoney(xInput_Zaiko)		'-- 生産数_在庫単位…money

		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [企業食材CD] = ?"
		Call xParameterList.AddVarchar(vstrSessionID, 20)		'SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(vstrStartUpDateTime, 19)	'作成日時…Varchar(19)
		Call xParameterList.AddVarchar(xSyokuzaiCd, 13)			'企業食材CD…Varchar(13)
		'INSERT実行
		xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWK_Seisansu(menuMeisai_vbs.asp)", vstrLogName, apblnConst_DebugMode)
		If xResultCode <> SQL_SUCCESS Then
			apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
			Set xParameterList = Nothing
			Exit Function
		End If

		xParameterList.Clear()
		xIdx = xIdx + 1
	Next
	Set objBASP = Nothing
	
	Set xParameterList = Nothing
	
	afUpdateWK_Seisansu = True
	
End Function

Function afReturnErrorHtml(xResultWord,xReturnItems)
'************************************************************************
'*  関数名		: Function afReturnErrorHtml() 
'*  機能概要	: 呼び出し元にコードを返却する
'*  引数		: xResultWord：処理結果
'*				: xReturnItems：返却アイテム
'*  備考		: 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************		
%>
	<div>
		  <input type="hidden" id="idResult" 		value="<% = xResultWord %>" />
		  <input type="hidden" id="idReturnItems"	value="<% = xReturnItems %>" />
	</div>
<%
End Function
%>
