<!-- jouken_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	Dim apintJoukenKensakuListCnt	'-- 検索結果表示件数
	Dim apstrJoukenKensakuList()	'-- 検索結果リスト配列
	
	Dim apstrSessionID
	

Sub asInitialize_Jouken()
'************************************************************************
'*  関数名      : Function asInitialize_Jouken()
'*  機能概要    : 条件検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*				: Rev 16.3.2  No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTempEndDay
    Dim xResultCode

	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	
	Set xParameterList = New ParameterList
    If Request("TransitFlag") = "1" Then
        Call csCollectOperationLog("初期表示(在庫照会から表示)")	
    Else
        Call csCollectOperationLog("初期表示")	
    End If
	'--------------------------------------------------
	'【tgf430】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	'--------------------------------------------------
	'【tgf430】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudo(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	Select Case cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode)
	Case SQL_NG
	    '「処理がタイムアウトになりました」
		apintDefault_ErrCd = 99
		Exit Sub
	Case SQL_DATA_NONE
	    '「店舗マスタが登録されていません」
		apintDefault_ErrCd = 2
		Exit Sub
	Case Else
		'SQL_SUCCESS
		If apblnConst_DebugMode Then
			'[L_ﾛｸﾞ]にログデータを登録してみる（パラメータ化クエリ対応版）
			'Call csInsLog_Param(0, xSql, xParameterList, apintMeisai_KigyoListCnt)
		End If
	End Select
		
	'--------------------------------------------------
	' 各リストの存在チェック実行
	'--------------------------------------------------
	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 6
		Exit Sub
	End If

	Set xParameterList = New ParameterList

	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀの値を取得
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [棚卸実施区分]"
	xSql = xSql & ",[締年月]"
	xSql = xSql & ",[配送部門振替店舗制御機能使用ﾌﾗｸﾞ]"
	xSql = xSql & ",[配送部門振替食材制御機能使用ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Jouken(joken_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'棚卸実施区分を取得
		apintTanaoroshiJisshiKbn = CLng(xTempTbl(0,0))
		'締年月の翌月の開始日を取得
        Call csGetGetudoDate(Left(DateAdd("m","1",CStr(xTempTbl(1,0))),7), apintKessanDay, apintGatsudoFlg, apstrZaikoShimeNextYMD , xTempEndDay)
        '配送部門表示制御フラグ取得
        If Not afGetHaisouBumonSeigyoFlg(xParameterList, CLng(xTempTbl(2,0)), CLng(xTempTbl(3,0))) Then
            Exit Sub
        End If
		Set xParameterList = Nothing
    Case SQL_DATA_NONE
		apintDefault_ErrCd = 10
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Sub
    End Select

	'店舗リストの存在チェック0-5(3)  ⇒　上記のapHaisouFurikaeTenpoFlgを使用するため移動
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apHaisouFurikaeTenpoFlg, apLogonTenpoCd, apblnConst_DebugMode) Then
		'error処理(MSG_INF005)'店舗マスタ'
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
End Sub
%>
