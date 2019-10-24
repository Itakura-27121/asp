<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim apintPattern_MaxCount			'データ表示件数
	Dim aplngPattern_RcdNumber			'データレコード位置

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'【tmfj00】前画面からの引継値を取得
	'--------------------------------------------------
	'表示件数
	apintPattern_MaxCount	= cfRequestToCInt("selMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngPattern_RcdNumber	= 0
	
	'--------------------------------------------------
	'【tmfj00】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, xstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'大分類
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, xstrKitenDay, apblnConst_DebugMode) Then
		'大分類リストが存在しません
		apintDefault_ErrCd = 3
		Exit Sub
	End If		
	
	
	'中分類
	If Not cfIsExistShokuzaiChuBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, xstrKitenDay, apblnConst_DebugMode) Then
		'中分類リストが存在しません
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, xstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 5
		Exit Sub
	End If
	
	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, xstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM	, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 7
		Exit Sub
	End If
	
End Sub
%>
