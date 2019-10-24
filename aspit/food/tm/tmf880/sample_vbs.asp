<!-- sample_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	

Sub asInitialize_Sample()
'************************************************************************
'*  関数名      : Function asInitialize_Sample()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	'【tmf880】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	'--------------------------------------------------
	'【tmf880】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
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
	
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit sub
	End If
	
	'地区リストの存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 5
		Exit Sub
	End If
	
	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'店舗発注分類リストの存在チェック
	If Not cfIsExistHacchuBunruiTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "店舗発注分類リスト", apblnConst_DebugMode)
	End If
	
	'業態発注分類リストの存在チェック
	If Not cfIsExistHacchuBunruiGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "業態発注分類リスト", apblnConst_DebugMode)
	End If
	
	'メニューグループリストの存在チェック
	If Not cfIsExistMenuGroupList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "メニューグループリスト", apblnConst_DebugMode)
	End If
	
	'メニュー部門リストの存在チェック
	If Not cfIsExistMenuBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "メニュー部門リスト", apblnConst_DebugMode)
	End If
	
	'メニュー分類１リストの存在チェック
	If Not cfIsExistMenuBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, 1, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "メニュー分類１リスト", apblnConst_DebugMode)
	End If
	
	'メニュー分類２リストの存在チェック
	If Not cfIsExistMenuBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, 2, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "メニュー分類２リスト", apblnConst_DebugMode)
	End If
	
	'部門リストの存在チェック
	If Not cfIsExistBumonList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "部門リストなし", apblnConst_DebugMode)
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'食材大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "食材大分類リスト", apblnConst_DebugMode)
	End If
	
	'食材中分類リストの存在チェック
	If Not cfIsExistShokuzaiChuBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "食材中分類リスト", apblnConst_DebugMode)
	End If
	
	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "科目リストなし", apblnConst_DebugMode)
	End If
	
End Sub
%>
