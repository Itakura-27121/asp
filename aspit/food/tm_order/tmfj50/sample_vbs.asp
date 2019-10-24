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
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'営業所リストの存在チェック
	If Not cfIsExistEigyoshoList_Shiiresaki(aplngLogonShiiresakiCd, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "営業所リスト", apblnConst_DebugMode)
	End If
	
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit sub
	End If
	
	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'業態発注分類リストの存在チェック
	If Not cfIsExistHacchuBunruiGyotaiList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "業態発注分類リスト", apblnConst_DebugMode)
	End If
	
	'店舗発注分類リストの存在チェック
	If Not cfIsExistHacchuBunruiTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "店舗発注分類リスト", apblnConst_DebugMode)
	End If
	
	'食材大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "食材大分類リスト", apblnConst_DebugMode)
	End If
	
	'食材中分類リストの存在チェック
	If Not cfIsExistShokuzaiChuBunruiList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "食材中分類リスト", apblnConst_DebugMode)
	End If
	
End Sub
%>
