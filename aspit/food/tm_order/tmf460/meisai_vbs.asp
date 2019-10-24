<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 店舗営業所設定画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------
	'/表示件数
	apintC_MaxCount = CInt(cfNullToDefault(Trim(CStr(Request.Cookies("C_sel_MaxCount"))), P_CON_MAX_COUNT_DEFAULT))
	'/設定状況
	'--(未設定）
	apstrC_None     = cfIif(cfNullToDefault(Trim(CStr(Request.Cookies("C_chk_None"))), "true") = "true", "checked='checked'", "")
	'--(自営業所のみ）
	apstrC_ZiEigyo  = cfIif(cfNullToDefault(Trim(CStr(Request.Cookies("C_chk_ZiEigyo"))), "true") = "true", "checked='checked'", "")
	'--(他営業所のみ）
	apstrC_TaEigyo  = cfIif(cfNullToDefault(Trim(CStr(Request.Cookies("C_chk_TaEigyo"))), "false") = "true", "checked='checked'", "")
	'/表示単位
	apstrC_Tanni    = cfIif(cfNullToDefault(Trim(CStr(Request.Cookies("C_chk_Tanni"))), "false") = "true", "checked='checked'", "")

	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------	
	'基点日を取得
	If Not cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If

	'マスタテーブルの登録
	If Not cfCheckSelectBoxMaster_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonShiiresakiCd, apstrLogonUserId, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, False, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, False, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'営業所リストの存在チェック
	If Not cfIsExistEigyoshoList_Shiiresaki(aplngLogonShiiresakiCd, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If

End Sub
%>
