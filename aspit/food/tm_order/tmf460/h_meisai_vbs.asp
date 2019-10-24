<!-- h_meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	
Sub asInitialize_Meisai_H()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai_H()
'*  機能概要    : 店舗仕入先営業所設定画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------
	'--表示件数
	apintC_MaxCount = CInt(cfNullToDefault(Trim(CStr(Request.Cookies("C_sel_MaxCount"))), P_CON_MAX_COUNT_DEFAULT))
	'--店舗コード範囲指定
	apintC_Range    = cfNullToDefault(Trim(CStr(Request.Cookies("C_rdoTenpoRange"))), P_CON_TENPORANGE_DEFAULT)
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------	
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'当年当月度を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	'基点日を取得
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'マスタテーブルの登録
	If Not cfCheckSelectBoxMaster_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'営業所リストの存在チェック
	If Not cfIsExistShiiresakiList_Param_3(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, 1, 1, apblnConst_DebugMode) Then
	'If Not cfIsExistEigyoshoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL,aplngLogonKigyoCd,apstrLogonUserId,apintTenpoKbn,apstrKitenDay,1,apblnConst_DebugMode) Then
		apintDefault_ErrCd = 7
		Exit Sub
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'地区リストの存在チェック
	If Not cfIsExistChikuList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 6
		Exit Sub
	End If
	
End Sub
%>
