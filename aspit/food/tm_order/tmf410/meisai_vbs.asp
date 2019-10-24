<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'【prototype】前画面からの引継値を取得
	'--------------------------------------------------
	'◆検索条件・クッキー値取得
	'--表示件数
	apintMaxCount     = cfTryCInt(Trim(CStr(Request("sel_MaxCount"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultMaxCount"))), 15))
	'--発注分類設定単位
	apintDefaultHBTanni   = cfTryCInt(Trim(CStr(Request("rdoHacchuBunruiTanni"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultHacchuBunruiTanni"))), 0))
	'--使用期間	
	apintUseEnd       = cfTryCInt(Trim(CStr(Request("chkUse_End"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultShiyouKikan_End"))), 0))
	apintUseNow       = cfTryCInt(Trim(CStr(Request("chkUse_Now"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultShiyouKikan_Now"))), 1))
	apintUseBefore    = cfTryCInt(Trim(CStr(Request("chkUse_Before"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultShiyouKikan_Before"))), 0))
	'--使用業務区分
	apintUseZaikoHacchu  = cfTryCInt(Trim(CStr(Request("chkUse_ZaikoHacchu"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultGyomuKbn_ZaikoHacchu"))), 1))
	apintUseHacchuOnly   = cfTryCInt(Trim(CStr(Request("chkUse_HacchuOnly"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultGyomuKbn_HacchuOnly"))), 1))
	apintUseZaikoOnly    = cfTryCInt(Trim(CStr(Request("chkUse_ZaikoOnly"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultGyomuKbn_ZaikoOnly"))), 1))
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_KESSAN_FAILED
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_TENPO_NONE
		Exit Sub
	End If
	
	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_GYOTAI_NONE
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_TENPO_NONE
		Exit Sub
	End If
	
	
End Sub
%>
