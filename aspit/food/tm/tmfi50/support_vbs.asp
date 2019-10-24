<!-- support_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintDisplayCount_Support			'表示件数
		

    'STEP4
    '【実績】
	Dim apintCodeMethod_Support	            'コード(指定条件)

	
	'■変数宣言
    Dim apintShoriMode
    Dim aplngTenpoCd

	
Sub asInitialize_Support()
'************************************************************************
'*  関数名      : Sub asInitialize_Support()
'*  機能概要    : パターン設定画面の初期処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	
	apintCodeMethod_Support	= G_CON_SHITEI_METHOD_VALUE
    apintDisplayCount_Support			= P_CON_MAX_COUNT_DEFAULT	
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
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
	
	
	'店舗リストの存在チェック
	If Not afIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If	
	
	'店舗ログイン時はログイン店舗CDをセット
	If (apstrWkComType = CON_TENPO) Then
	    aplngTenpoCd = cfTryCLng(Trim(Session("wk_BrcCD")), 0)
	Else
	    aplngTenpoCd = 0
	End If

	
End Sub


%>
