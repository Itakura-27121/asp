<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 18.11.9 取引仕入先が設定されていない場合も受信設定できるよう修正 by 末永
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 18.11.9 取引仕入先が設定されていない場合も受信設定できるよう修正 by 末永
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apdateUpdateDateFrom        = ""
    apdateUpdateDateTo          = cfFormatDateYMD(Now)
    apdateRangeDateFrom         = cfFormatDateYMD(Now)
    apintRangeDateDays          = cfGetDaysInMonth(Now) 'システム日の月末日付'
    apintDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    If apstrWkComType = CON_SIIRE Then    

		'企業リストの存在チェック
		If Not afIsExistKigyoList_Shiiresaki(0, 0, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
			apintErrorCode = 101
			Exit sub
		End If
		'店舗リストの存在チェック
		If Not cfIsExistTenpoList_Shiiresaki(0, 0, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
			apintErrorCode = 102
			Exit Sub
		End If
    
    Else
		'決算日＆月度ﾌﾗｸﾞを取得
		If Not(afGetKessanDayGatsudoFlg(0, apintKessanDay, apintGatsudoFlg)) Then
			apintErrorCode = 101
			Exit Sub
		End If
    
		'月度開始日を取得
		Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
		Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)

		'売上基本マスタの存在チェック
		If Not afIsExist_UriageKihon() Then
			apintErrorCode = G_CON_RESULT_CODE_NG
			Exit Sub
		End If

	End If
	
    '検索実行可能な受信内容を取得
    If Not afGetJusinNaiyo(apstrWkComType) Then
		apintErrorCode = 105
		Exit Sub
    End If
End Sub


%>
