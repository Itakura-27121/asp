<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'*  　　　　    : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
	Dim xTenpoIndex
	'--------------------------------------------------
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 6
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
		apintDefault_ErrCd = 7
		Exit Sub
	End If
	
	'店舗or配送ログイン時には、閉店店舗では無いかのチェックも入れる
	If( apstrComType = CON_TENPO )Then
		xTenpoIndex = cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngLogonTenpoCd, apstrLogonUserId, false)
		Select Case cfJudgeHeitenTenpo(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, 2, apstrKitenDay, aplngLogonKigyoCd, xTenpoIndex, false)
		Case SQL_NG , SQL_DATA_NONE
			apintDefault_ErrCd = 9
			Exit Sub
		Case Else
			'SQL_SUCCESS
		End Select
	End If
	
	'部署リストチェック
	If Not cfIsExistBushoList_Param(apintFcMode,aplngLogonKigyoCd,apstrLogonUserId,apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 10
		Exit Sub
	End If

    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode, apblnOnlyKigyoBusho) Then
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    'M_勤怠基本.部署管理単位が店舗単位の場合、店舗部署マスタ存在チェック
    If Not cfIsExistTenpoBushoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonTenpoCd, False) Then 
        '店舗部署マスタに必要なデータが存在しませんでした
        apintDefault_ErrCd = 11
        Exit Sub
    End If

End Sub
%>
