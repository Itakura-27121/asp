<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'処理モード
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
	
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	
	'--------------------------------------------------
	'処理モードを２のみで行う
	'--------------------------------------------------
	apintDefault_ShoriMode = 2
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
	    
	    '############### 追加(大分類・中分類用)
	    '決算日＆月度ﾌﾗｸﾞを取得
	    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		    apintDefault_ErrCd = 1
		    Exit Sub
	    End If
    	
	    '月度開始日を取得
	    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
		
		
		'表示タイトル設定
        Select Case apintDefault_ShoriMode
            'Case P_CON_SHORI_MODE_MEISAI
            '    apstrTitle = "プロトタイプ（明細）"
            Case P_CON_SHORI_MODE_PATTERN
                apstrTitle = "食材登録ルールマスタ"
            'Case P_CON_SHORI_MODE_SAMPLE
            '    apstrTitle = "プロトタイプ（サンプル）"
        End Select
		'サブタイトル
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function
%>
