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
	
	Dim apstrStartUpDateTime		'画面起動時の現在日時
	Dim apintMeisai_DenpyouBangou   '検索画面から引き継いだ伝票番号

	Dim apintTanaoroshiJisshiKbn	'M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分
	Dim apstrZaikoShimeNextYMD		'在庫締年月の翌月開始日
	Dim apintLogonTenpoCd
	Dim apintTenpoIndex                 '店舗コード表示順
	Dim apintMotoTenpoIndex				'振替元店舗コード表示順
	Dim apintSakiTenpoIndex			    '振替先店舗コード表示順
	Dim apintResult
	Dim apstrMessage
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.2  No.15_068 配送部門の振替伝票制御 新規作成(ソースチェック結果反映) by 江崎
'************************************************************************
	Dim xShime
	Dim xFlg
	Dim xMonth
	Dim xStartDay
	Dim xEndDay
	Dim xDate
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Err.Raise 9999, , "Session Timeout"
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	' ログイン店舗のインデックス取得
	'apintLogonTenpoCd = cfGetLogonTenpoIndex()
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	
	'-- 画面起動時の現在日時をセット
	apstrStartUpDateTime = cfSetDatetime()
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
	
	'--------------------------------------------------
	' 初期処理実行
	'--------------------------------------------------
    'hidPhase: 1の場合「登録/更新画面」を表示
    '          0の場合「検索条件設定画面」を表示
    '          2の場合「検索条件設定画面（最後に検索した状態へもどる）」を表示
    if ISNULL(Request("hidPhase")) = true or Request("hidPhase") = "" then
        apintDefault_ShoriMode = 0
    else
        apintDefault_ShoriMode = Int(Trim(CStr(Request("hidPhase"))))
    end if
    apintMeisai_DenpyouBangou = 0
    
    If apintDefault_ShoriMode = 1 Then
        If Trim(CStr(Request("hidDenpyouBangou"))) <> "" Then
	        apintMeisai_DenpyouBangou = Int(Trim(CStr(Request("hidDenpyouBangou"))))
        End If
    End If
	
	Call afGetTenpoIndex()          '取得した店舗コードをIndexに変換

	Call afGetMotoSakiTenpoIndex(1) '取得した振替元店舗コードをIndexに変換

	Call afGetMotoSakiTenpoIndex(2) '取得した振替先店舗コードをIndexに変換

	'--------------------------------------------------
	' 処理モードによって行う処理を制御
	'--------------------------------------------------
	Select Case apintDefault_ShoriMode
		Case P_CON_SHORI_MODE_MEISAI
			'明細検索・表示画面の表示前処理を実行
			asInitialize_Meisai()
		Case P_CON_SHORI_MODE_JOUKEN, P_CON_SHORI_MODE_RETURN
			'パターン設定画面の表示前処理を実行
			asInitialize_Jouken()
		'※処理モードが増えた場合はCase句を増やしてください
		'※処理モードが減った場合はCase句を減らしてください
		'※処理モードが１つでも、Select判定は残してください
	End Select
		
	'DB接続解除
	Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
	
End Sub


Function afGetKessanDayGatsudo(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudo
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	
	afGetKessanDayGatsudo = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudo(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afGetKessanDayGatsudo = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select

	Set xParameterList = Nothing
	
End Function


Function afGetTenpoIndex()
'************************************************************************
'*  関数名      : Function afGetTenpoIndex
'*  機能概要    : 店舗Indexを取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	Dim xTenpoCd
	Dim xIdx
	
	afGetTenpoIndex = False
	
    xTenpoCd = CLng(Trim(Session("wk_BrcCd")))
    

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " 表示順 "
	xSql = xSql & " FROM MT_店舗選択表示 "
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
	xSql = xSql & " AND 表示店舗CD = ? "
	Call xParameterList.AddNumeric(xTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoIndex(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apintTenpoIndex = CLng(xTempTbl(0,0))
		Set xParameterList = Nothing
	    afGetTenpoIndex = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetMotoSakiTenpoIndex(vMode)
'************************************************************************
'*  関数名      : Function afGetMotoSakiTenpoIndex
'*  機能概要    : 振替元先店舗Indexを取得
'*  引数        : vMode: 1:振替元 2:振替先
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	Dim xTenpoCd
	Dim xIdx
	
	afGetMotoSakiTenpoIndex = False
	
	If vMode = 1 Then
		xTenpoCd = cfRequestToCLng("MotoTenpo",0)
    Else
    	xTenpoCd = cfRequestToCLng("SakiTenpo",0)
    End If

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & " 表示順 "
	xSql = xSql & " FROM MT_店舗選択表示 "
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
	xSql = xSql & " AND 表示店舗CD = ? "
	Call xParameterList.AddNumeric(xTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetMotoSakiTenpoIndex(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If vMode = 1 Then
    		apintMotoTenpoIndex = CLng(xTempTbl(0,0))
        Else
            apintSakiTenpoIndex = CLng(xTempTbl(0,0))
        End If
		Set xParameterList = Nothing
		afGetMotoSakiTenpoIndex = True
    Case SQL_DATA_NONE
		If vMode = 1 Then
			apintMotoTenpoIndex = 0
		Else
			apintSakiTenpoIndex = 0
		End If
        afGetMotoSakiTenpoIndex = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetHaisouBumonSeigyoFlg(ByVal vParameterList, vHaisouFurikaeTenpoFlg, vHaisouFurikaeShokuzaiFlg)
'************************************************************************
'*  関数名      : Function afExistData_ZaikoTaishoTenpoBumon
'*  機能概要    : G_在庫照会対象店舗部門Fの存在チェック、
'*              : 配送部門振替店舗制御機能使用フラグ/配送部門振替食材制御機能使用フラグのセット
'*  引数        : ByVal vParameterList            : ParameterListオブジェクト(IN)
'*              : ByVal vHaisouFurikaeTenpoFlg    : 配送部門振替店舗制御機能使用フラグ(IN)
'*              : ByVal vHaisouFurikaeShokuzaiFlg : 配送部門振替食材制御機能使用フラグ(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.3.2  No.15_068 配送部門の振替伝票制御 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
    Dim xLogonTenpoKbn
	
	afGetHaisouBumonSeigyoFlg = False

	'配送部門表示制御フラグ初期化
    apHaisouFurikaeTenpoFlg       = 0
    apHaisouFurikaeShokuzaiFlg    = 0

    'ログオン店舗の店舗区分を取得
    vParameterList.Clear()
    If apstrComType = CON_TENPO Then
	    xSql = ""
	    xSql = xSql & "SELECT"
	    xSql = xSql & " [店舗区分]"
	    xSql = xSql & " FROM [M_店舗]"
	    xSql = xSql & " WHERE [企業CD] = ?"
    	Call vParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	    xSql = xSql & "   AND [店舗CD] = ?"
    	Call vParameterList.AddNumeric(apLogonTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

        xResultCode = cfSelectFirstData_CPT(xSql, vParameterList, xLogonTenpoKbn, "afExistData_ZaikoTaishoTenpoBumon(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
			    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            End If
		    Set vParameterList = Nothing
		    Exit Function
        End Select
    End If

    '配送部門表示制御フラグを取得　※店舗ログオン かつ ログオン店舗の店舗区分が配送部門の場合のみ 0-5(4)
    If apstrComType = CON_TENPO And xLogonTenpoKbn = "2" Then

        apHaisouFurikaeShokuzaiFlg    = CLng(vHaisouFurikaeShokuzaiFlg)     '配送部門振替食材制御フラグはG_在庫照会対象店舗部門Fのデータ有無に関係ないためセット

        'G_在庫照会対象店舗部門F存在チェック
        vParameterList.Clear()
	    xSql = ""
	    xSql = xSql & "SELECT"
	    xSql = xSql & " [企業CD]"
	    xSql = xSql & " FROM [G_在庫照会対象店舗部門F]"
	    xSql = xSql & " WHERE [基準企業CD] = ?"
	    Call vParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	    xSql = xSql & "   AND [基準店舗CD] = ?"
	    Call vParameterList.AddNumeric(apLogonTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)

        xResultCode = cfIsExistData_CPT(xSql, vParameterList, "afExistData_ZaikoTaishoTenpoBumon(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            apHaisouFurikaeTenpoFlg       = CLng(vHaisouFurikaeTenpoFlg)         '配送部門振替店舗制御フラグ
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
			    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            End If
		    Set vParameterList = Nothing
		    Exit Function
        End Select
    End If

	afGetHaisouBumonSeigyoFlg = True
	
End Function
%>


