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
	
	Dim apblnUseSoftMerit           '[ｿﾌﾒﾘ使用ﾌﾗｸﾞ]
    Dim apblnDisplayUseDate         '[使用日表示ﾌﾗｸﾞ]
    Dim apblnItemSoftMerit          '[ソフメリ項目有無]
	Dim apTeikyoTimeDBResult        '提供時間リスト用のDBResult
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
	agblnDebugMode = apblnConst_DebugMode
	agstrLogName = apstrLogName
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'表示タイトル設定
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI,P_CON_SHORI_MODE_BACK_TO_SELECT,P_CON_SHORI_MODE_DOWNLOAD
				apstrTitle = "仕入実績ダウンロード"
				apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
			Case P_CON_SHORI_MODE_PATTERN
				apstrTitle = "仕入実績ダウンロードパターン設定" & apstrTitleLabel
						apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
			Case P_CON_SHORI_MODE_CONVERT
				apstrTitle = "仕入実績ダウンロード変換表設定"
						apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
			
		End Select

		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			Case P_CON_SHORI_MODE_PATTERN
				'パターン設定画面の表示前処理を実行
				asInitialize_Pattern()
			Case P_CON_SHORI_MODE_CONVERT
				'変換表設定画面の表示前処理を実行
				asInitialize_Convert()
			Case P_CON_SHORI_MODE_DOWNLOAD
				'ダウンロード明細の表示前処理を実行
				asInitialize_Download()
			Case P_CON_SHORI_MODE_BACK_TO_SELECT
				asInitialize_BackToSelect()

					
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

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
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
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afGetUseSoftMerit(ByRef rblnUseSoftMerit)
'************************************************************************
'*  関数名      : Function afGetUseSoftMerit
'*  機能概要    : [ｿﾌﾒﾘ使用ﾌﾗｸﾞ]の取得
'*  引数        : ByRef rblnUseSoftMerit : [ｿﾌﾒﾘ使用ﾌﾗｸﾞ](OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetUseSoftMerit = False
    
    Set xParameterList = New ParameterList
    'SQL文(使用可否判定)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ｿﾌﾒﾘ使用ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetUseSoftMerit(default_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) = 1 Then
            rblnUseSoftMerit = True
        Else
            rblnUseSoftMerit = False
        End If
        afGetUseSoftMerit = True
    Case SQL_DATA_NONE
        rblnUseSoftMerit = False
        afGetUseSoftMerit = True
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetDisplayUseDate(ByVal vintPatternCd, ByRef rblnDisplayUseDate)
'************************************************************************
'*  関数名      : Function afGetDisplayUseDate
'*  機能概要    : [使用日表示ﾌﾗｸﾞ]の取得
'*  引数        : ByVal vintPatternCd : [ﾊﾟﾀｰﾝCD](IN)
'*              : ByRef rblnDisplayUseDate : [使用日表示ﾌﾗｸﾞ](OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetDisplayUseDate = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [使用日表示ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ﾊﾟﾀｰﾝCD] = ?"
    Call xParameterList.AddNumeric(vintPatternCd, 5, 0) 'ﾊﾟﾀｰﾝCD
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetDisplayUseDate(default_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) = 1 Then
            rblnDisplayUseDate = True
        Else
            rblnDisplayUseDate = False
        End If
        afGetDisplayUseDate = True
    Case SQL_DATA_NONE
        rblnDisplayUseDate = False
        afGetDisplayUseDate = True
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetItemSoftMerit(ByVal vintPatternCd, ByRef rblnItemSoftMerit)
'************************************************************************
'*  関数名      : Function afGetItemSoftMerit
'*  機能概要    : [ソフメリ項目有無]の取得
'*  引数        : ByVal vintPatternCd : [ﾊﾟﾀｰﾝCD](IN)
'*              : ByRef rblnItemSoftMerit : [ソフメリ項目有無](0:ソフメリ項目無, 1:ソフメリ項目有)(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetItemSoftMerit = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ソフメリ項目有無]"
    xSql = xSql & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ﾊﾟﾀｰﾝCD] = ?"
    Call xParameterList.AddNumeric(vintPatternCd, 5, 0) 'ﾊﾟﾀｰﾝCD
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetItemSoftMerit(default_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnItemSoftMerit = CLng(xDBResult.FirstData)
        afGetItemSoftMerit = True
    Case SQL_DATA_NONE
        rblnItemSoftMerit = 0
        afGetItemSoftMerit = True
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetTeikyoTimeList(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afGetTeikyoTimeList
'*  機能概要    : 提供時間リストの取得
'*  引数        : ByRef rDBResult : 提供時間リスト用のDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.6.15   No.16_007 ホンダ開発(#208) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetTeikyoTimeList = False
    
    Set xParameterList = New ParameterList
    'SQL文(提供時間リストの取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [提供時間CD]"
    xSql = xSql & ",[提供時間名称]"
    xSql = xSql & " FROM [MNT_提供時間] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] IN (0, ?)"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD] DESC"
    xSql = xSql & ",[提供時間CD]"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTeikyoTimeList(default_vbs.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS, SQL_DATA_NONE
        afGetTeikyoTimeList = True
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function
%>
