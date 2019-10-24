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
	
    Dim apstrSessionID			    'SESSIONID
    Dim apintResult				    '処理結果
	
	Dim apstrSysDate                'システム日付
	Dim apstrSysDateTime            'システム日時
    Dim apstrPreSysDate
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call asCheckUseFunction_TSF030()
	
	'操作ログ出力(画面起動)
	Call asPutUserActionLog_Start()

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
		apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	apstrSysDate = Format(cfSetDatetime(), "YYYY/MM/DD")
	apstrSysDateTime = cfSetDatetime()
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
        '表示タイトル設定
        Select Case apintDefault_ShoriMode
	        Case P_CON_SHORI_MODE_MEISAI
		        apstrTitle_Title = "未検品一覧"
        End Select
        If cfEqDeviceType(G_CON_DEVICE_PC) Then
    		apstrTitle_SubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
        End If

		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
			    asInitialize_Meisai()
			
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
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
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
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintKessanDay     = CLng(xTempTbl(0,0))
        rintGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = 1
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
	    apintDefault_ErrCd = 4
    End Select
	Set xParameterList = Nothing
	
End Function

Sub asCheckUseFunction_TSF030()
'*******************************************************************************************************************
'*  関数名      : Sub asCheckUseFunction_TSF030()
'*  版数        : 001
'*  機能概要    : csCheckUseFunctionの修正版(この画面が使用不可なら旧未検品一覧画面に遷移するため)
'*  引数        : なし
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*******************************************************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xResult

	If CLng(Session("ComType")) = 1 Then
		' 対象ﾕｰｻﾞが管理者ならば全ての画面は表示可能
		Exit Sub
	End If

	Set xParameterList = New ParameterList

	' データベースに接続
	If cfConnectDatabase = False Then
		' エラー画面の表示
		Response.Redirect ("../../common/errorselect.asp?errorCd=0")
		Exit Sub
	End If

	xSql = ""
	xSql = xSql & " SELECT * FROM M_ﾒﾆｭｰ定義 "
	xSql = xSql & " WHERE ﾒﾆｭｰID IN ("
	xSql = xSql & "     SELECT ﾒﾆｭｰ番号 FROM M_ﾒﾆｭｰ管理 "
	xSql = xSql & "     WHERE 企業CD = ? "
	xSql = xSql & "       AND ユーザID = ? "
	xSql = xSql & "       AND LinkURL LIKE ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar("%" & apstrLogName & "%", 102)	'LinkURL…Varchar(100)
	xSql = xSql & "     )"
	xSql = xSql & " AND GPID = ? "
	Call xParameterList.AddNumeric(apstrWkComType, 1, 0)		'利用者区分:Numeric(1, 0)
	xSql = xSql & " AND ﾒﾆｭｰID NOT IN ( "
	xSql = xSql & "     SELECT ﾒﾆｭｰID FROM M_未使用PGﾒﾆｭｰ "
	xSql = xSql & "     WHERE 企業CD = ? "
	xSql = xSql & "       AND ユーザID = ? "
	xSql = xSql & "       AND GPID = ? "
	xSql = xSql & "       AND 表示ﾌﾗｸﾞ = 0"
	xSql = xSql & "       AND LinkURL LIKE ?) "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	        'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddNumeric(apstrWkComType, 1, 0)		'利用者区分:Numeric(1, 0)
	Call xParameterList.AddVarchar("%" & apstrLogName & "%", 102)	'LinkURL…Varchar(100)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xResult, "asCheckUseFunction_TSF030(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    Call cfCloseDatabase
    
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        ' 該当ﾕｰｻﾞは対象画面の使用が認められていない 
        ' 旧未検品一覧へ遷移
        Response.Redirect ("../../gs/gsf030/default.asp")
    Case Else
        'SQL_NG
        ' エラー画面の表示
        Response.Redirect ("../../common/errorselect.asp?errorCd=0")
    End Select

End Sub

%>
