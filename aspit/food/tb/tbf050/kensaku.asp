<!-- kensaku.asp-->
<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 14.5.22 勤怠日付切替対応 by 高木
'*                : Rev 15.6.8  未来日の登録対応（エンターキー制御） by 高木
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.9.1   【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*	              : Rev 17.8.17   No17-043 エラーデータ検索時の対象期間項目修正 by 松尾
'*	              : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'************************************************************************
%>

<%
'* 変数宣言 *
Dim apstrKessanD		    '決算日
Dim apstrGetudoFlg		    '月度ﾌﾗｸﾞ
Dim apstrDefaultDay         '本日度
Dim apstrDefaultMonth	    '初期表示年月(YYYYMM)
Dim apstrKitenDate		    '基点日
Dim apint_InitGatsudoY      '初期選択年(月度)
Dim apint_InitGatsudoM      '初期選択月(月度)
Dim apint_InitDayY          '初期選択年(日)：本日度
Dim apint_InitDayM          '初期選択月(日)：本日度
Dim apint_InitDayD          '初期選択日(日)：本日度
Dim apint_InitYDayY         '初期選択年(日)：本日度-1日
Dim apint_InitYDayM         '初期選択月(日)：本日度-1日
Dim apint_InitYDayD         '初期選択日(日)：本日度-1日
Dim apintTenpoDispFlg       '店舗確認ﾎﾞﾀﾝ表示ﾌﾗｸﾞ
%>

<%
Sub afKensakuMain()
'************************************************************************
'*  関数名      : Sub afKensakuMain()
'*  機能概要    : 検索部ﾃﾞｰﾀ取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.7 新規作成 by 西野
'*              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】店舗ログオン時のエラー改善 by 吉村
'************************************************************************
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintMsgCd=99
		Exit Sub
	End If
	
	'ﾘﾝｸ押下時であれば、検索条件を再ｾｯﾄ
	If apintLink = "1" Then
		If Not afSetKensakuData() Then
			Exit Sub
		End If
	Else
        If apintRiyosyaKbn = CON_TENPO Then
            aplngTenpoIndex = cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngLogonTenpoCd, apstrLogonUserId, False)
        End If
	End If
	
	'日付取得
	If Not afGetHiduke() Then Exit Sub
	
	'基点日取得
	If cfGetKijunbi(aplngLogonKigyoCd,apstrKitenDate,False) = SQL_NG Then
		Call csOutputLogTxt(err.number, "afKensakuMain(kensaku.asp):" & err.Description & "【基点日取得(cfGetKijunbi)】", "Error",SESSION("PROCID"))
		apintMsgCd = 99
		Exit Sub
	End If
	
	'店舗ﾃﾞｰﾀの登録
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		Call csOutputLogTxt(err.number, "afKensakuMain(kensaku.asp):" & err.Description & "【店舗ﾃﾞｰﾀの登録(cfCheckSelectBoxMaster)】", "Error",SESSION("PROCID"))	
		apintErrCd = 3
		Exit Sub
	End If
	
	'企業ﾘｽﾄの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, False) Then
		Call csOutputLogTxt(err.number, "afKensakuMain(kensaku.asp):" & err.Description & "【企業ﾘｽﾄ(cfIsExsistKigyoList)】", "Error",SESSION("PROCID"))
		apintMsgCd=2
		Exit Sub
	End If
	
	'店舗ﾘｽﾄの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, False) Then
		Call csOutputLogTxt(err.number, "afKensakuMain(kensaku.asp):" & err.Description & "【店舗ﾘｽﾄ(cfIsExsistTenpoList)】", "Error",SESSION("PROCID"))
		apintMsgCd=3
		Exit Sub
	End If
	
	'部署ﾘｽﾄの存在ﾁｪｯｸ
	If Not cfIsExistBushoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate, False) Then
		apintMsgCd=4
		Exit sub
	End If

    '部署管理単位が企業単位のみ/店舗単位が含まれるかのﾁｪｯｸ
    If Not cfIsOnlyKigyoBusho(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDate,  False, apblnOnlyKigyoBusho) Then
		apintMsgCd=MSG_ERR001
		Exit sub
    End If
	
	If Not afGetTenpoCommand() Then
		Exit sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'結果表示
	Call asMakeHtml_Kensaku

End Sub

Function afSetKensakuData()
'************************************************************************
'*  関数名　　　  : Function asSetKensakuData()
'*  機能概要　　  : 明細画面のﾘﾝｸ押下時の検索であれば、検索条件を再ｾｯﾄ
'*  引数　　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoCd
Dim xLinkKigyoCD
Dim xLinkSyainKbn
Dim xLinkYMD
Dim xResultCode

    afSetKensakuData = False
    
    xLinkYMD = Trim(CStr(Request("hidLinkYMD")))
    
    '**年月日検索の場合(社員の所属店舗Index/検索年月日/社員CD="")**
    If apintrdoKensaku = "0" Then

		xTenpoCd = Trim(CStr(Request("hidTenpo")))
		aplngTenpoIndex = cfGetSelTenpoIndex(apintFcMode, aplngLogonKigyoCd, xTenpoCd, apstrLogonUserId, aplngKigyoCd, False)
		apstrKensakuYMD = xLinkYMD
		aplngSyainCd = ""
	
	Else
	'**従業員検索の場合(ﾘﾝｸ押下した年月日の月度)**
		xLinkKigyoCD  = Trim(CStr(Request("hidLinkKigyoCD")))
		xLinkSyainKbn = Trim(CStr(Request("hidLinkSyainKbn")))

		xSql = ""
		xSql = xSql & " SELECT  "
		If xLinkSyainKbn = "社" Then
		xSql = xSql & " 	締日,月度ﾌﾗｸﾞ "
		Else
		xSql = xSql & " 	締日PA,月度ﾌﾗｸﾞPA "
		End If
		xSql = xSql & "   FROM M_勤怠基本 WITH(NOLOCK)"
		xSql = xSql & "  WHERE 企業CD = " & xLinkKigyoCD
		
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afSetKensakuData(kensaku.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			Case SQL_DATA_NONE
				apintMsgCd=1
				Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Exit Function
		End Select
		
		'検索月度取得
		Call csGetGetudo(xLinkYMD,xData(0,0),xData(1,0),apstrKensakuYMD)
		
    End If
    
    afSetKensakuData = True

End Function

Function afGetHiduke()
'************************************************************************
'*  関数名　　　  : Function afGetHiduke()
'*  機能概要　　  : 日付取得処理
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*          　　  : Rev 12.9.3  画面遷移・検索条件：エラーデータ対応 by 西野
'*                : Rev 14.5.22 勤怠日付切替対応 by 高木
'*      　        : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*	              : Rev 17.8.17   No17-043 エラーデータ検索時も日付Toの値を更新するよう修正 by 松尾
'************************************************************************
Dim xSql 
Dim xData()
Dim xCnt
Dim xSystemDate
Dim xKigyoCd
Dim xSystemDate2
Dim xFcTenpoFlg
Dim xResultCode
	
	afGetHiduke = False
	
	'ｼﾞｰﾛｸﾞｲﾝ時は取得する勤怠基本ﾏｽﾀの企業CDを取得
	'ｼﾞｰ企業が勤怠基本が無い または FC店舗設定をみない場合、参照する企業設定を取得する
	If 	CLng(Right(Session("PROCID"),1)) = 1 Then
		xSql = ""
		xSql = xSql & " SELECT  "
		xSql = xSql & " 	M_店舗.企業CD "
		xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"
		'==店舗詳細===============================================================
		xSql = xSql & " 	LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
		xSql = xSql & " 	       ON M_店舗.企業CD = M_店舗詳細.企業CD  "
		xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		'==企業修正===============================================================
		xSql = xSql & " 	LEFT JOIN M_企業修正 WITH(NOLOCK)"
		xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD "
		'==FC企業修正=============================================================
		xSql = xSql & " 	LEFT JOIN ( "
		xSql = xSql & " 	           SELECT 企業CD,FC店舗設定 "
		xSql = xSql & " 	             FROM M_企業修正 WITH(NOLOCK)"
		xSql = xSql & " 	            WHERE 企業CD =" & CLng(Trim(CStr(Session("wk_ComCD"))))
		xSql = xSql & " 	          )FC企業修正 "
		xSql = xSql & "            ON M_店舗.FCｵｰﾅｰ企業CD = FC企業修正.企業CD "
		'==WHERE句================================================================
		xSql = xSql & " WHERE "
		xSql = xSql & "       M_店舗.企業CD <> " & CLng(Trim(CStr(Session("wk_ComCD"))))
		xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
		xSql = xSql & "   AND (FC企業修正.FC店舗設定 = 0 OR FC企業修正.FC店舗設定 IS NULL) "
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'  "
		xSql = xSql & "        THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " 	   ELSE '9999/99/99' END)>= '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & " ORDER BY M_店舗.企業CD "

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetHiduke(kensaku.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
		Case SQL_SUCCESS
			xKigyoCd = xData(0,0)
        Case SQL_DATA_NONE
			xKigyoCd = aplngLogonKigyoCd
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Exit Function
		End Select
	Else
		If Not afGetFCExistKintaiKihon(xFcTenpoFlg) Then
			Exit Function
		Else
			If Clng(xFcTenpoFlg) = 0 Then
				xKigyoCd = aplngLogonKigyoCd
			Else
				xKigyoCd = Clng(xFcTenpoFlg)
			End If
		End If
	End If
		
	xSql = ""
	xSql = xSql & " SELECT 締日, "
	xSql = xSql & "        日付切替時刻, "
	xSql = xSql & "        月度ﾌﾗｸﾞ, "
	xSql = xSql & "        日付切替区分 "	'-- Rev 14.5.22 勤怠日付切替対応 add 高木
	xSql = xSql & "   FROM M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & "  WHERE 企業CD = " & xKigyoCd
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetHiduke(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		Case SQL_DATA_NONE
			apintMsgCd=1
			Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select

'▼ Rev 14.5.22 勤怠日付切替対応 add 高木
	'■本日日付を取得（※日付切替区分対応） 

''	xSystemDate = cfSetDatetime
	xSystemDate2 = cfSetDatetime

    If xData(1,0) = "00:00" Then
        xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
    Else        
        If xData(3,0) = "0" Then
            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
                xSystemDate = Format(DateAdd("d", -1, xSystemDate2),"YYYY/MM/DD")
            Else                
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            End If            
        Else
            If Format(xSystemDate2,"HH:NN") < xData(1,0) Then
                xSystemDate = Format(xSystemDate2,"YYYY/MM/DD")
            Else
                xSystemDate = Format(DateAdd("d", 1, xSystemDate2),"YYYY/MM/DD")
            End If            
        End If    
    End If

''	Call csGetTodayDate(xSystemDate2,xData(1,0),apstrDefaultDay)			        '当日度取得
	apstrDefaultDay=xSystemDate

'▲ Rev 14.5.22 add 高木

	Call csGetGetudo(apstrDefaultDay,xData(0,0),xData(2,0),apstrDefaultMonth)	'月度取得
	
	'年月日初期値
	apint_InitGatsudoY  = cLng(trim(left(apstrDefaultMonth,4)))
	apint_InitGatsudoM  = cLng(trim(right(apstrDefaultMonth,2)))
	apint_InitDayY      = cLng(trim(left(apstrDefaultDay,4)))
	apint_InitDayM      = cLng(trim(mid(apstrDefaultDay,6,2)))
	apint_InitDayD      = cLng(trim(right(apstrDefaultDay,2)))
	apint_InitYDayY     = cLng(trim(left(DateAdd("d",-1,apstrDefaultDay),4)))
	apint_InitYDayM     = cLng(trim(mid(DateAdd("d",-1,apstrDefaultDay),6,2)))
	apint_InitYDayD     = cLng(trim(right(DateAdd("d",-1,apstrDefaultDay),2)))
	
	'ﾎﾟｰﾀﾙTOPからの遷移時、検索日付をセット
	If apintBack = "1" And apstrKensakuYMD = "" Then
		apstrKensakuYMD = DateAdd("m", -1 * P_CON_ERROR_DATA_GET_MONTH, apstrDefaultDay)
        apstrKensakuYMD_To = DateAdd("d", -1, apstrDefaultDay)
	End If
	
	'検索結果があれば検索結果を初期表示
	If apstrKensakuYMD <> "" Then 
		apstrKensakuY    = cLng(trim(left(apstrKensakuYMD,4)))
		apstrKensakuM    = cLng(trim(mid(apstrKensakuYMD,6,2)))
		If apintrdoKensaku = 0 Or apintrdoKensaku = 3 Or apintrdoKensaku = 4 Then
		apstrKensakuD    = cLng(trim(mid(apstrKensakuYMD,9,2)))
		End If
        If apintrdoKensaku = 3 Or apintrdoKensaku = 4 Then
		    apstrKensakuY_To = cLng(trim(left(apstrKensakuYMD_To,4)))
		    apstrKensakuM_To = cLng(trim(mid(apstrKensakuYMD_To,6,2)))
		    apstrKensakuD_To = cLng(trim(mid(apstrKensakuYMD_To,9,2)))
        End If
	Else
	'検索結果がなければ初期値をセット
		apstrKensakuY   = cLng(trim(left(apstrDefaultDay,4)))
		apstrKensakuM   = cLng(trim(mid(apstrDefaultDay,6,2)))
		If apintrdoKensaku = 0 Then
		apstrKensakuD   = cLng(trim(mid(apstrDefaultDay,9,2)))
		End If
        If apintrdoKensaku = 3 Or apintrdoKensaku = 4 Then
		    apstrKensakuY_To = cLng(trim(left(apstrDefaultDay,4)))
		    apstrKensakuM_To = cLng(trim(mid(apstrDefaultDay,6,2)))
		    apstrKensakuD_To = cLng(trim(mid(apstrDefaultDay,9,2)))
        End If
	End If

	afGetHiduke = True
			
End Function

Function afGetTenpoCommand()
'************************************************************************
'*  関数名　　　  : Function afGetTenpoCommand()
'*  機能概要　　  : 店舗確認ﾎﾞﾀﾝ表示対象判定処理
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.2.2 新規作成 by 西野
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode
	
	afGetTenpoCommand= False
	apintTenpoDispFlg = 0
	
	If 	CLng(Right(Session("PROCID"),1)) = 0 Then
		
		xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & "     勤怠確認区分 "
		xSql = xSql & " FROM ( "
		'===対象店舗===================================================
		xSql = xSql & "    SELECT "
		xSql = xSql & "         CASE WHEN FC企業修正.企業CD IS NULL THEN ISNULL( 企業修正.勤怠確認区分 , 0 ) ELSE FC企業修正.勤怠確認区分 END AS 勤怠確認区分 "
		xSql = xSql & "     FROM ( "
		xSql = xSql & "        SELECT "
		xSql = xSql & "             M_店舗.企業CD, "
		xSql = xSql & "             M_店舗.店舗CD, "
		xSql = xSql & "             M_店舗.FCｵｰﾅｰ企業CD "
		xSql = xSql & "         FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & "   LEFT JOIN M_店舗詳細 WITH(NOLOCK)"
		xSql = xSql & "          ON M_店舗.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "         AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "   LEFT JOIN M_企業修正 WITH(NOLOCK)"
		xSql = xSql & "          ON M_店舗.企業CD = M_企業修正.企業CD "
		xSql = xSql & "       WHERE M_店舗.企業CD = " & aplngLogonKigyoCd
		If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		xSql = xSql & "         AND M_店舗.店舗CD = " & aplngLogonTenpoCd
		End If
		xSql = xSql & "         AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' THEN CONVERT( VARCHAR , DATEADD ( MONTH , M_企業修正.終了店舗表示期間 , M_店舗詳細.aspitデータ終了日付 ), 111 ) "
		xSql = xSql & "              ELSE '9999/99/99' END ) >= '" & Format(now,"yyyy/mm/dd") & "' "
		xSql = xSql & "         )M_店舗 "
		'===企業修正(企業用)===========================================
		xSql = xSql & "     LEFT JOIN ( "
		xSql = xSql & "        SELECT "
		xSql = xSql & "             M_企業.企業CD, "
		xSql = xSql & "             勤怠確認区分 "
		xSql = xSql & "         FROM M_企業 WITH(NOLOCK)"
		xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK)"
		xSql = xSql & "          ON M_企業.企業CD = M_企業修正.企業CD "
		xSql = xSql & " 	  WHERE M_企業.企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "         )企業修正 "
		xSql = xSql & "      ON M_店舗.企業CD = 企業修正.企業CD "
		'===企業修正(FCｵｰﾅｰ企業用)=====================================
		xSql = xSql & "     LEFT JOIN ( "
		xSql = xSql & "        SELECT "
		xSql = xSql & "             M_企業.企業CD, "
		xSql = xSql & "             勤怠確認区分 "
		xSql = xSql & "         FROM M_企業 WITH(NOLOCK)"
		xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK)"
		xSql = xSql & "          ON M_企業.企業CD = M_企業修正.企業CD "
		xSql = xSql & "       WHERE ＦＣ店舗設定 = 1 "
		xSql = xSql & "         )FC企業修正     "
		xSql = xSql & "       ON M_店舗.FCｵｰﾅｰ企業CD = FC企業修正.企業CD "
		xSql = xSql & "     )対象店舗 "
		'==WHERE句=====================================================
		xSql = xSql & " WHERE "
		xSql = xSql & " 	勤怠確認区分 > 0 "

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetTenpoCommand(kensaku.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
				apintTenpoDispFlg = 1
			Case SQL_DATA_NONE
				apintTenpoDispFlg = 0
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Exit Function
		End Select
		
	Else
	    
	    'ﾛｸﾞｲﾝ企業がFC店舗設定=1で、勤怠確認区分を使用するなら店舗確認ﾎﾞﾀﾝを表示させる
		xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & "     勤怠確認区分 "
		xSql = xSql & " FROM M_企業修正 WITH(NOLOCK)"
		xSql = xSql & " WHERE "
		xSql = xSql & "         企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "     AND FC店舗設定 = 1 "		
    
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetTenpoCommand(kensaku.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
			Case SQL_SUCCESS
			    If xData(0,0) = "0" Then
					apintTenpoDispFlg = 0
			    Else
					apintTenpoDispFlg = 1
			    End If
				afGetTenpoCommand= True
				Exit Function
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Exit Function
		End Select
		
		xSql = ""
		xSql = xSql & " SELECT  "
		xSql = xSql & "      企業修正.企業CD "
		xSql = xSql & "  FROM ( "
		xSql = xSql & "     SELECT  "
		xSql = xSql & "          M_店舗.企業CD "
		xSql = xSql & "      FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
		xSql = xSql & "       ON M_店舗.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "      AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & " LEFT JOIN M_企業修正 WITH(NOLOCK)"
		xSql = xSql & "       ON M_店舗.企業CD = M_企業修正.企業CD "
		xSql = xSql & "    WHERE "
		xSql = xSql & "          M_店舗.FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
		xSql = xSql & "      AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' THEN CONVERT( VARCHAR , DATEADD ( MONTH , M_企業修正.終了店舗表示期間 , M_店舗詳細.aspitデータ終了日付 ), 111 )  "
		xSql = xSql & "           ELSE '9999/99/99' END ) >= '" & Format(now,"yyyy/mm/dd") & "' "
		xSql = xSql & "     GROUP BY M_店舗.企業CD "
		xSql = xSql & "      )M_店舗 "
		xSql = xSql & "  INNER JOIN ( "
		xSql = xSql & "     SELECT "
		xSql = xSql & "          M_企業.企業CD "
		xSql = xSql & "      FROM M_企業 WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN M_企業修正 WITH(NOLOCK) "
		xSql = xSql & "       ON M_企業.企業CD = M_企業修正.企業CD "
		xSql = xSql & "    WHERE M_企業.企業CD <> " & aplngLogonKigyoCd
		xSql = xSql & "      AND 勤怠確認区分 > 0 "
		xSql = xSql & "      )企業修正 "
		xSql = xSql & "   ON M_店舗.企業CD = 企業修正.企業CD "
		xSql = xSql & " WHERE 企業修正.企業CD IS NOT NULL "

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetTenpoCommand(kensaku.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
				apintTenpoDispFlg = 1
			Case SQL_DATA_NONE
			    apintTenpoDispFlg = 0
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Exit Function
		End Select
		
	End If
	
	afGetTenpoCommand= True
	
End Function

Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asMakeHtml_Kensaku() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.7 新規作成 by 西野
'*              : Rev 15.6.8  未来日の登録対応（エンターキー制御） by 高木
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】店舗ログオン時のエラー改善 by 吉村
'*              : Rev 17.8.17  No.17_043 エラーデータ検索時に表示する日付Fromのラベル追加 by 松尾
'*	            : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'************************************************************************
Dim xIdx
%>	

<div id="divKensakuList" class="divKensakuFrame">
<form name="frmKensaku" method="post" id="idFrmKensaku" action="default.asp" target="_self" onsubmit="return false">
<table width="100%">
<tr><td>
	<table style="width:100%" class="tbl_radius tbl_shadow tbl_border">
<!-- 検索条件 -->
	<tr>
		<td class="cell_header">検索条件</td>
		<td class="cell_field" style="width:550px">
			<input type="radio" id="rdoKensaku_0" name="rdoKensaku" value="0" onclick="hidrdoKensaku.value=this.value;asSetItem();afSetInitDate();asSetDate();" <%If apintrdoKensaku="0" Then Response.Write("checked") End If%>><label for="rdoKensaku_0">年月日</label>
			<input type="radio" id="rdoKensaku_1" name="rdoKensaku" value="1" onclick="hidrdoKensaku.value=this.value;asSetItem();afSetInitDate();asSetDate();" <%If apintrdoKensaku="1" Then Response.Write("checked") End If%>><label for="rdoKensaku_1">従業員</label>
			<input type="radio" id="rdoKensaku_2" name="rdoKensaku" value="2" onclick="hidrdoKensaku.value=this.value;asSetItem();" <%If apintrdoKensaku="2" Then Response.Write("checked") End If%>><label for="rdoKensaku_2">日付跨ぎ</label>
			<input type="radio" id="rdoKensaku_3" name="rdoKensaku" value="3" onclick="hidrdoKensaku.value=this.value;asSetItem();afSetInitDate();asSetDate();" <%If apintrdoKensaku="3" Then Response.Write("checked") End If%>><label for="rdoKensaku_3">エラーデータ</label>
			<span id="idKensakuBushoErr"style="display:none;"><input type="radio" id="rdoKensaku_4" name="rdoKensaku" value="4" onclick="hidrdoKensaku.value=this.value;asSetItem(); afSetInitDate(); asSetDate();" <%If apintrdoKensaku="4" Then Response.Write("checked") End If%>><label for="rdoKensaku_4">応援先部署不明エラーデータ</label></span>
			<input type="hidden" id="hidrdoKensaku" name="hidrdoKensaku" value="<%=apintrdoKensaku%>">
		</td>
	</tr>
<!-- 勤怠データ -->
	<tr>
		<td class="cell_header">勤怠データ</td>
		<td class="cell_field">
			<div id="idKintai">
				<input type="radio" id="rdoKintai_0" name="rdoKintai" value="0" onclick="hidrdoKintai.value=this.value;" <%If apintrdoKintai="0" Then Response.Write("checked") End If%>><label for="rdoKintai_0">有</label>
				<input type="radio" id="rdoKintai_1" name="rdoKintai" value="1" onclick="hidrdoKintai.value=this.value;" <%If apintrdoKintai="1" Then Response.Write("checked") End If%>><label for="rdoKintai_1">無</label>
				<input type="radio" id="rdoKintai_2" name="rdoKintai" value="2" onclick="hidrdoKintai.value=this.value;" <%If apintrdoKintai="2" Then Response.Write("checked") End If%>><label for="rdoKintai_2">全て</label>
				<input type="hidden" name="hidrdoKintai" value="<%=apintrdoKintai%>">
			</div>
		</td>
	</tr>
<!-- 応援データ -->
	<tr>
		<td class="cell_header">応援データ</td>
		<td class="cell_field">
			<div id="idOuen">
				<input type="radio" id="rdoOuen_0" name="rdoOuen" value="0" onclick="hidrdoOuen.value=this.value;" <%If apintrdoOuen="0" Then Response.Write("checked") End If%>><label for="rdoOuen_0">有</label>
				<input type="radio" id="rdoOuen_1" name="rdoOuen" value="1" onclick="hidrdoOuen.value=this.value;" <%If apintrdoOuen="1" Then Response.Write("checked") End If%>><label for="rdoOuen_1">無</label>
				<input type="radio" id="rdoOuen_2" name="rdoOuen" value="2" onclick="hidrdoOuen.value=this.value;" <%If apintrdoOuen="2" Then Response.Write("checked") End If%>><label for="rdoOuen_2">全て</label>
				<input type="hidden" name="hidrdoOuen" value="<%=apintrdoOuen%>">
			</div>	
		</td>
	</tr>
<!-- 対象期間 -->
	<tr>
		<td class="cell_header">対象期間</td>
	　　<td class="cell_field">
            <span id="idKensakuYMD_From" style="<%IF apintrdoKensaku="3" Then Response.Write("display:inline") Else Response.Write("display:none") End If%>"></span>
			<span id="idKensakuYMD">
				<input type="hidden" name="hidKensakuYMD">
				<!-- 検索条件：年月日 -->
					<select id="idKensakuY" name="selKensakuY" onchange="asSetDate();">
						<%For xIdx = (apint_InitDayY-2) To (apint_InitDayY+1)%>
						<option value="<%=xIdx%>" <%If xIdx=apstrKensakuY Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>年
					<span id="idKensakuYMD_Month">
						<select id="idKensakuM" name="selKensakuM" onchange="asSetDate();">
							<%For xIdx = 1 To 12%>
							<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx=apstrKensakuM Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>
						<label>月</label>
					</span>
					<span id="idKensakuYMD_Day">
						<select id="idKensakuD" name="selKensakuD" onchange="asSetDate();">
							<%For xIdx = 1 To 31%>
							<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx=apstrKensakuD Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>
						<label>日</label>
						<span id="idYoubi"></span>&nbsp;
						<img src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idKensakuY', 'idKensakuM', 'idKensakuD', '対象期間', '', afGetYoubi, '<%=Year(Now)-2%>', '<%=Year(Now)+1%>', 100, 180);">
						<img src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
					<!--2012/08/31 NISHINO-->
				    <span id="idKensakuYMD_Kikan_Label">
						<label>～</label>
				    </span>
			</span>
			<span id="idKensakuYMD_To">
				<input type="hidden" name="hidKensakuYMD_To">
				<!-- 検索条件：年月日 -->
					<select id="idKensakuY_To" name="selKensakuY_To" onchange="asSetDate();">
						<%For xIdx = (apint_InitDayY-2) To (apint_InitDayY+1)%>
						<option value="<%=xIdx%>" <%If xIdx=apstrKensakuY_To Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>年
					<span id="idKensakuYMD_Month_To">
						<select id="idKensakuM_To" name="selKensakuM_To" onchange="asSetDate();">
							<%For xIdx = 1 To 12%>
							<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx=apstrKensakuM_To Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>月
					</span>
					<span id="idKensakuYMD_Day_To">
						<select id="idKensakuD_To" name="selKensakuD_To" onchange="asSetDate();">
							<%For xIdx = 1 To 31%>
							<option value="<%=Right("0" & xIdx, 2)%>" <%If xIdx=apstrKensakuD_To Then Response.Write("selected") End If%>><%=xIdx%></option>
							<%Next%>
						</select>日
						<span id="idYoubi_To"></span>&nbsp;
						<img src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idKensakuY_To', 'idKensakuM_To', 'idKensakuD_To', '対象期間To', '', afGetYoubi_To, '<%=Year(Now)-2%>', '<%=Year(Now)+1%>', 100, 180);">
						<img src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
			</span>
        </td>
	</tr>
<!-- 企業名 -->
	<tr>
	<%If apintFcMode = 0 Then'本部・店舗ﾛｸﾞｲﾝ%>
	<%'企業名%>
			<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%=aplngKigyoCd%>">
	<%Else'ｼﾞｰﾛｸﾞｲﾝ%>
		<td class='cell_header'>企業名（R)</td>
		<td class='cell_field'>
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%=aplngKigyoCd%>">
			<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
		</td>
	<%End If%>
	</tr>
<!-- 店舗名 -->
	<%If apintRiyosyaKbn <> CON_TENPO Then'本部・SVRﾛｸﾞｲﾝ%>
	<%'店舗名%>
	<tr>
		<td nowrap class="cell_header_search TenpoSearchAreaOpener">
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=aplngTenpoIndex%>">
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
		</td>
	</tr>
	<%Else '店舗ﾛｸﾞｲﾝ%>
		<input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= aplngTenpoIndex %>">
	<%End If%>
<!-- 部署名 -->
	<tr>
		<td class='cell_header'>部署名</td>
		<td class='cell_field'>
			<select id="idBushoSelector" name="selBusho" class="sel_100per"></select>
			<input type="hidden" aspitignore="true" id="idBushoSelector_InitValue"    name="Select_Busho_InitValue"    value="<%=aplngBusyoCd%>">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagNoSelect" name="Select_Busho_FlagNoSelect" value="1">
            <% If Not apblnOnlyKigyoBusho Then %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"                                 value="idTenpoSelector">
            <% End If %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_IdKigyoSelect"                                 value="idKigyoSelector">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn"                                value="1">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho"/>
		</td>
	</tr>
<!-- 従業員区分 -->
	<tr>
		<td class="cell_header">従業員区分</td>
		<td class="cell_field">
			<div id="idShainKbnArea">
			<label for="rdoShainKbn_0">
				<input type="radio" id="rdoShainKbn_0" name="rdoShainKbn" value="0" <% = cfCompareToChecked(apintShainKbn, 0) %> onclick="hidrdoShainKbn.value = this.value;"/>
				社員
			</label>
			<label for="rdoShainKbn_1">
				<input type="radio" id="rdoShainKbn_1" name="rdoShainKbn" value="1" <% = cfCompareToChecked(apintShainKbn, 1) %> onclick="hidrdoShainKbn.value = this.value;"/>
				PA
			</label>
			<label for="rdoShainKbn_9">
				<input type="radio" id="rdoShainKbn_9" name="rdoShainKbn" value="9" <% = cfCompareToChecked(apintShainKbn, 9) %> onclick="hidrdoShainKbn.value = this.value;"/>
				全員
			</label>
            <input type="hidden" name="hidrdoShainKbn" value="<% = apintShainKbn %>">
			</div>
		</td>
	</tr>

<!-- 従業員 -->
	<tr>
		<td id= "idSyainCd1" class="cell_header_search JugyoinSearchAreaOpener_Param">
			従業員名<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
            <%'従業員検索レイヤー用hidden項目 %>
            <input type="hidden" class="Id_Label"   value="lblSyainNm">
            <input type="hidden" class="Id_Value"   value="txtSyainCd">
            <input type="hidden" class="Id_Kigyo"   value="idKigyoSelector">
            <input type="hidden" class="Id_Tenpo"   value="idTenpoSelector">
            <input type="hidden" class="Id_Busho"   value="idBushoSelector">
            <input type="hidden" class="LayerTop"   value="100">
            <input type="hidden" class="LayerLeft"  value="100">
		</td>
		<td id="idSyainCd2" nowrap class="cell_header_search" style="display:none;">従業員名</td>
		<td nowrap class="cell_field">
			<div id="idSyainCd3">
				<input type="text" id="txtSyainCd" name="txtSyainCd" maxlength="8" class="txtNum8" value="<%=aplngSyainCd%>"/>
				<label id="lblSyainNm" name="lblSyainNm" ><%=apstrSyainNm%></label>
			</div>
		</td>
	</tr>
	</table>
	
</td></tr>
<tr><td>
<!-- リセットボタン -->	
	<table style="width:100%">
		<tr>
			<td class="cell_right">
				<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" id="imgReset" class="img_button img_right" onclick="hidrdoKensaku.value=0;document.frmKensaku.reset();asSetItem();asReset();" alt="入力リセット">
			</td>
		</tr>
	</table>
</td></tr>
</table>

<input type="hidden"  name="hidPhase" value="1">
<input type="hidden"  name="hidDate"  value="<%=apstrDefaultDay%>">
<!-- 店舗ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDate%>">
<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
<!-- 従業員検索用hidden項目 -->
<input type="hidden" id="idSearch_JyugyoinValueFieldId" value="txtSyainCd">
<input type="hidden" id="idSearch_JyugyoinNameFieldId"  value="lblSyainNm">
<input type="hidden" id="idSearch_JyugyoinDefaultYearFieldId"  value="hidJyugyoinDefaultYear">
<input type="hidden" id="idSearch_JyugyoinDefaultMonthFieldId" value="hidJyugyoinDefaultMonth">
<input type="hidden" id="idSearch_JyugyoinDefaultDayFieldId"   value="hidJyugyoinDefaultDay">
<input type="hidden" id="hidJyugyoinDefaultYear"  name="hidJyugyoinDefaultYear">
<input type="hidden" id="hidJyugyoinDefaultMonth" name="hidJyugyoinDefaultMonth">
<input type="hidden" id="hidJyugyoinDefaultDay"   name="hidJyugyoinDefaultDay">
<input type="hidden" id="idSearch_Jyugyoin_LayerTop"  value="10">
<input type="hidden" id="idSearch_Jyugyoin_LayerLeft" value="10">
<!-- 部署管理単位判定用 -->
<input type="hidden" id="idOnlyKigyoBusho" value="<%=cfIIf(apblnOnlyKigyoBusho, 0, 1) %>">
<!-- 画面遷移用hidden項目 -->
<input type="hidden" name="hidBackUrl"   value = "<%= Request("hidBackUrl") %>">
<input type="hidden" name="hidBackInfo"  value = "<%= Request("hidBackInfo") %>">
<input type="hidden" name="hidBackPhase" value = "1">
<!-- 共通セレクトボックス用hidden項目 -->
<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

<%'ｾｯｼｮﾝﾁｪｯｸ用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>
</div>

<script Language="JavaScript">
<!--	
agint_InitGatsudoY = '<%=apint_InitGatsudoY%>';
agint_InitGatsudoM = '<%=Right("0" & apint_InitGatsudoM,2)%>';
agint_InitDayY     = '<%=apint_InitDayY%>';
agint_InitDayM     = '<%=Right("0" & apint_InitDayM,2)%>';
agint_InitDayD     = '<%=Right("0" & apint_InitDayD,2)%>';
apint_InitYDayY    = '<%=apint_InitYDayY%>';
apint_InitYDayM    = '<%=Right("0" & apint_InitYDayM,2)%>';
apint_InitYDayD    = '<%=Right("0" & apint_InitYDayD,2)%>';
//-->
</script>

<%
	Call asKensakuJavaScript()
    Call csCreateTenpoSearchHtml	                                                                    '【POPUP】店舗検索画面
    Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)     '【POPUP】従業員検索画面
    Call csIncludeJugyoinSearchHeader_Param(False, False, True, False)                                  '【POPUP】従業員検索画面Javascript
End Sub
%>

<%
Function afGetFCExistKintaiKihon(ByRef rFcTenpoFlg)
'************************************************************************
'*  関数名　　　  : Function afGetFCExistKintaiKihon()
'*  機能概要　　  : 勤怠基本マスタのFC店舗設定を取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xWhere
Dim xCnt
Dim xList()
Dim xResultCode

	afGetFCExistKintaiKihon = False
	
	xSql = ""
	xSql = xSql & "SELECT M_勤怠基本.企業CD "
	xSql = xSql & "  FROM M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN M_企業修正 WITH(NOLOCK)"
	xSql = xSql & "    ON M_勤怠基本.企業CD = M_企業修正.企業CD "	
	xWhere = ""
	xWhere = xWhere & " WHERE M_勤怠基本.企業CD IN " 
	xWhere = xWhere & "		 (SELECT FCｵｰﾅｰ企業CD FROM M_店舗 WITH(NOLOCK)"
	xWhere = xWhere & "		   WHERE 企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
	xWhere = xWhere & "		   AND   店舗CD = " & CLng(Trim(CStr(aplngLogonTenpoCd))) & ") "
	xWhere = xWhere & "   AND M_企業修正.ＦＣ店舗設定 = 1 "
	
    xResultCode = cfSelectArrayData_CPT(xSql & xWhere, Nothing, xCnt, xList, "afGetFCExistKintaiKihon(meisai_sql.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		rFcTenpoFlg = xList(0,0)
		Case SQL_DATA_NONE
			rFcTenpoFlg = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select
	
	afGetFCExistKintaiKihon = True

End Function
%>
