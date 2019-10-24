<!-- ouen_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: ouen_Control.asp
'*	機能概要		: 応援入力：応援入力のコントロール
'*	備考			: 
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 14.11.28 B_勤怠Fの退勤時間なく応援入力された場合のエラー対応 by tamura
'*                  : Rev 15.5.22  未締なのに締済みとなってしまうバグ対応 by 高木
'*	            	: Rev 15.6.8   応援交通費対応 by 田中
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署管理単位対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************


Function afGetKintaiShuseiKbn(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetKintaiShuseiKbn
'*	機能概要		: 勤怠修正区分の取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByRef rValue       :勤怠修正区分(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode	

	afGetKintaiShuseiKbn = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " M_企業修正.勤怠修正区分"
	xStr = xStr & " FROM M_企業修正"
	xStr = xStr & " WHERE EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
	xStr = xStr & "  WHERE M_企業修正.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
	xStr = xStr & "    AND M_店舗.企業CD = " & vKigyoCd
	xStr = xStr & "    AND M_店舗.店舗CD = " & vTenpoCd
	xStr = xStr & ")"

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetKintaiShuseiKbn(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rValue = CLng(rValue)
    Case SQL_DATA_NONE
        rValue = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
             apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetKintaiShuseiKbn = True
	
End Function

Function afGetTenpoName(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTenpoName
'*	機能概要		: 店舗名称の取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByRef rValue       :店舗名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode	
	
	afGetTenpoName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 店舗名称"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	xStr = xStr & "   AND 店舗CD = " & vTenpoCd

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTenpoName(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rValue = ""
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
             apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	
	afGetTenpoName = True
	
End Function


Function afGetKintaiKihon(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetKintaiKihon
'*	機能概要		: 勤怠基本マスタデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xKigyoCd
Dim xResultCode	
	
	afGetKintaiKihon = False
	
	If CLng(vTenpoCd) = 0 Then
		If apintFcMode = 1 Then
			xStr = "SELECT"
			xStr = xStr & " [企業CD]"
			xStr = xStr & " FROM [M_企業修正]"
			xStr = xStr & " WHERE [企業CD] = " & Session("WK_ComCd")
			xStr = xStr & " AND ＦＣ店舗設定 = 1"

            xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xKigyoCd, "afGetKintaiKihon(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
                xKigyoCd = 0
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
                     apstrMessage = MSG_ERR001
                Else
                    apstrMessage = MSG_ERR057
                End If
                Exit Function
            End Select

		End If
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 締日"
	xStr = xStr & ",月度ﾌﾗｸﾞ"
	xStr = xStr & ",締日PA"
	xStr = xStr & ",月度ﾌﾗｸﾞPA"
	xStr = xStr & ",出勤時間"
	xStr = xStr & ",WEB修正区分"
	xStr = xStr & ",人件費適用区分"
	xStr = xStr & ",退勤時間"

	xStr = xStr & " FROM M_勤怠基本"
	If CLng(vTenpoCd) = 0 Then
		If apintFcMode = 1 And CLng(xKigyoCd) = 0 Then
			xStr = xStr & " WHERE EXISTS ("
			xStr = xStr & " SELECT * FROM ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("WK_ComCd"), Session("LogonId"))
			xStr = xStr & ") TMP_店舗"
			xStr = xStr & " LEFT JOIN M_店舗"
			xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
			xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
			xStr = xStr & " AND 表示切替日 >= '" & LEFT(cfSetDatetime(),10) & "'"
			xStr = xStr & " WHERE M_店舗.企業CD=M_勤怠基本.企業CD"
			xStr = xStr & " AND FCｵｰﾅｰ企業CD=" & CStr(SESSION("WK_ComCD"))
			xStr = xStr & ")"
			xStr = xStr & " ORDER BY M_勤怠基本.企業CD"
		Else
			xStr = xStr & " WHERE M_勤怠基本.企業CD = " & vKigyoCd
		End If
	Else
		xStr = xStr & " WHERE EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
		xStr = xStr & "  WHERE M_勤怠基本.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
		xStr = xStr & "    AND M_店舗.企業CD = " & vKigyoCd
		xStr = xStr & "    AND M_店舗.店舗CD = " & vTenpoCd
		xStr = xStr & ")"
	End if

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKintaiKihon(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetKintaiKihon = True
	
End Function


Function afGetKintaiControl(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vShainKbn, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetKintaiControl
'*	機能概要		: 勤怠コントロールマスタデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByVal vShainKbn    :社員区分(0:社員,1:パート,2:アルバイト)(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode
    	
	afGetKintaiControl = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 企業CD"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",PA識別ﾌﾗｸﾞ"
	xStr = xStr & ",区分"
	xStr = xStr & ",日数"
	xStr = xStr & ",日付"
	xStr = xStr & " FROM M_勤怠ｺﾝﾄﾛｰﾙ"
	xStr = xStr & " WHERE M_勤怠ｺﾝﾄﾛｰﾙ.PA識別ﾌﾗｸﾞ = " & cfIIf(vShainKbn = 0 , 0, 1)
	xStr = xStr & " AND ("
	xStr = xStr & " (EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
	xStr = xStr & "  WHERE M_勤怠ｺﾝﾄﾛｰﾙ.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
	xStr = xStr & "    AND M_店舗.企業CD = " & vKigyoCd
	xStr = xStr & "    AND M_店舗.店舗CD = " & vTenpoCd & " )"
	xStr = xStr & " AND M_勤怠ｺﾝﾄﾛｰﾙ.店舗CD = 0"
	xStr = xStr & " )"
	xStr = xStr & " OR (M_勤怠ｺﾝﾄﾛｰﾙ.企業CD = " & vKigyoCd
	xStr = xStr & " AND M_勤怠ｺﾝﾄﾛｰﾙ.店舗CD = " & vTenpoCd
	xStr = xStr & " )"
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY 店舗CD DESC"

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKintaiControl(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	
	afGetKintaiControl = True
	
End Function

Function afGetTenpoCd(ByVal vKigyoCd, ByVal vTenpoIdx, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTenpoCd
'*	機能概要		: 表示順からの店舗CDの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoIdx    :店舗表示順(IN)
'*					: ByRef rValue       :店舗CD(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode
    	
	afGetTenpoCd = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP_店舗.[店舗CD]"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("WK_ComCd"), Session("LogonId"))
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD = " & vKigyoCd
	xStr = xStr &   " AND TMP_店舗.表示順 = " & vTenpoIdx
	
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTenpoCd(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rValue = CLng(rValue)
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	afGetTenpoCd = True
	
End Function

Function afGetShainData(ByVal vKigyoCd, ByVal vShainCd, ByVal vNengappi, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetShainData
'*	機能概要		: 社員マスタデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vShainCd     :社員CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xListCnt
Dim xResultCode
    	
	afGetShainData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [社員区分]"
	xStr = xStr & ",CASE WHEN [新店舗開始日] > '" & vNengappi & "' THEN [店舗CD] ELSE [新店舗CD] END AS 店舗CD"
	xStr = xStr & ",CASE WHEN [新店舗開始日] > '" & vNengappi & "' THEN [部署CD] ELSE [新部署CD] END AS 部署CD"
	xStr = xStr & " FROM [M_社員]"
	xStr = xStr & " WHERE [企業CD] = " & vKigyoCd
	xStr = xStr &   " AND [社員CD] = " & vShainCd

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, rListTbl, "afGetShainData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetShainData = True
	
End Function


Function afGetDateList(ByVal vKigyoCd, ByVal vInputTenpo, ByVal vShowShainKbn, ByVal vGetsudoYM, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetDateList
'*	機能概要		: 日付リストデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vInputTenpo  :入力店舗(IN)
'*					: ByVal vShowShainKbn:表示従業員(0:社員,1:PA,9:全て)(IN)
'*					: ByVal vGetsudoYM   :月度(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xColShimeDay
Dim xColGatsudoFlg
Dim xGatsudoPrev
Dim xGatsudoNext
Dim xResultCode
    	
	afGetDateList = False
	
	If vShowShainKbn = 1 Then
		xColShimeDay = "[M_勤怠基本].[締日PA]"
		xColGatsudoFlg = "[M_勤怠基本].[月度ﾌﾗｸﾞPA]"
	Else
		xColShimeDay = "[M_勤怠基本].[締日]"
		xColGatsudoFlg = "[M_勤怠基本].[月度ﾌﾗｸﾞ]"
	End If
	xGatsudoPrev = Datepart("yyyy",DateAdd("m", -1, vGetsudoYM)) & "/" & right("0" & Datepart("m",DateAdd("m", -1, vGetsudoYM)),2)
	xGatsudoNext = Datepart("yyyy",DateAdd("m", 1, vGetsudoYM)) & "/" & right("0" & Datepart("m",DateAdd("m", 1, vGetsudoYM)),2)
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [年月日]"
	xStr = xStr & " ,RIGHT([年月日], 5) + ' (' + LEFT(DATENAME(w, CAST([年月日] AS DATETIME)), 1) + ')' 表示日付"
	xStr = xStr & " FROM [Z_年月日]"
	xStr = xStr & " WHERE EXISTS"
	xStr = xStr & "(SELECT * FROM [B_勤怠F]"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "   ON [M_社員].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_社員].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "   ON [M_店舗].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & "  AND [M_店舗].[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], [B_勤怠F].[企業CD])"
	xStr = xStr & " WHERE [B_勤怠F].[年月日] = [Z_年月日].[年月日]"
	xStr = xStr & "   AND [B_勤怠F].[企業CD] = " & vKigyoCd
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		If vInputTenpo = 1 Then
			xStr = xStr & " AND [B_勤怠F].[店舗CD] = " & Session("WK_BrcCd")
		End If
	End If
	If CLng(Right(Session("PROCID") ,1)) = 1 Then
		xStr = xStr & " AND EXISTS (SELECT * FROM [M_店舗]"
		xStr = xStr & " WHERE [M_店舗].[企業CD] = [M_社員].[企業CD]"
		xStr = xStr & " AND [M_店舗].[店舗CD] = CASE WHEN [M_社員].[新店舗開始日] > [Z_年月日].[年月日] THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END"
		xStr = xStr & " AND [M_店舗].[FCｵｰﾅｰ企業CD] = " & Session("WK_ComCd")
		xStr = xStr & ")"
	End If
	xStr = xStr & "   AND ISNULL([B_勤怠F].[出勤時間],'') <> ''"
	xStr = xStr & "   AND ISNULL([B_勤怠F].[退勤時間],'') <> ''"
	Select Case vShowShainKbn
	Case 0
		xStr = xStr & " AND [M_社員].[社員区分] = 0"
	Case 1
		xStr = xStr & " AND [M_社員].[社員区分] > 0"
	Case 9
	End Select
	xStr = xStr & "   AND [B_勤怠F].[年月日] >= "
	xStr = xStr & " (CASE " & xColShimeDay & " WHEN 99 THEN '" & vGetsudoYM & "/01'"
	xStr = xStr & "  ELSE CASE " & xColGatsudoFlg & " WHEN 0"
	xStr = xStr & "   THEN REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, 1, CAST('" & vGetsudoYM & "/' + CAST(" & xColShimeDay & " AS VARCHAR) AS DATETIME)), 111), 10), '-', '/')"
	xStr = xStr & "   ELSE REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, 1, CAST('" & xGatsudoPrev & "/' + CAST(" & xColShimeDay & " AS VARCHAR) AS DATETIME)), 111), 10), '-', '/')"
	xStr = xStr & "   END"
	xStr = xStr & "  END"
	xStr = xStr & " )"
	xStr = xStr & "   AND [B_勤怠F].[年月日] <= "
	xStr = xStr & " (CASE " & xColShimeDay & " WHEN 99 THEN REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, -1, CAST('" & xGatsudoNext & "/01' AS DATETIME)), 111), 10), '-', '/')"
	xStr = xStr & "  ELSE CASE " & xColGatsudoFlg & " WHEN 0"
	xStr = xStr & "   THEN '" & xGatsudoNext & "/' + RIGHT('0' + CAST(" & xColShimeDay & " AS VARCHAR), 2)"
	xStr = xStr & "   ELSE '" & vGetsudoYM & "/' + RIGHT('0' + CAST(" & xColShimeDay & " AS VARCHAR), 2)"
	xStr = xStr & "   END"
	xStr = xStr & "  END"
	xStr = xStr & " )"
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY [年月日]"
	

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetDateList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetDateList = True
	
End Function

Function afGetTenpoList(ByVal vKigyoCd, ByVal vShowShainKbn, ByVal vGetsudoYM, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetTenpoList
'*	機能概要		: 店舗リストデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vShowShainKbn:表示従業員(0:社員,1:PA,9:全て)(IN)
'*					: ByVal vGetsudoYM   :月度(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xColShimeDay
Dim xColGatsudoFlg
Dim xGatsudoPrev
Dim xGatsudoNext
Dim xResultCode
    	
	afGetTenpoList = False
	
	If vShowShainKbn = 1 Then
		xColShimeDay = "[M_勤怠基本].[締日PA]"
		xColGatsudoFlg = "[M_勤怠基本].[月度ﾌﾗｸﾞPA]"
	Else
		xColShimeDay = "[M_勤怠基本].[締日]"
		xColGatsudoFlg = "[M_勤怠基本].[月度ﾌﾗｸﾞ]"
	End If
	xGatsudoPrev = Datepart("yyyy",DateAdd("m", -1, vGetsudoYM)) & "/" & right("0" & Datepart("m",DateAdd("m", -1, vGetsudoYM)),2)
	xGatsudoNext = Datepart("yyyy",DateAdd("m", 1, vGetsudoYM)) & "/" & right("0" & Datepart("m",DateAdd("m", 1, vGetsudoYM)),2)
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [店舗CD]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & " FROM [M_店舗]"
	xStr = xStr & " WHERE [企業CD] = " & vKigyoCd
	If CLng(Right(Session("PROCID") ,1)) = 1 Then
		xStr = xStr & " AND [FCｵｰﾅｰ企業CD] = " & Session("WK_ComCd")
	End If
	xStr = xStr & " AND EXISTS"
	xStr = xStr & "(SELECT * FROM [B_勤怠F]"
	xStr = xStr & " INNER JOIN [M_勤怠基本]"
	xStr = xStr & " ON [M_勤怠基本].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " WHERE [B_勤怠F].[企業CD] = [M_店舗].[企業CD]"
	xStr = xStr & " AND [B_勤怠F].[店舗CD] = [M_店舗].[店舗CD]"
	xStr = xStr & " AND [B_勤怠F].[出勤時間] IS NOT NULL"
	xStr = xStr & " AND [B_勤怠F].[退勤時間] IS NOT NULL"
	Select Case vShowShainKbn
	Case 0	'社員
		xStr = xStr & " AND EXISTS "
		xStr = xStr & "(SELECT * FROM [M_社員]"
		xStr = xStr & " WHERE [M_社員].[企業CD] = [B_勤怠F].[企業CD]"
		xStr = xStr & " AND [M_社員].[社員CD] = [B_勤怠F].[社員CD]"
		xStr = xStr & " AND [M_社員].[社員区分] = 0"
		xStr = xStr & ")"
	Case 1	'PA
		xStr = xStr & " AND EXISTS "
		xStr = xStr & "(SELECT * FROM [M_社員]"
		xStr = xStr & " WHERE [M_社員].[企業CD] = [B_勤怠F].[企業CD]"
		xStr = xStr & " AND [M_社員].[社員CD] = [B_勤怠F].[社員CD]"
		xStr = xStr & " AND [M_社員].[社員区分] <> 0"
		xStr = xStr & ")"
	Case 9	'全員
	End Select
	xStr = xStr & "   AND [B_勤怠F].[年月日] >= "
	xStr = xStr & " (CASE " & xColShimeDay & " WHEN 99 THEN '" & vGetsudoYM & "/01'"
	xStr = xStr & "  ELSE CASE " & xColGatsudoFlg & " WHEN 0"
	xStr = xStr & "   THEN REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, 1, CAST('" & vGetsudoYM & "/' + CAST(" & xColShimeDay & " AS VARCHAR) AS DATETIME)), 111), 10), '-', '/')"
	xStr = xStr & "   ELSE REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, 1, CAST('" & xGatsudoPrev & "/' + CAST(" & xColShimeDay & " AS VARCHAR) AS DATETIME)), 111), 10), '-', '/')"
	xStr = xStr & "   END"
	xStr = xStr & "  END"
	xStr = xStr & " )"
	xStr = xStr & "   AND [B_勤怠F].[年月日] <= "
	xStr = xStr & " (CASE " & xColShimeDay & " WHEN 99 THEN REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, -1, CAST('" & xGatsudoNext & "/01' AS DATETIME)), 111), 10), '-', '/')"
	xStr = xStr & "  ELSE CASE " & xColGatsudoFlg & " WHEN 0"
	xStr = xStr & "   THEN '" & xGatsudoNext & "/' + RIGHT('0' + CAST(" & xColShimeDay & " AS VARCHAR), 2)"
	xStr = xStr & "   ELSE '" & vGetsudoYM & "/' + RIGHT('0' + CAST(" & xColShimeDay & " AS VARCHAR), 2)"
	xStr = xStr & "   END"
	xStr = xStr & "  END"
	xStr = xStr & " )"
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY [店舗CD]"

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetTenpoList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetTenpoList = True
	
End Function

Function afGetShainList(ByVal vKigyoCd, ByVal vNengappi, ByVal vTenpoCd, ByVal vShowShainKbn, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetShainList
'*	機能概要		: 社員リストデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByVal vShowShainKbn:表示従業員(0:社員,1:PA,9:全て)(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode
    	
	afGetShainList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [社員CD]"
	xStr = xStr & ",[氏名]"
	xStr = xStr & " FROM [M_社員]"
	xStr = xStr & " WHERE [企業CD] = " & vKigyoCd
	xStr = xStr & " AND [M_社員].[応援区分] = 1"
	Select Case vShowShainKbn
	Case 0	'社員
		xStr = xStr & " AND [M_社員].[社員区分] = 0"
	Case 1	'PA
		xStr = xStr & " AND [M_社員].[社員区分] <> 0"
	Case 9	'全員
	End Select
	xStr = xStr & " AND EXISTS"
	xStr = xStr & "(SELECT * FROM [B_勤怠F]"
	xStr = xStr & " WHERE [B_勤怠F].[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & " AND [B_勤怠F].[社員CD] = [M_社員].[社員CD]"
	xStr = xStr & " AND ISNULL([B_勤怠F].[出勤時間],'') <> '' "
	xStr = xStr & " AND ISNULL([B_勤怠F].[退勤時間],'') <> ''"
	xStr = xStr & " AND [B_勤怠F].[年月日] = '" & vNengappi & "'"
	xStr = xStr & " AND [B_勤怠F].[店舗CD] = " & vTenpoCd
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY [社員CD]"
	

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetShainList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetShainList = True
	
End Function

Function afGetOuenSakiTenpoList(ByVal vKigyoCd, ByVal vNengappi, ByVal vShainCd, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetOuenSakiTenpoList
'*	機能概要		: 応援先店舗リストデータの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByVal vShainCd     :社員CD(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.10.10 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode
    	
	afGetOuenSakiTenpoList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP_店舗.[店舗CD]"
	xStr = xStr & ",[M_店舗].[店舗名称]"
	xStr = xStr & ",ISNULL([VM_従業員別応援先店舗].[応援交通費], 0) 応援交通費"
	xStr = xStr & ",[VM_従業員別応援先店舗].[交通費支払元]"
	xStr = xStr & ",TMP_店舗.表示順"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("WK_ComCd"), Session("LogonId"))
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " ON [M_店舗].[企業CD] = TMP_店舗.[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = TMP_店舗.[店舗CD]"
	xStr = xStr & " LEFT JOIN [VM_従業員別応援先店舗]"
	xStr = xStr & " ON  [VM_従業員別応援先店舗].[企業CD] = TMP_店舗.[企業CD]"
	xStr = xStr & " AND [VM_従業員別応援先店舗].[社員CD] = " & vShainCd
	xStr = xStr & " AND [VM_従業員別応援先店舗].[応援先店舗CD] = TMP_店舗.[店舗CD]"
	xStr = xStr & " WHERE TMP_店舗.[企業CD] = " & vKigyoCd
	xStr = xStr & " AND TMP_店舗.表示切替日 >= '" & vNengappi & "'"
	xStr = xStr & " AND (EXISTS "
	xStr = xStr & "(SELECT * FROM [M_従業員別応援先店舗]"
	xStr = xStr & " WHERE [M_従業員別応援先店舗].[企業CD] = TMP_店舗.[企業CD]"
	xStr = xStr & " AND [M_従業員別応援先店舗].[社員CD] = " & vShainCd
	xStr = xStr & " AND [M_従業員別応援先店舗].[応援先店舗CD] = TMP_店舗.[店舗CD]"
	xStr = xStr & ") OR NOT EXISTS"
	xStr = xStr & "(SELECT * FROM [M_従業員別応援先店舗]"
	xStr = xStr & " WHERE [M_従業員別応援先店舗].[企業CD] = TMP_店舗.[企業CD]"
	xStr = xStr & " AND [M_従業員別応援先店舗].[社員CD] = " & vShainCd
	xStr = xStr & ")"
	xStr = xStr & ")"
	'==所属店舗のﾏｽﾀ================================================================
	'xStr = xStr & " UNION "
	'xStr = xStr & "SELECT"
	'xStr = xStr & " [M_店舗].[店舗CD]"
	'xStr = xStr & ",[M_店舗].[店舗名称]"
	'xStr = xStr & ",0 AS 応援交通費"
	'xStr = xStr & ",0 AS 交通費支払元"
	'xStr = xStr & " FROM [M_社員]"
	'xStr = xStr & " INNER JOIN [M_店舗]"
	'xStr = xStr & " ON [M_店舗].[企業CD] = [M_社員].[企業CD]"
	'xStr = xStr & " AND [M_店舗].[店舗CD] = (CASE WHEN [M_社員].[新店舗開始日] > '" & vNengappi & "' THEN [M_社員].[店舗CD] ELSE [M_社員].[新店舗CD] END)"
	'xStr = xStr & " WHERE [M_社員].[企業CD] = " & vKigyoCd
	'xStr = xStr & " AND [M_社員].[社員CD] = " & vShainCd
	'xStr = xStr & " ORDER BY [店舗CD]"
	

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetOuenSakiTenpoList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetOuenSakiTenpoList = True
	
End Function

Function afGetKintaiShimeGatsudo(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vShainKbn, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetKintaiShimeGatsudo
'*	機能概要		: 勤怠締データの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByVal vShainKbn    :社員区分(0:社員,1:パート,2:アルバイト)(IN)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode
    	
	afGetKintaiShimeGatsudo = False
	
	'SQL文
	xStr = "SELECT"
	If CLng(vShainKbn) = 0 Then
		xStr = xStr & " 締年月度"
	Else
		xStr = xStr & " 締年月度PA AS 締年月度"
	End If
	xStr = xStr & " FROM B_勤怠締F"
	xStr = xStr & " WHERE ((企業CD = " & vKigyoCd & " AND 店舗CD = " & vTenpoCd & ")"
	xStr = xStr & " OR (EXISTS (SELECT * FROM M_店舗 LEFT JOIN M_企業修正 AS ＦＣ設定 ON ＦＣ設定.企業CD = M_店舗.FCｵｰﾅｰ企業CD"
	xStr = xStr & "  WHERE B_勤怠締F.企業CD = (CASE WHEN ＦＣ設定.ＦＣ店舗設定 = 1 THEN M_店舗.FCｵｰﾅｰ企業CD ELSE M_店舗.企業CD END)"
	xStr = xStr & "    AND B_勤怠締F.店舗CD = 0"
	xStr = xStr & "    AND M_店舗.企業CD = " & vKigyoCd
	xStr = xStr & "    AND M_店舗.店舗CD = " & vTenpoCd & " ))"
	xStr = xStr & ")"
	If CLng(vShainKbn) = 0 Then
		xStr = xStr & " AND 締年月度 IS NOT NULL"
		xStr = xStr & " AND 締年月度 <> ''"
		xStr = xStr & " ORDER BY 締年月度 DESC"
	Else
		xStr = xStr & " AND 締年月度PA IS NOT NULL"
		xStr = xStr & " AND 締年月度PA <> ''"
		xStr = xStr & " ORDER BY 締年月度PA DESC"
	End If
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKintaiShimeGatsudo(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetKintaiShimeGatsudo = True
	
End Function

Function afGetOuenList(ByVal vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rListTbl(), ByRef rResult)
'************************************************************************
'*	関数名			: Function afGetOuenList
'*	機能概要		: 応援データリストの取得処理
'*	引数			: ByVal vPageHoukou  :0:初回,1:次ページ,2:前ページ(IN)
'*					: ByVal vMax         :1ページ最大表示件数(IN)
'*					: ByRef rRcdNumber   :検索開始レコード位置(IN/OUT)
'*					: ByRef rRcdCount    :検索結果レコード数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*					: ByRef rResult      :検索結果(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署管理単位対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xGetsudoYM			'月度
Dim xColShimeDay
Dim xColGatsudoFlg
Dim xGatsudoPrev
Dim xGatsudoNext
Dim xDate				'年月日
Dim xKintaiShuseiKbn	'勤怠修正区分
Dim xShimeDayS
Dim xShimeDayPA
    	
	afGetOuenList = False
	
	If apintSearchJyoken = 1 Then
		'月度
		xGetsudoYM = apstrYear & "/" & apstrMonth
		If apintShowShainKbn = 1 Then
			xColShimeDay = "[VM_店舗別勤怠設定].[締日PA]"
			xColGatsudoFlg = "[VM_店舗別勤怠設定].[月度ﾌﾗｸﾞPA]"
		Else
			xColShimeDay = "[VM_店舗別勤怠設定].[締日]"
			xColGatsudoFlg = "[VM_店舗別勤怠設定].[月度ﾌﾗｸﾞ]"
		End If
		xGatsudoPrev = Datepart("yyyy",DateAdd("m", -1, xGetsudoYM)) & "/" & right("0" & Datepart("m",DateAdd("m", -1, xGetsudoYM)),2)
		xGatsudoNext = Datepart("yyyy",DateAdd("m", 1, xGetsudoYM)) & "/" & right("0" & Datepart("m",DateAdd("m", 1, xGetsudoYM)),2)
	Else
		'日付
		xDate = apstrYear & "/" & apstrMonth & "/" & apstrDay
	End If
	
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		If Not(afGetKintaiShuseiKbn(Session("WK_ComCd"), Session("WK_BrcCd"), xKintaiShuseiKbn)) Then
			Exit Function
		End If
	End if
	If apintOnlyError = 1 Then
		'締日取得
		If Not(afGetKintaiShimeDay(Session("WK_ComCd"), 0, 0, xShimeDayS)) Then
			Exit Function
		End If
		If Not(afGetKintaiShimeDay(Session("WK_ComCd"), 0, 1, xShimeDayPA)) Then
			Exit Function
		End If
	End if
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [B_応援F].[企業CD]"
	xStr = xStr & ",[B_応援F].[社員CD]"
	xStr = xStr & ",[B_応援F].[年月日]"
	xStr = xStr & ",[B_応援F].[応援開始時間]"
	xStr = xStr & ",[B_応援F].[応援終了時間]"
	xStr = xStr & ",Right([B_応援F].[年月日], 5) AS 日付"
	xStr = xStr & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [B_応援F].[年月日])"
	xStr = xStr & " THEN 'colorHoliday'"
	xStr = xStr & " ELSE 'colorWeekday' + CAST(DATEPART(w, CAST([B_応援F].[年月日] AS DATETIME)) AS VARCHAR)"
	xStr = xStr & " END AS cssclass"
	xStr = xStr & ",LEFT(DATENAME(w, CAST([B_応援F].[年月日] AS DATETIME)), 1) AS 曜日"
	xStr = xStr & ",ISNULL([M_社員].[氏名], '') AS 氏名"
	xStr = xStr & ",ISNULL(応援元店舗.[店舗名称], '') AS 応援元店舗名"
	xStr = xStr & ",ISNULL([M_店舗].[店舗名称], '') AS 応援先店舗名"
	xStr = xStr & ",ISNULL([M_部署].[部署名称], '') AS 応援先部署名"
	xStr = xStr & ",ISNULL([B_応援F].[実労働時間], 0) AS 応援時間"
	xStr = xStr & ",ISNULL([M_社員].[社員区分], 0) AS 社員区分"
	xStr = xStr & ",[M_社員].[交通費] AS 社員交通費"
	xStr = xStr & ",CASE WHEN VM_店舗別勤怠設定.交通費加算区分 = 1 THEN B_勤怠ｻﾌﾞF.交通費 ELSE 0 END AS 自店交通費"
    xStr = xStr & ",ISNULL([VM_店舗別勤怠設定].[時間表示方法], 1) AS 時間表示方法"
	xStr = xStr & ",M_店舗部署設定.部署CD"
	xStr = xStr & ",ISNULL([VM_店舗別勤怠設定].[部署管理単位], 0) AS 部署管理単位"
    
	'FROM句
	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " INNER JOIN [B_勤怠F]"
	xStr = xStr & "  ON [B_勤怠F].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [B_勤怠F].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " AND [B_勤怠F].[年月日] = [B_応援F].[年月日]"
	xStr = xStr & " INNER JOIN [B_勤怠ｻﾌﾞF]"
	xStr = xStr & "  ON [B_勤怠ｻﾌﾞF].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[年月日] = [B_応援F].[年月日]"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "  ON [M_社員].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_社員].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "  ON [M_店舗].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [B_応援F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_部署]"
	xStr = xStr & "  ON [M_部署].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_部署].[部署CD] = [B_応援F].[部署CD]"
	xStr = xStr & " LEFT JOIN [M_店舗] AS 応援元店舗"
	xStr = xStr & "  ON 応援元店舗.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " AND 応援元店舗.[店舗CD] = [B_勤怠F].[店舗CD]"
	If Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO) Then
		xStr = xStr & " LEFT JOIN ("
		xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, Session("WK_ComCd"), Session("LogonId"))
		xStr = xStr & ") TMP_店舗"
		Select Case apintInputTenpo
		Case 1	'応援元
			xStr = xStr & "  ON TMP_店舗.企業CD = 応援元店舗.[企業CD]"
			xStr = xStr & " AND TMP_店舗.店舗CD = 応援元店舗.[店舗CD]"
		Case 2	'応援先
			xStr = xStr & "  ON TMP_店舗.企業CD = [B_応援F].[企業CD]"
			xStr = xStr & " AND TMP_店舗.店舗CD = [B_応援F].[店舗CD]"
		End Select
	End If

	xStr = xStr & " LEFT JOIN VM_店舗別勤怠設定"
	xStr = xStr & " ON  [B_応援F].[企業CD] = [VM_店舗別勤怠設定].[企業CD]"
	xStr = xStr & " AND [B_応援F].[店舗CD] = [VM_店舗別勤怠設定].[店舗CD]"

	xStr = xStr & " LEFT JOIN [M_店舗部署設定]"
	xStr = xStr & " ON [B_応援F].[企業CD] = [M_店舗部署設定].[企業CD]"
	xStr = xStr & " AND [B_応援F].[店舗CD] = [M_店舗部署設定].[店舗CD]"
	xStr = xStr & " AND [B_応援F].[部署CD] = [M_店舗部署設定].[部署CD]"


	'WHERE句
	xStr = xStr & " WHERE [B_応援F].[企業CD] = " & apstrKigyo
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		Select Case apintInputTenpo
		Case 1	'応援元
			xStr = xStr & " AND 応援元店舗.[店舗CD] = " & apstrTenpo
		Case 2	'応援先
			xStr = xStr & " AND [B_応援F].[店舗CD] = " & apstrTenpo
		End Select
		If xKintaiShuseiKbn = 1 Then
			xStr = xStr & " AND [M_社員].[社員区分] <> 0"
		End If
	Else
		xStr = xStr &     " AND 表示切替日 >= '" & apstrKitenDay & "'"
		If apstrTenpo <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & apstrTenpo & ")"
		End If
	End if

    'エラーのみ表示：未選択
	If apintOnlyError = 0 Then
		If apintSearchJyoken = 1 Then
			'月度
			xStr = xStr & " AND [B_応援F].[年月日] >= "
			xStr = xStr & " (CASE " & xColShimeDay & " WHEN 99 THEN '" & xGetsudoYM & "/01'"
			xStr = xStr & "  ELSE CASE " & xColGatsudoFlg & " WHEN 0"
			xStr = xStr & "   THEN REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, 1, CAST('" & xGetsudoYM & "/' + CAST(" & xColShimeDay & " AS VARCHAR) AS DATETIME)), 111), 10), '-', '/')"
			xStr = xStr & "   ELSE REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, 1, CAST('" & xGatsudoPrev & "/' + CAST(" & xColShimeDay & " AS VARCHAR) AS DATETIME)), 111), 10), '-', '/')"
			xStr = xStr & "   END"
			xStr = xStr & "  END"
			xStr = xStr & " )"
			xStr = xStr & " AND [B_応援F].[年月日] <= "
			xStr = xStr & " (CASE " & xColShimeDay & " WHEN 99 THEN REPLACE(LEFT(CONVERT(VARCHAR, DATEADD(dd, -1, CAST('" & xGatsudoNext & "/01' AS DATETIME)), 111), 10), '-', '/')"
			xStr = xStr & "  ELSE CASE " & xColGatsudoFlg & " WHEN 0"
			xStr = xStr & "   THEN '" & xGatsudoNext & "/' + RIGHT('0' + CAST(" & xColShimeDay & " AS VARCHAR), 2)"
			xStr = xStr & "   ELSE '" & xGetsudoYM & "/' + RIGHT('0' + CAST(" & xColShimeDay & " AS VARCHAR), 2)"
			xStr = xStr & "   END"
			xStr = xStr & "  END"
			xStr = xStr & " )"
		Else
			'日付
			xStr = xStr & " AND [B_応援F].[年月日] = '" & xDate & "'"
		End If
		Select Case apintShowShainKbn
		Case 0	'社員
			xStr = xStr & " AND [M_社員].[社員区分] = 0"
		Case 1	'PA
			xStr = xStr & " AND [M_社員].[社員区分] <> 0"
		Case 9	'全員
		End Select
		If apstrJyugyoin <> "" Then
			xStr = xStr & " AND [B_応援F].[社員CD] = " & apstrJyugyoin
		End If
		

	Else
		'エラーのみ表示
        '不明データを含めないの場合は、応援不明データは非表示
         If (apintOuenError = 2) Then
           xStr = xStr & " AND [B_応援F].[実労働時間] = 0"
        Else
            xStr = xStr & " AND ([B_応援F].[実労働時間] = 0"
		    xStr = xStr & " OR  "
		    xStr = xStr & "     ISNULL(VM_店舗別勤怠設定.部署管理単位, 0) = 1"
		    xStr = xStr & "     AND M_店舗部署設定.部署CD IS NULL"
		    xStr = xStr & "     AND B_応援F.年月日 >= '" & apintOuenDateF & "'"
		    xStr = xStr & "     AND B_応援F.年月日 <= '" & apintOuenDateT & "'"
		    xStr = xStr & " ) "
        End If
	
		xStr = xStr & " AND [B_応援F].[年月日] > CASE WHEN M_社員.社員区分 = 0 THEN '" & xShimeDayS & "' ELSE '" & xShimeDayPA & "' END"
    
    End If
	Select Case apintSortOrder
	Case 1	'日付順
		xStr = xStr & " ORDER BY [B_応援F].[年月日],[B_応援F].[社員CD],[B_応援F].[店舗CD],[B_応援F].[部署CD]"
	Case 2	'従業員順
		xStr = xStr & " ORDER BY [B_応援F].[社員CD],[B_応援F].[年月日],[B_応援F].[店舗CD],[B_応援F].[部署CD]"
	End Select
	
    rResult = cfSelectPageData_CPT(xStr, Nothing, vPageHoukou, vMax, rRcdNumber, rRcdCount, rListTbl, "afGetOuenList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)

    Select Case rResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        'SQL_SUCCESS
    Case SQL_DATA_NONE
        'データなし
        apstrMessage = MSG_INF007
		rRcdNumber = 0
		rRcdCount = 0
		Erase rListTbl
    Case SQL_DATA_DEL
        apstrMessage = MSG_ERR002
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(rResult) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetOuenList = True
	
End Function

Function afGetOuenData(ByVal vFcMode, ByVal vKigyoCd, ByVal vShainCd, ByVal vNengappi, ByVal vOuenTimeFrom, ByVal vOuenTimeTo, ByRef rListTbl(), ByRef rIsEditable_Busho)
'************************************************************************
'*	関数名			: Function afGetOuenData
'*	機能概要		: 応援データの取得処理
'*	引数			: ByVal vFcMode      :FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)(IN)
'*					: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vShainCd     :社員CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByVal vOuenTimeFrom:開始時刻(IN)
'*					: ByVal vOuenTimeTo  :終了時刻(IN)
'*					: ByRef rListTbl     :応援データ(OUT)
'*					: ByRef rIsEditable_Busho     :編集可否（部署）(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.6.8   応援交通費対応 by 田中
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xListCnt
Dim xResultCode
    	
	afGetOuenData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [B_応援F].[年月日]"
	xStr = xStr & ",LEFT(DATENAME(w, CAST([B_応援F].[年月日] AS DATETIME)), 1) AS 曜日"
	xStr = xStr & ",応援元店舗.[店舗CD] AS 応援元店舗CD"
	xStr = xStr & ",ISNULL(応援元店舗.[店舗名称], '') AS 応援元店舗名"
	xStr = xStr & ",[B_応援F].[社員CD]"
	xStr = xStr & ",ISNULL([M_社員].[氏名], '') AS 氏名"
	xStr = xStr & ",[B_応援F].[応援交通費]"
	xStr = xStr & ",[B_応援F].[交通費支払元]"
	xStr = xStr & ",応援先TMP店舗.表示順 AS 応援先店舗"
	xStr = xStr & ",[B_応援F].[店舗CD] AS 応援先店舗CD"
	xStr = xStr & ",ISNULL([M_店舗].[店舗名称], '') AS 応援先店舗名"
	xStr = xStr & ",Right('00000000'+Convert(varchar,M_部署.企業CD),8) + Right('0000'+Convert(varchar,M_部署.部署CD), 4) AS 応援先部署"
	xStr = xStr & ",ISNULL([M_部署].[部署名称], '') AS 応援先部署名"
	xStr = xStr & ",[応援開始時間]"
	xStr = xStr & ",[応援終了時間]"
	xStr = xStr & ",B_勤怠ｻﾌﾞF.交通費 AS 自店交通費"
	xStr = xStr & ",CASE WHEN 新交通費開始日 > [B_応援F].[年月日] THEN M_社員.交通費 ELSE M_社員.新交通費 END AS 社員交通費"
	xStr = xStr & ",M_社員.交通費区分 AS 交通費区分"
	xStr = xStr & ",M_勤怠基本.交通費加算区分 AS 交通費加算区分"
	xStr = xStr & ",B_勤怠修正F.交通費変更フラグ "
	xStr = xStr & ",B_応援F.応援交通費変更フラグ "
	xStr = xStr & ",B_応援F.交通費支払元変更フラグ "

	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " INNER JOIN [B_勤怠F]"
	xStr = xStr & "  ON [B_勤怠F].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [B_勤怠F].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " AND [B_勤怠F].[年月日] = [B_応援F].[年月日]"
	xStr = xStr & " INNER JOIN [B_勤怠ｻﾌﾞF]"
	xStr = xStr & "  ON [B_勤怠ｻﾌﾞF].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[年月日] = [B_応援F].[年月日]"
    xStr = xStr & " LEFT JOIN [M_店舗] AS FC判定用店舗"
	xStr = xStr & "   ON FC判定用店舗.[企業CD] = [B_勤怠F].[企業CD]"
    xStr = xStr & "  AND FC判定用店舗.[店舗CD] = [B_勤怠F].[店舗CD]"
    xStr = xStr & " LEFT JOIN [M_企業修正] AS FC判定用企業修正"
	xStr = xStr & "   ON FC判定用企業修正.[企業CD] = FC判定用店舗.[FCｵｰﾅｰ企業CD]"
	xStr = xStr & "  AND FC判定用企業修正.FC店舗設定 = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = ISNULL(FC判定用企業修正.[企業CD], [B_応援F].[企業CD])" 
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "  ON [M_社員].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_社員].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "  ON [M_店舗].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [B_応援F].[店舗CD]"
	xStr = xStr & " LEFT JOIN (" & cfGetTenpoSelectSqlSubQuery(vFcMode, Session("wk_ComCd"), Session("LogonId")) & ") AS 応援先TMP店舗"

	xStr = xStr & "  ON 応援先TMP店舗.[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND 応援先TMP店舗.[店舗CD] = [B_応援F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_部署]"
	xStr = xStr & "  ON [M_部署].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_部署].[部署CD] = [B_応援F].[部署CD]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & " AS 応援元店舗"
	xStr = xStr & "  ON 応援元店舗.[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " AND 応援元店舗.[店舗CD] = [B_勤怠F].[店舗CD]"

	xStr = xStr & " LEFT JOIN [B_勤怠修正F]"
	xStr = xStr & "  ON [B_応援F].[企業CD] = [B_勤怠修正F].[企業CD]"
	xStr = xStr & " AND [B_応援F].[社員CD] = [B_勤怠修正F].[社員CD]"
	xStr = xStr & " AND [B_応援F].[年月日] = [B_勤怠修正F].[年月日]"


	xStr = xStr & " WHERE [B_応援F].[企業CD] = " & vKigyoCd
	xStr = xStr & " AND [B_応援F].[社員CD] = " & vShainCd
	xStr = xStr & " AND [B_応援F].[年月日] = '" & vNengappi & "'"
	xStr = xStr & " AND [B_応援F].[応援開始時間] = '" & vOuenTimeFrom & "'"
	xStr = xStr & " AND [B_応援F].[応援終了時間] = '" & vOuenTimeTo & "'"
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, rListTbl, "afGetOuenData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '応援先店舗の表示順
        If IsNull(apOuenDataTbl(8, 0)) Then
            rIsEditable_Busho = False
        Else
            rIsEditable_Busho = True
        End If
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afGetOuenData = True
	
End Function

Function afGetOuenNewData(ByVal vFcMode, ByVal vKigyoCd, ByVal vJyugyoin, ByVal vNengappi, ByVal vTenpoCd, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetOuenNewData
'*	機能概要		: 応援データの取得処理
'*	引数			: ByVal vFcMode      :FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)(IN)
'*					: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vShainCd     :社員CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByVal vTenpoCd     :応援元店舗CD(IN)
'*					: ByRef rListTbl     :応援データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 新規登録時、応援先店舗切替時に応援ﾃﾞｰﾀ情報取得
'*	     			: 登録済みの応援ﾃﾞｰﾀがない場合に取得
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xStr
Dim xResultCode
    	
	afGetOuenNewData = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " [B_勤怠ｻﾌﾞF].[企業CD] AS 企業CD"
	xStr = xStr & ",[B_勤怠ｻﾌﾞF].[社員CD] AS 社員CD"
	xStr = xStr & ",[B_勤怠ｻﾌﾞF].[年月日] AS 年月日"
	xStr = xStr & ",[B_勤怠ｻﾌﾞF].[交通費] AS 自店交通費"
	xStr = xStr & ",CASE WHEN 新交通費開始日 > [B_勤怠ｻﾌﾞF].[年月日] THEN M_社員.交通費 ELSE M_社員.新交通費 END AS 社員交通費"
	xStr = xStr & ",[M_社員].[交通費区分] AS 交通費区分"
	xStr = xStr & ",CASE WHEN [M_店舗].[FCｵｰﾅｰ企業CD]<>0 AND IsNull([M_企業修正].[ＦＣ店舗設定],0) = 1 "
	xStr = xStr & " THEN (SELECT [M_勤怠基本].[交通費加算区分] FROM [M_勤怠基本] WHERE [M_勤怠基本].[企業CD]=[M_店舗].[FCｵｰﾅｰ企業CD]) "
	xStr = xStr & " ELSE (SELECT [M_勤怠基本].[交通費加算区分] FROM [M_勤怠基本] WHERE [M_勤怠基本].[企業CD] = " & vKigyoCd & ") END AS 交通費加算区分"
	xStr = xStr & ",[M_店舗].[店舗CD] AS 店舗CD"

	xStr = xStr & ",B_勤怠修正F.交通費変更フラグ "

	xStr = xStr & " FROM [B_勤怠ｻﾌﾞF]"
	xStr = xStr & " INNER JOIN [M_社員]"
	xStr = xStr & "  ON [M_社員].[企業CD] = [B_勤怠ｻﾌﾞF].[企業CD]"
	xStr = xStr & " AND [M_社員].[社員CD] = [B_勤怠ｻﾌﾞF].[社員CD]"
	xStr = xStr & " INNER JOIN [M_店舗]"
	xStr = xStr & "  ON [M_店舗].[企業CD] = [B_勤怠ｻﾌﾞF].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_企業修正]"
	xStr = xStr & "  ON [M_企業修正].[企業CD] = ISNULL([M_店舗].[FCｵｰﾅｰ企業CD], [M_店舗].[企業CD])"

	xStr = xStr & " LEFT JOIN [B_勤怠修正F]"
	xStr = xStr & "  ON [B_勤怠ｻﾌﾞF].[企業CD] = [B_勤怠修正F].[企業CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[社員CD] = [B_勤怠修正F].[社員CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[年月日] = [B_勤怠修正F].[年月日]"


	xStr = xStr & " WHERE [B_勤怠ｻﾌﾞF].[企業CD] = " & vKigyoCd
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[社員CD] = '" & vJyugyoin & "'"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[年月日] = '" & vNengappi & "'"

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetOuenNewData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	
	afGetOuenNewData = True
	
End Function

Function afGetTatenOuenDataCnt(ByVal vFcMode, ByVal vKigyoCd, ByVal vJyugyoin, ByVal vNengappi, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetTatenOuenDataCnt
'*	機能概要		: 他店応援データ件数の取得処理
'*	引数			: ByVal vFcMode      :FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)(IN)
'*					: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vShainCd     :社員CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByRef rListCnt     :他店応援データ数(OUT)
'*					: ByRef rListTbl     :他店応援データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 他店応援ﾃﾞｰﾀ件数情報取得
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xStr
Dim xResultCode
    	
	afGetTatenOuenDataCnt = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [B_応援F].[店舗CD] AS 応援先店舗CD"
	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " WHERE [B_応援F].[企業CD] = " & vKigyoCd
	xStr = xStr & " AND [B_応援F].[社員CD] = " & vJyugyoin
	xStr = xStr & " AND [B_応援F].[年月日] = '" & vNengappi & "'"
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetTatenOuenDataCnt(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	afGetTatenOuenDataCnt = True
	
End Function

Function afGetKintaiList(ByVal vKigyoCd, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetKintaiList
'*	機能概要		: 勤怠基本データの取得処理
'*					: ByVal vKigyoCd     :企業CD(IN)
'*					: ByRef rListCnt     :勤怠基本データ数(OUT)
'*					: ByRef rListTbl     :勤怠基本データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 応援入力新規登録時に交通費加算区分を取得
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xStr
Dim xResultCode
    	
	afGetKintaiList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_勤怠基本].[企業CD] AS 企業CD"
	xStr = xStr & ",[M_勤怠基本].[交通費加算区分] AS 交通費加算区分"
	xStr = xStr & ",[M_勤怠基本].[交通費支払元] AS 交通費支払元"
	xStr = xStr & " FROM [M_勤怠基本]"
	xStr = xStr & " WHERE [M_勤怠基本].[企業CD] = " & vKigyoCd

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKintaiList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = Replace(MSG_INF005, "{0}", "勤怠基本")
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetKintaiList = True
	
End Function

Function afGetSyainList(ByVal vKigyoCd, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetSyainList
'*	機能概要		: 社員データの取得処理
'*					: ByVal vKigyoCd     :企業CD(IN)
'*					: ByRef rListCnt     :社員データ数(OUT)
'*					: ByRef rListTbl     :社員データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 応援入力新規登録時、交通費区分を取得
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xStr
Dim xResultCode
    	
	afGetSyainList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [社員CD]"
	xStr = xStr & ",[交通費区分]"
	xStr = xStr & " FROM [M_社員]"
	xStr = xStr & " WHERE [企業CD] = " & vKigyoCd
	xStr = xStr & " AND [M_社員].[応援区分] = 1"
	xStr = xStr & " AND EXISTS"
	xStr = xStr & "(SELECT * FROM [B_勤怠F]"
	xStr = xStr & " WHERE [B_勤怠F].[企業CD] = [M_社員].[企業CD]"
	xStr = xStr & " AND [B_勤怠F].[社員CD] = [M_社員].[社員CD]"
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY [社員CD]"

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetSyainList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0    
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetSyainList = True
	
End Function

Function afGetGatsudoDay(ByVal vKigyoCd, ByVal vNengappi, ByVal vShowShainKbn, _
			ByRef rShimeDay, ByRef rGatsudoFlg, ByRef rGetsudoYM, ByRef rBeginDay, ByRef rEndDay)
'************************************************************************
'*	関数名			: Function afGetGatsudoDay
'*	機能概要		: 締日・月度フラグ・月度・月度開始日・月度終了日の取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByVal vShowShainKbn:表示従業員(0:社員,1:PA,9:全て)(IN)
'*					: ByRef rShimeDay    :締日(OUT)
'*					: ByRef rGatsudoFlg  :月度フラグ(OUT)
'*					: ByRef rGetsudoYM   :月度(OUT)
'*					: ByRef rBeginDay    :月度開始日(OUT)
'*					: ByRef rEndDay      :月度終了日(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ
	
	afGetGatsudoDay = False
	
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(vKigyoCd, 0, xKintaiKihonCnt, xKintaiKihonTbl)) Then
		Exit Function
	End If
	
	If vShowShainKbn = 1 Then
		rShimeDay	= Right("00" & xKintaiKihonTbl(2,0),2)	'締日PA
		rGatsudoFlg	= CLng(xKintaiKihonTbl(3,0))			'月度ﾌﾗｸﾞPA
	Else
		rShimeDay	= Right("00" & xKintaiKihonTbl(0,0),2)	'締日
		rGatsudoFlg	= CLng(xKintaiKihonTbl(1,0))			'月度ﾌﾗｸﾞ
	End If
	
	'月度の取得
	Call csGetGetudo(vNengappi, rShimeDay ,rGatsudoFlg, rGetsudoYM)
	'月度開始日、終了日の取得
	Call csGetGetudoDate(rGetsudoYM, rShimeDay, rGatsudoFlg, rBeginDay, rEndDay)
	
	afGetGatsudoDay = True
	
End Function

Function afGetKintaiShimeDay(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vShainKbn, ByRef rEndDay)
'************************************************************************
'*	関数名			: Function afGetKintaiShimeDay
'*	機能概要		: 勤怠締日の取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByVal vShainKbn    :社員区分(0:社員,1:パート,2:アルバイト)(IN)
'*					: ByRef rEndDay      :勤怠締日(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKintaiKihonCnt			'勤怠基本データ数
Dim xKintaiKihonTbl()		'勤怠基本データ
Dim xKintaiShimeCnt			'勤怠締データ数
Dim xKintaiShimeTbl()		'勤怠締データ
Dim xBeginDay
	
	afGetKintaiShimeDay = False
	
	rEndDay = "1900/01/01"
	
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(vKigyoCd, vTenpoCd, xKintaiKihonCnt, xKintaiKihonTbl)) Then
		Exit Function
	End If
	'勤怠締データ取得
	If Not(afGetKintaiShimeGatsudo(vKigyoCd, vTenpoCd, vShainKbn, xKintaiShimeCnt, xKintaiShimeTbl)) Then
		Exit Function
	End If
	If xKintaiShimeCnt > 0 Then
		If vShainKbn = 0 Then
			Call csGetGetudoDate(xKintaiShimeTbl(0, 0), CLng(xKintaiKihonTbl(0, 0)), CLng(xKintaiKihonTbl(1, 0)), xBeginDay, rEndDay)
		Else
			Call csGetGetudoDate(xKintaiShimeTbl(0, 0), CLng(xKintaiKihonTbl(2, 0)), CLng(xKintaiKihonTbl(3, 0)), xBeginDay, rEndDay)
		End If
	End If
	
	afGetKintaiShimeDay = True

End Function


'************************************************************************
'*----- チェック関連
'************************************************************************

Function afCheckKintaiShime(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vShainKbn, ByVal vNengappi, ByRef rIsEditable)
'************************************************************************
'*	関数名			: Function afCheckKintaiShime
'*	機能概要		: 勤怠締チェック
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByVal vShainKbn    :社員区分(0:社員,1:パート,2:アルバイト)(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByRef rIsEditable  :編集可否(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKintaiKihonCnt
Dim xKintaiKihonTbl()
Dim xKintaiShimeCnt
Dim xKintaiShimeTbl()
Dim xBeginDay
Dim xEndDay
	
	afCheckKintaiShime = False
	
	rIsEditable = True
	
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(vKigyoCd, vTenpoCd, xKintaiKihonCnt, xKintaiKihonTbl)) Then
		rIsEditable = False
		Exit Function
	End If
	'勤怠締データ取得
	If Not(afGetKintaiShimeGatsudo(vKigyoCd, vTenpoCd, vShainKbn, xKintaiShimeCnt, xKintaiShimeTbl)) Then
		rIsEditable = False
		Exit Function
	End If
	
	If xKintaiKihonCnt > 0 And xKintaiShimeCnt > 0 Then
		Call asOutputDebugModeLogMessage("締年月度 = [" & xKintaiShimeTbl(0, 0) & "]")
		If vShainKbn = 0 Then
			Call csGetGetudoDate(xKintaiShimeTbl(0, 0), CLng(xKintaiKihonTbl(0, 0)), CLng(xKintaiKihonTbl(1, 0)), xBeginDay, xEndDay)
		Else
			Call csGetGetudoDate(xKintaiShimeTbl(0, 0), CLng(xKintaiKihonTbl(2, 0)), CLng(xKintaiKihonTbl(3, 0)), xBeginDay, xEndDay)
		End If
		If xEndDay >= vNengappi Then
			rIsEditable = False
			asOutputDebugModeLogMessage("勤怠締済：" & xEndDay & ">" & vNengappi)
		End If
	End If
	
	afCheckKintaiShime = True
	
End Function

Function afCheckKintaiControl(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vShainKbn, ByVal vNengappi, ByRef rIsEditable)
'************************************************************************
'*	関数名			: Function afCheckKintaiControl
'*	機能概要		: 勤怠入力制御マスタチェック
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByVal vShainKbn    :社員区分(0:社員,1:パート,2:アルバイト)(IN)
'*					: ByVal vNengappi    :年月日(IN)
'*					: ByRef rIsEditable  :編集可否(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKintaiControlCnt
Dim xKintaiControlTbl()
	
	afCheckKintaiControl = False
	
	rIsEditable = True
	
	'勤怠コントロールマスタ取得
	If Not(afGetKintaiControl(vKigyoCd, vTenpoCd, vShainKbn, xKintaiControlCnt, xKintaiControlTbl)) Then
		rIsEditable = False
		Exit Function
	End If
	
	If xKintaiControlCnt > 0 Then
		Select Case CLng(xKintaiControlTbl(3, 0))	'区分
		Case 1	'日数指定
			If CStr(DateAdd("y", -1 * CLng(xKintaiControlTbl(4, 0)), Date())) >= vNengappi Then
				rIsEditable = False
				asOutputDebugModeLogMessage("入力制御(日数)：" & CLng(xKintaiControlTbl(4, 0)) & ">" & vNengappi)
			End if
		Case 2	'日付指定
			If CStr(xKintaiControlTbl(5, 0)) >= vNengappi Then
				rIsEditable = False
				asOutputDebugModeLogMessage("入力制御(日付)：" & CStr(xKintaiControlTbl(5, 0)) & ">=" & vNengappi)
			End if
		End Select
	End If
	
	afCheckKintaiControl = True
	
End Function

Function afCheckModifyByTenpo(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vShainKbn, ByRef rIsEditable)
'************************************************************************
'*	関数名			: Function afCheckModifyByTenpo
'*	機能概要		: WEB修正区分チェック
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByVal vShainKbn    :社員区分(0:社員,1:パート,2:アルバイト)(IN)
'*					: ByRef rIsEditable  :編集可否(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xKintaiKihonCnt
Dim xKintaiKihonTbl()
	
	afCheckModifyByTenpo = False
	
	rIsEditable = True
	
	'勤怠基本マスタ取得
	If Not(afGetKintaiKihon(vKigyoCd, vTenpoCd, xKintaiKihonCnt, xKintaiKihonTbl)) Then
		rIsEditable = False
		Exit Function
	End If
	
	If xKintaiKihonCnt > 0 And Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		Select Case CLng(xKintaiKihonTbl(5, 0))
		Case 0	'修正可
		Case 1	'P/Aのみ修正可
			If vShainKbn = 0 Then
				rIsEditable = False
				asOutputDebugModeLogMessage("WEB修正区分：" & xKintaiKihonTbl(5, 0))
			End If
		Case 2	'修正不可
			rIsEditable = False
			asOutputDebugModeLogMessage("WEB修正区分：" & xKintaiKihonTbl(5, 0))
		End Select
	End If
	
	afCheckModifyByTenpo = True
	
End Function


'************************************************************************
'*----- 主に更新系
'************************************************************************

Function afInsertCurrent(ByVal vlngKigyoCd, ByVal vintShainCd, ByVal vstrNengappi, ByVal vlngJitenKotuhi)
'************************************************************************
'*	関数名			: Function afInsertCurrent
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fの追加処理(現在データ)
'*	引数			: ByVal vlngKigyoCd  :企業CD(IN)
'*					: ByVal vintShainCd  :社員CD(IN)
'*					: ByVal vstrNengappi :年月日(IN)
'*					: ByVal vlngJitenKotuhi :自店交通費(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	更新履歴		: Rev 15.6.8   応援交通費対応 by 田中
'************************************************************************
	
	afInsertCurrent = False
	
	If Not(afInsertCurrentKintaiData(vlngKigyoCd, vintShainCd, vstrNengappi, vlngJitenKotuhi)) Then
		Exit Function
	End If
	If Not(afInsertCurrentOuenData(vlngKigyoCd, vintShainCd, vstrNengappi, vlngJitenKotuhi)) Then
		Exit Function
	End If
	
	afInsertCurrent = True
	
End Function

Function afInsertCurrentKintaiData(ByVal vlngKigyoCd, ByVal vintShainCd, ByVal vstrNengappi, ByVal vlngJitenKotuhi)
'************************************************************************
'*	関数名			: Function afInsertCurrentKintaiData
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fの追加処理(現在の勤怠データ)
'*	引数			: ByVal vlngKigyoCd  :企業CD(IN)
'*					: ByVal vintShainCd  :社員CD(IN)
'*					: ByVal vstrNengappi :年月日(IN)
'*					: ByVal vlngJitenKotuhi :自店交通費(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 14.11.28 B_勤怠Fの退勤時間なく応援入力された場合のエラー対応 by tamura
'*                  : Rev 15.6.8   応援交通費対応 by 田中
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xResultCode
    	
	afInsertCurrentKintaiData = False
	
	'SQL文
	xStr = "INSERT INTO [WB_勤怠ﾃﾞｰﾀ更新F]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[対象ﾌﾗｸﾞ]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[確認ﾌﾗｸﾞ]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[FCｵｰﾅｰ企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[氏名]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[部署CD]"
	xStr = xStr & ",[業態CD]"
	xStr = xStr & ",[勤務区分]"
	xStr = xStr & ",[打刻出勤時間]"
	xStr = xStr & ",[打刻退勤時間]"
	xStr = xStr & ",[打刻休憩1開始時間]"
	xStr = xStr & ",[打刻休憩1終了時間]"
	xStr = xStr & ",[打刻休憩2開始時間]"
	xStr = xStr & ",[打刻休憩2終了時間]"
	xStr = xStr & ",[打刻休憩3開始時間]"
	xStr = xStr & ",[打刻休憩3終了時間]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & ",[休憩1開始時間]"
	xStr = xStr & ",[休憩1終了時間]"
	xStr = xStr & ",[休憩2開始時間]"
	xStr = xStr & ",[休憩2終了時間]"
	xStr = xStr & ",[休憩3開始時間]"
	xStr = xStr & ",[休憩3終了時間]"
	xStr = xStr & ",[実労働時間]"
	xStr = xStr & ",[単価1時間]"
	xStr = xStr & ",[単価2時間]"
	xStr = xStr & ",[単価3時間]"
	xStr = xStr & ",[単価4時間]"
	xStr = xStr & ",[休憩1時間]"
	xStr = xStr & ",[休憩2時間]"
	xStr = xStr & ",[休憩3時間]"
	xStr = xStr & ",[ｶｳﾝﾄ1]"
	xStr = xStr & ",[ｶｳﾝﾄ2]"
	xStr = xStr & ",[ｶｳﾝﾄ3]"
	xStr = xStr & ",[交通費区分]"
	xStr = xStr & ",[社員交通費]"
	xStr = xStr & ",[自店交通費]"
	xStr = xStr & ",[交通費加算区分]"
	xStr = xStr & ",[修正ﾌﾗｸﾞ]"
	xStr = xStr & ",[交通費変更フラグ]"
	xStr = xStr & ",[ﾕｰｻﾞID])"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"				'varchar(20)
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"				'varchar(19)
	xStr = xStr & ",1 AS 対象ﾌﾗｸﾞ"										'numeric(1,0)
	xStr = xStr & ",0 AS 応援ﾌﾗｸﾞ"										'numeric(1,0)
	xStr = xStr & ",ISNULL([B_勤怠修正F].[確認ﾌﾗｸﾞ], 0) AS 確認ﾌﾗｸﾞ"	'numeric(1,0)
	xStr = xStr & ",[B_勤怠F].[企業CD] AS 企業CD"						'numeric(8,0)
	xStr = xStr & ",[M_店舗].[FCｵｰﾅｰ企業CD] AS FCｵｰﾅｰ企業CD"			'numeric(8,0)
	xStr = xStr & ",[B_勤怠F].[社員CD] AS 社員CD"						'numeric(8,0)
	xStr = xStr & ",[M_社員].[氏名] AS 氏名"          					'varchar(20)
	xStr = xStr & ",[M_社員].[社員区分] AS 社員区分"					'numeric(1,0)
	xStr = xStr & ",[B_勤怠F].[年月日] AS 年月日"						'varchar(10)
	xStr = xStr & ",[B_勤怠F].[店舗CD] AS 店舗CD"						'numeric(4,0)
	xStr = xStr & ",[B_勤怠F].[部署CD] AS 部署CD"						'numeric(4,0)
	xStr = xStr & ",[M_店舗].[業態CD] AS 業態CD"						'numeric(4,0)
	xStr = xStr & ",[B_勤怠F].[勤務区分] AS 勤務区分"					'numeric(1,0)
	xStr = xStr & ",[B_勤怠F].[打刻出勤時間] AS 打刻出勤時間"			'varchar(16)
	xStr = xStr & ",[B_勤怠F].[打刻退勤時間] AS 打刻退勤時間"			'varchar(16)
	xStr = xStr & ",[B_勤怠F].[打刻休憩1開始時間] AS 打刻休憩1開始時間"	'varchar(16)
	xStr = xStr & ",[B_勤怠F].[打刻休憩1終了時間] AS 打刻休憩1終了時間"	'varchar(16)
	xStr = xStr & ",[B_勤怠F].[打刻休憩2開始時間] AS 打刻休憩2開始時間"	'varchar(16)
	xStr = xStr & ",[B_勤怠F].[打刻休憩2終了時間] AS 打刻休憩2終了時間"	'varchar(16)
	xStr = xStr & ",[B_勤怠F].[打刻休憩3開始時間] AS 打刻休憩3開始時間"	'varchar(16)
	xStr = xStr & ",[B_勤怠F].[打刻休憩3終了時間] AS 打刻休憩3終了時間"	'varchar(16)
	xStr = xStr & ",[B_勤怠F].[出勤時間] AS 出勤時間"					'varchar(5)
	xStr = xStr & ",ISNULL([B_勤怠F].[退勤時間],'') AS 退勤時間"		'varchar(5)
	xStr = xStr & ",[B_勤怠F].[休憩1開始時間] AS 休憩1開始時間"			'varchar(5)
	xStr = xStr & ",[B_勤怠F].[休憩1終了時間] AS 休憩1終了時間"			'varchar(5)
	xStr = xStr & ",[B_勤怠F].[休憩2開始時間] AS 休憩2開始時間"			'varchar(5)
	xStr = xStr & ",[B_勤怠F].[休憩2終了時間] AS 休憩2終了時間"			'varchar(5)
	xStr = xStr & ",[B_勤怠F].[休憩3開始時間] AS 休憩3開始時間"			'varchar(5)
	xStr = xStr & ",[B_勤怠F].[休憩3終了時間] AS 休憩3終了時間"			'varchar(5)
	xStr = xStr & ",[B_勤怠F].[実労働時間] AS 実労働時間"				'money
	xStr = xStr & ",[B_勤怠F].[単価1時間] AS 単価1時間"					'money
	xStr = xStr & ",[B_勤怠F].[単価2時間] AS 単価2時間"					'money
	xStr = xStr & ",[B_勤怠F].[単価3時間] AS 単価3時間"					'money
	xStr = xStr & ",[B_勤怠F].[単価4時間] AS 単価4時間"					'money
	xStr = xStr & ",[B_勤怠F].[休憩1時間] AS 休憩1時間"					'money
	xStr = xStr & ",[B_勤怠F].[休憩2時間] AS 休憩2時間"					'money
	xStr = xStr & ",[B_勤怠F].[休憩3時間] AS 休憩3時間"					'money
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ1] AS ｶｳﾝﾄ1"							'numeric(2,0)
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ2] AS ｶｳﾝﾄ2"							'numeric(2,0)
	xStr = xStr & ",[B_勤怠F].[ｶｳﾝﾄ3] AS ｶｳﾝﾄ3"							'numeric(2,0)
	xStr = xStr & ",[M_社員].[交通費区分] AS 交通費区分"				'numeric(1,0)
	xStr = xStr & ",CASE WHEN 新交通費開始日 > [B_勤怠F].[年月日] THEN M_社員.交通費 ELSE M_社員.新交通費 END AS 社員交通費"				    'numeric(5,0)
    
	xStr = xStr & "," & vlngJitenKotuhi & " AS 自店交通費"				'numeric(5,0)
	xStr = xStr & ",[M_勤怠基本].[交通費加算区分] AS 交通費加算区分"	'numeric(1,0)
	xStr = xStr & ",ISNULL([B_勤怠修正F].[修正ﾌﾗｸﾞ], 0) AS 修正ﾌﾗｸﾞ"	'numeric(1,0)
    
	xStr = xStr & ",CASE WHEN [M_社員].[交通費区分] = 0 THEN "
	xStr = xStr & "     0 "
	xStr = xStr & " ELSE "
	xStr = xStr & "     CASE WHEN [B_勤怠修正F].[交通費変更フラグ] = 1 THEN "
 	xStr = xStr & "         1 "
	xStr = xStr & "     ELSE "
	xStr = xStr & "         CASE WHEN [B_勤怠ｻﾌﾞF].[企業CD] IS NULL THEN "
                                'マスタ交通費との比較
	xStr = xStr & "             CASE WHEN CASE WHEN 新交通費開始日 > [B_勤怠F].[年月日] THEN M_社員.交通費 ELSE M_社員.新交通費 END = " & vlngJitenKotuhi & " THEN "
	xStr = xStr & "                 0 "
	xStr = xStr & "             ELSE "
	xStr = xStr & "                 1 "
	xStr = xStr & "             END "
	xStr = xStr & "         ELSE"
                                'B_勤怠ｻﾌﾞF交通費との比較
	xStr = xStr & "             CASE WHEN [B_勤怠ｻﾌﾞF].[交通費] = " & vlngJitenKotuhi & " THEN "
	xStr = xStr & "                 0 "
	xStr = xStr & "             ELSE "
	xStr = xStr & "                 1 "
	xStr = xStr & "             END "
	xStr = xStr & "         END"
	xStr = xStr & "     END"
	xStr = xStr & " END AS 交通費変更フラグ"                            'numeric(1,0)

	xStr = xStr & ",'" & SESSION("LogonID") & "' AS ﾕｰｻﾞID"				'varchar(8))
	xStr = xStr & " FROM [B_勤怠F]"
	xStr = xStr & " LEFT JOIN [B_勤怠修正F]"
	xStr = xStr & "  ON [B_勤怠修正F].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " AND [B_勤怠修正F].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & " AND [B_勤怠修正F].[年月日] = [B_勤怠F].[年月日]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & "  ON [M_店舗].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [B_勤怠F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_社員]"
	xStr = xStr & "  ON [M_社員].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " AND [M_社員].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "  ON [M_勤怠基本].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " LEFT JOIN [B_勤怠ｻﾌﾞF]"
	xStr = xStr & "  ON [B_勤怠ｻﾌﾞF].[企業CD] = [B_勤怠F].[企業CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[社員CD] = [B_勤怠F].[社員CD]"
	xStr = xStr & " AND [B_勤怠ｻﾌﾞF].[年月日] = [B_勤怠F].[年月日]"

	xStr = xStr & " WHERE [B_勤怠F].[企業CD] = " & vlngKigyoCd
	xStr = xStr &   " AND [B_勤怠F].[社員CD] = " & vintShainCd
	xStr = xStr &   " AND [B_勤怠F].[年月日] = '" & vstrNengappi & "'"
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertCurrentKintaiData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	
	afInsertCurrentKintaiData = True
	
End Function

Function afInsertCurrentOuenData(ByVal vlngKigyoCd, ByVal vintShainCd, ByVal vstrNengappi, ByVal vlngJitenKotuhi)
'************************************************************************
'*	関数名			: Function afInsertCurrentOuenData
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fの追加処理(現在の応援データ)
'*	引数			: ByVal vlngKigyoCd  :企業CD(IN)
'*					: ByVal vintShainCd  :社員CD(IN)
'*					: ByVal vstrNengappi :年月日(IN)
'*					: ByVal vlngJitenKotuhi :自店交通費(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.6.8   応援交通費対応 by 田中
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xResultCode
    	
	afInsertCurrentOuenData = False
	
	'SQL文
	xStr = "INSERT INTO [WB_勤怠ﾃﾞｰﾀ更新F]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[対象ﾌﾗｸﾞ]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & ",[応援区分]"
	xStr = xStr & ",[応援先店舗CD]"
	xStr = xStr & ",[応援先部署CD]"
	xStr = xStr & ",[応援先業態CD]"
	xStr = xStr & ",[応援先FCｵｰﾅｰ企業CD]"
	xStr = xStr & ",[応援交通費]"
	xStr = xStr & ",[交通費支払元]"
	xStr = xStr & ",[交通費区分]"
	xStr = xStr & ",[社員交通費]"
	xStr = xStr & ",[自店交通費]"
	xStr = xStr & ",[交通費加算区分]"
	xStr = xStr & ",[修正ﾌﾗｸﾞ]"
	xStr = xStr & ",[応援交通費変更フラグ]"
	xStr = xStr & ",[交通費支払元変更フラグ]"
	xStr = xStr & ",[ﾕｰｻﾞID])"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"				'varchar(20)
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"				'varchar(19)
	xStr = xStr & ",1 AS 対象ﾌﾗｸﾞ"										'numeric(1,0)
	xStr = xStr & ",1 AS 応援ﾌﾗｸﾞ"										'numeric(1,0)
	xStr = xStr & ",[B_応援F].[企業CD] AS 企業CD"						'numeric(8,0)
	xStr = xStr & ",[B_応援F].[社員CD] AS 社員CD"						'numeric(8,0)
	xStr = xStr & ",[M_社員].[社員区分] AS 社員区分"					'numeric(1,0)
	xStr = xStr & ",[B_応援F].[年月日] AS 年月日"						'varchar(10)
	xStr = xStr & ",[B_応援F].[応援開始時間] AS 出勤時間"				'varchar(5)
	xStr = xStr & ",[B_応援F].[応援終了時間] AS 退勤時間"				'varchar(5)
	xStr = xStr & ",[M_社員].[応援区分] AS 応援区分"				    'numeric(1,0)
	xStr = xStr & ",[B_応援F].[店舗CD] AS 応援先店舗CD"					'numeric(4,0)
	xStr = xStr & ",[B_応援F].[部署CD] AS 応援先部署CD"					'numeric(4,0)
	xStr = xStr & ",[M_店舗].[業態CD] AS 応援先業態CD"					'numeric(4,0)
	xStr = xStr & ",[M_店舗].[FCｵｰﾅｰ企業CD] AS 応援先FCｵｰﾅｰ企業CD"		'numeric(8,0)
	xStr = xStr & ",[B_応援F].[応援交通費] AS 応援交通費"				'money
	xStr = xStr & ",[B_応援F].[交通費支払元] AS 交通費支払元"			'numeric(1,0)
	xStr = xStr & ",[M_社員].[交通費区分] AS 交通費区分"				'numeric(1,0)
	xStr = xStr & ",CASE WHEN 新交通費開始日 > [B_応援F].[年月日] THEN M_社員.交通費 ELSE M_社員.新交通費 END AS 社員交通費"				    'numeric(5,0)
	xStr = xStr & "," & vlngJitenKotuhi & " AS 自店交通費"				'numeric(5,0)
	xStr = xStr & ",[M_勤怠基本].[交通費加算区分] AS 交通費加算区分"	'numeric(1,0)
	xStr = xStr & ",ISNULL([B_勤怠修正F].[修正ﾌﾗｸﾞ], 0) AS 修正ﾌﾗｸﾞ"	'numeric(1,0)
    xStr = xStr & ",ISNULL([B_応援F].[応援交通費変更フラグ], 0) AS 応援交通費変更フラグ"	'numeric(1,0)
    xStr = xStr & ",ISNULL([B_応援F].[交通費支払元変更フラグ], 0) AS 交通費支払元変更フラグ"	'numeric(1,0)

	xStr = xStr & ",'" & SESSION("LogonID") & "' AS ﾕｰｻﾞID"				'varchar(8))
	xStr = xStr & " FROM [B_応援F]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & "  ON [M_店舗].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_店舗].[店舗CD] = [B_応援F].[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_社員]"
	xStr = xStr & "  ON [M_社員].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [M_社員].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "  ON [M_勤怠基本].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " LEFT JOIN [B_勤怠修正F]"
	xStr = xStr & "  ON [B_勤怠修正F].[企業CD] = [B_応援F].[企業CD]"
	xStr = xStr & " AND [B_勤怠修正F].[社員CD] = [B_応援F].[社員CD]"
	xStr = xStr & " AND [B_勤怠修正F].[年月日] = [B_応援F].[年月日]"

	xStr = xStr & " WHERE [B_応援F].[企業CD] = " & vlngKigyoCd
	xStr = xStr &   " AND [B_応援F].[社員CD] = " & vintShainCd
	xStr = xStr &   " AND [B_応援F].[年月日] = '" & vstrNengappi & "'"

	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertCurrentOuenData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afInsertCurrentOuenData = True
	
End Function


Function afGetCurrentTimeList(ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetCurrentTimeList
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fリストデータの取得処理
'*	引数			: ByRef rListCnt     :リストデータ数(OUT)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xResultCode
    	
	afGetCurrentTimeList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & " FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr &   " AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & " ORDER BY [応援ﾌﾗｸﾞ],[出勤時間]"

	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetCurrentTimeList(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	afGetCurrentTimeList = True
	
End Function


Function afGetTankaTenpoCd(ByVal vTenpoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTankaTenpoCd
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fリストから単価店舗リスト文字列の取得処理
'*	引数			: ByVal vTenpoCd     :店舗CD(IN)
'*					: ByRef rValue       :単価店舗リスト文字列(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
    	
	afGetTankaTenpoCd = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " ISNULL(CASE WHEN [応援ﾌﾗｸﾞ] = 1 AND [VM_社員設定].[人件費適用区分] = 1 THEN [応援先店舗CD] ELSE " & vTenpoCd & " END,"
	xStr = xStr & " [WB_勤怠ﾃﾞｰﾀ更新F].[店舗CD]) AS 単価設定店舗CD"
	'xStr = xStr & ",[WB_勤怠ﾃﾞｰﾀ更新F].[応援先店舗CD]"
	xStr = xStr & " FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
	xStr = xStr & " LEFT JOIN [VM_社員設定]"
	xStr = xStr & " ON [VM_社員設定].[企業CD] = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
	xStr = xStr & " AND [VM_社員設定].[社員CD] = [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	
	
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGetTankaTenpoCd(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To UBound(xListTbl, 2)
			If xIdx = 0 Then
				rValue = CStr(xListTbl(0, xIdx))
			Else
				rValue = rValue & "," & CStr(xListTbl(0, xIdx))
			End If
		Next
    Case SQL_DATA_NONE
        apstrMessage = MSG_ERR001
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afGetTankaTenpoCd = True
	
End Function

Function afInsertOuenData(ByVal vlngKigyoCd, ByVal vintShainCd, ByVal vintShainKbn, ByVal vstrNengappi, _
	ByVal vintSakiTenpoCd, ByVal vintSakiBushoCd, ByVal vlngTravelCost, ByVal vintTravelCostKbn, ByVal vstrOuenTimeF, ByVal vstrOuenTimeT)
'************************************************************************
'*	関数名			: Function afInsertOuenData
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fの追加処理(新規登録モード)
'*	引数			: ByVal vlngKigyoCd      :企業CD(IN)
'*					: ByVal vintShainCd      :社員CD(IN)
'*					: ByVal vintShainKbn     :社員区分(IN)
'*					: ByVal vstrNengappi     :年月日(IN)
'*					: ByVal vintSakiTenpoCd  :応援先店舗CD(IN)
'*					: ByVal vintSakiBushoCd  :応援先部署CD(IN)
'*					: ByVal vlngTravelCost   :交通費(IN)
'*					: ByVal vintTravelCostKbn:交通費区分(IN)
'*					: ByVal vstrOuenTimeF    :応援開始時刻(IN)
'*					: ByVal vstrOuenTimeT    :応援終了時刻(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.5.22  未締なのに締済みとなってしまうバグ対応 by 高木
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xResultCode
    	
	afInsertOuenData = False
	
	
	'SQL文
	xStr = "INSERT INTO [WB_勤怠ﾃﾞｰﾀ更新F]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[対象ﾌﾗｸﾞ]"
	xStr = xStr & ",[応援ﾌﾗｸﾞ]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[出勤時間]"
	xStr = xStr & ",[退勤時間]"
	xStr = xStr & ",[応援先店舗CD]"
	xStr = xStr & ",[応援先部署CD]"
	xStr = xStr & ",[応援先業態CD]"
	xStr = xStr & ",[応援先FCｵｰﾅｰ企業CD]"
	xStr = xStr & ",[応援交通費]"
	xStr = xStr & ",[交通費支払元]"
	xStr = xStr & ",[応援交通費変更フラグ]"
	xStr = xStr & ",[交通費支払元変更フラグ]"
	xStr = xStr & ",[ﾕｰｻﾞID])"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"				'varchar(20)
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"				'varchar(19)
	xStr = xStr & ",1 AS 対象ﾌﾗｸﾞ"										'numeric(1,0)
	xStr = xStr & ",1 AS 応援ﾌﾗｸﾞ"										'numeric(1,0)
	xStr = xStr & "," & vlngKigyoCd & " AS 企業CD"						'numeric(8,0)
	xStr = xStr & "," & vintShainCd & " AS 社員CD"						'numeric(8,0)
	xStr = xStr & "," & vintShainKbn & " AS 社員区分"					'numeric(1,0)
	xStr = xStr & ",'" & vstrNengappi & "' AS 年月日"					'varchar(10)
	xStr = xStr & ",'" & vstrOuenTimeF & "' AS 出勤時間"				'varchar(5)
	xStr = xStr & ",'" & vstrOuenTimeT & "' AS 退勤時間"				'varchar(5)
	xStr = xStr & ",応援先店舗.店舗CD AS 応援先店舗CD"					'numeric(4,0)
	xStr = xStr & "," & vintSakiBushoCd & " AS 応援先部署CD"			'numeric(4,0)
	xStr = xStr & ",応援先店舗.業態CD AS 応援先業態CD"					'numeric(4,0)
	xStr = xStr & ",応援先店舗.FCｵｰﾅｰ企業CD AS 応援先FCｵｰﾅｰ企業CD"		'numeric(8,0)
	xStr = xStr & "," & vlngTravelCost & " AS 応援交通費"				'money
	xStr = xStr & "," & vintTravelCostKbn & " AS 交通費支払元"			'numeric(1,0)

	xStr = xStr & ", CASE WHEN ISNULL(VM_従業員別応援先店舗.応援交通費,0) = " & vlngTravelCost & " THEN 0 ELSE 1 END AS 応援交通費変更フラグ"'numeric(1,0)
	xStr = xStr & ", CASE WHEN VM_従業員別応援先店舗.交通費支払元 = " & vintTravelCostKbn & " THEN 0 ELSE 1 END AS 応援交通費支払元変更フラグ"'numeric(1,0)
	xStr = xStr & ",'" & SESSION("LogonID") & "' AS ﾕｰｻﾞID"				'varchar(8))
	xStr = xStr & " FROM [M_店舗] AS 応援先店舗"

	xStr = xStr & " LEFT JOIN VM_従業員別応援先店舗 "
	xStr = xStr & " ON  応援先店舗.企業CD = VM_従業員別応援先店舗.企業CD"
	xStr = xStr & " AND 応援先店舗.店舗CD = VM_従業員別応援先店舗.応援先店舗CD"
	xStr = xStr & " AND VM_従業員別応援先店舗.社員CD = " & vintShainCd


	xStr = xStr & " WHERE 応援先店舗.[企業CD] = " & vlngKigyoCd
	xStr = xStr & " AND 応援先店舗.[店舗CD] = " & vintSakiTenpoCd


	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertOuenData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
   Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	afInsertOuenData = True
	
End Function

Function afUpdateOuenData(ByVal vlngKigyoCd, ByVal vintShainCd, ByVal vstrNengappi, ByVal vstrKeyOuenTimeF, ByVal vstrKeyOuenTimeT, _
	ByVal vintSakiTenpoCd, ByVal vintSakiBushoCd, ByVal vlngTravelCost, ByVal vintTravelCostKbn, ByVal vstrOuenTimeF, ByVal vstrOuenTimeT)
'************************************************************************
'*	関数名			: Function afUpdateOuenData
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fの更新処理(更新モード)
'*	引数			: ByVal vlngKigyoCd      :企業CD(IN)
'*					: ByVal vintShainCd      :社員CD(IN)
'*					: ByVal vstrNengappi     :年月日(IN)
'*					: ByVal vstrKeyOuenTimeF :応援開始時刻(IN)
'*					: ByVal vstrKeyOuenTimeT :応援終了時刻(IN)
'*					: ByVal vintSakiTenpoCd  :応援先店舗CD(IN)
'*					: ByVal vintSakiBushoCd  :応援先部署CD(IN)
'*					: ByVal vlngTravelCost   :交通費(IN)
'*					: ByVal vintTravelCostKbn:交通費区分(IN)
'*					: ByVal vstrOuenTimeF    :応援開始時刻(IN)
'*					: ByVal vstrOuenTimeT    :応援終了時刻(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xResultCode
    	
	afUpdateOuenData = False
	
	'SQL文
	xStr = "UPDATE [WB_勤怠ﾃﾞｰﾀ更新F] SET"
	xStr = xStr & " [対象ﾌﾗｸﾞ] = " & 1
	xStr = xStr & ",[出勤時間] = '" & vstrOuenTimeF & "'"
	xStr = xStr & ",[退勤時間] = '" & vstrOuenTimeT & "'"
	xStr = xStr & ",[応援先部署CD] = " & vintSakiBushoCd
	xStr = xStr & ",[応援交通費] = " & vlngTravelCost
	xStr = xStr & ",[交通費支払元] = " & vintTravelCostKbn
	xStr = xStr & ",応援交通費変更フラグ =  CASE WHEN B_応援F.応援交通費変更フラグ = 1 THEN"
	xStr = xStr & "                             1"
	xStr = xStr & "                         ELSE"
	xStr = xStr & "                             CASE WHEN B_応援F.企業CD IS NULL THEN"
	xStr = xStr & "                                 CASE WHEN ISNULL(VM_従業員別応援先店舗.応援交通費,0) = " & vlngTravelCost & " THEN"
	xStr = xStr & "                                     0"
	xStr = xStr & "                                 ELSE"
	xStr = xStr & "                                     1"
	xStr = xStr & "                                 END"
	xStr = xStr & "                             ELSE"
	xStr = xStr & "                                 CASE WHEN B_応援F.応援交通費 = " & vlngTravelCost & " THEN"
	xStr = xStr & "                                     0"
	xStr = xStr & "                                 ELSE"
	xStr = xStr & "                                     1"
	xStr = xStr & "                                 END"
	xStr = xStr & "                             END"
	xStr = xStr & "                         END"
	xStr = xStr & ",交通費支払元変更フラグ =  CASE WHEN B_応援F.交通費支払元変更フラグ = 1 THEN"
	xStr = xStr & "                             1"
	xStr = xStr & "                         ELSE"
	xStr = xStr & "                             CASE WHEN B_応援F.企業CD IS NULL THEN"
	xStr = xStr & "                                 CASE WHEN VM_従業員別応援先店舗.交通費支払元 = " & vintTravelCostKbn & " THEN"
	xStr = xStr & "                                     0"
	xStr = xStr & "                                 ELSE"
	xStr = xStr & "                                     1"
	xStr = xStr & "                                 END"
	xStr = xStr & "                             ELSE"
	xStr = xStr & "                                 CASE WHEN B_応援F.交通費支払元 = " & vintTravelCostKbn & " THEN"
	xStr = xStr & "                                     0"
	xStr = xStr & "                                 ELSE"
	xStr = xStr & "                                     1"
	xStr = xStr & "                                 END"
	xStr = xStr & "                             END"
	xStr = xStr & "                         END"

	xStr = xStr & ",[ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"

	xStr = xStr & " FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
	xStr = xStr & " LEFT JOIN B_応援F"
	xStr = xStr & " ON  WB_勤怠ﾃﾞｰﾀ更新F.企業CD = B_応援F.企業CD"
	xStr = xStr & " AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = B_応援F.社員CD"
	xStr = xStr & " AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = B_応援F.年月日"
	xStr = xStr & " AND B_応援F.応援開始時間 ='" & vstrOuenTimeF & "'"
	xStr = xStr & " AND B_応援F.応援終了時間 ='" & vstrOuenTimeT & "'"

	xStr = xStr & " LEFT JOIN VM_従業員別応援先店舗"
	xStr = xStr & " ON  WB_勤怠ﾃﾞｰﾀ更新F.企業CD = VM_従業員別応援先店舗.企業CD"
	xStr = xStr & " AND WB_勤怠ﾃﾞｰﾀ更新F.応援先店舗CD = VM_従業員別応援先店舗.応援先店舗CD"
	xStr = xStr & " AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = VM_従業員別応援先店舗.社員CD"

	xStr = xStr & " WHERE [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID] =  '" & apstrSessionId & "'"
	xStr = xStr &   " AND [WB_勤怠ﾃﾞｰﾀ更新F].[作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr &   " AND [WB_勤怠ﾃﾞｰﾀ更新F].[応援ﾌﾗｸﾞ] = 1"
	xStr = xStr &   " AND [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD] = " & vlngKigyoCd
	xStr = xStr &   " AND [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD] = " & vintShainCd
	xStr = xStr &   " AND [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] = '" & vstrNengappi & "'"
	xStr = xStr &   " AND [WB_勤怠ﾃﾞｰﾀ更新F].[出勤時間] = '" & vstrKeyOuenTimeF & "'"
	xStr = xStr &   " AND [WB_勤怠ﾃﾞｰﾀ更新F].[応援区分] = 1"

	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateOuenData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
   Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	
	afUpdateOuenData = True
	
End Function

Function afDeleteOuenData(ByVal vlngKigyoCd, ByVal vintShainCd, ByVal vstrNengappi, ByVal vstrKeyOuenTimeF, ByVal vstrKeyOuenTimeT)
'************************************************************************
'*	関数名			: Function afDeleteOuenData
'*	機能概要		: WB_勤怠ﾃﾞｰﾀ更新Fの削除処理(削除モード)
'*	引数			: ByVal vlngKigyoCd      :企業CD(IN)
'*					: ByVal vintShainCd      :社員CD(IN)
'*					: ByVal vstrNengappi     :年月日(IN)
'*					: ByVal vstrKeyOuenTimeF :応援開始時刻(IN)
'*					: ByVal vstrKeyOuenTimeT :応援終了時刻(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xResultCode
    	
	afDeleteOuenData = False
	
	'SQL文
	xStr = "DELETE [WB_勤怠ﾃﾞｰﾀ更新F]"
	xStr = xStr & " WHERE [SESSIONID] =  '" & apstrSessionId & "'"
	xStr = xStr &   " AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr &   " AND [応援ﾌﾗｸﾞ] = 1"
	xStr = xStr &   " AND [企業CD] = " & vlngKigyoCd
	xStr = xStr &   " AND [社員CD] = " & vintShainCd
	xStr = xStr &   " AND [年月日] = '" & vstrNengappi & "'"
	xStr = xStr &   " AND [出勤時間] = '" & vstrKeyOuenTimeF & "'"

	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeleteOuenData(ouen_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
    	
	afDeleteOuenData = True
	
End Function

%>
