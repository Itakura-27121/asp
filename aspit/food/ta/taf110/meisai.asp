<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.7.11  新規作成 by 神田
'*              : Rev 15.10.30 マイナス入力許可対応  by 土井
'*              : Rev 16.1.26  No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'*              : Rev 19.8.27 NEC連携での金券反映に関して（s-964）　の対応追記 by 白水
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 25.4.15  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366）by川﨑
'*              : Rev 25.9.4  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366）by川﨑
'************************************************************************
%>

<%
Function afMeisaiMain()
'************************************************************************
'*  関数名　　　: Function afMeisaiMain()
'*  機能概要　　: 明細部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************

	afMeisaiMain = False

	'引数のｾｯﾄ
	'選択店舗CDの取得
	If Not afGetTenpoCd() Then Exit Function
	
	'①端数値引区分を取得
	If Not afGetHasuu() Then Exit Function

	'②実績ﾃﾞｰﾀがA_○○かBK_○○かﾁｪｯｸ
	If Not cfIsRegistableJissekiTable("A_日別売上F" , apstrSelUriage , aplngKigyoCd , False) Then
		apintErrCd = 4
		Exit Function
	End If
	If Not cfIsRegistableJissekiTable("A_日別ﾁｹｯﾄ売上F" , apstrSelUriage , aplngKigyoCd , False) Then
		apintErrCd = 4
		Exit Function
	End If
	If Not cfIsRegistableJissekiTable("A_日別売上F2" , apstrSelUriage , aplngKigyoCd , False) Then
		apintErrCd = 4
		Exit Function
	End If

	'③売上日報ﾃﾞｰﾀを取得
	If Not afGetUriageData() Then Exit Function

	'④売上日報ﾃﾞｰﾀの合計値を取得
	If Not afGetSumUriageData() Then Exit Function

	'⑤ﾁｹｯﾄ売上ﾃﾞｰﾀを取得
	If Not afGetTicketData() Then Exit Function

	'⑥売上日報2ﾃﾞｰﾀを取得
	If Not afGetUriage2Data() Then Exit Function

	'⑦入力制御要否を取得
	apintInputControl = 0
	If Cstr(Session("wk_ComType")) <> Cstr(CON_HONBU) Then
		'店舗の時のみﾁｪｯｸ
		If cfIsInputControl(aplngKigyoCd , apstrSelUriage , False) = True Then
			'制御有り
			apintInputControl = 1
		End If
	End If

    '軽減税率開始日を取得
	If Not afGetReducedTaxRateStartDate() Then Exit Function
	
	afMeisaiMain = True

End Function
%>

<%
Function afTourokuMain()
'************************************************************************
'*  関数名　　　: Function afTourokuMain()
'*  機能概要　　: ﾃﾞｰﾀ更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'************************************************************************

	afTourokuMain = False

	'登録用ｾｯｼｮﾝID & 更新日付
	apstrTourokuSession = Session("LogonID")
	apstrTourokuSysDate = cfSetdatetime()

	'①登録用引継項目のｾｯﾄ
	Call asSetRequest()
	
	'②登録用ﾃﾞｰﾀ(週CD,曜日区分,休日区分)の取得
	If Not afGetTourokuData() Then Exit Function
	
	'③登録処理
	'！！ﾄﾗﾝｻﾞｸｼｮﾝ開始！！
	objConn.BeginTrans

	'③-1 A_日別売上F ﾃﾞｰﾀ存在ﾁｪｯｸ
	Select Case afSearchExist(0)
		Case SQL_NG
		'ｴﾗｰ
			objConn.RollbackTrans
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無
			'登録処理
			If Not afInsertUriage() Then
				objConn.RollbackTrans
				Exit Function
			End If
			apintErrCd = 10
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有
			'更新処理
			If Not afUpdateUriage() Then
				objConn.RollbackTrans
				Exit Function
			End If
			apintErrCd = 11
	End Select

	'③-2 A_日別チケット売上F 登録処理
	If Not afTourokuTicket() Then
		objConn.RollbackTrans
		Exit Function
	End If

	'③-3 A_日別売上F2 ﾃﾞｰﾀ存在ﾁｪｯｸ
	Select Case afSearchExist(1)
		Case SQL_NG
		'ｴﾗｰ
			objConn.RollbackTrans
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無
			'登録処理
			If Not afInsert2Uriage() Then
				objConn.RollbackTrans
				Exit Function
			End If
			apintErrCd = 10
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有
			'更新処理
			If Not afUpdate2Uriage() Then
				objConn.RollbackTrans
				Exit Function
			End If
			apintErrCd = 11
	End Select

	'！！ｺﾐｯﾄ！！
	objConn.CommitTrans


	afTourokuMain = True

End Function
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CD・店舗名称を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

	afGetTenpoCd = False

	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD , 表示名称"
	xSql = xSql & "  FROM MT_店舗選択表示"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示店舗区分 = 0"
	xSql = xSql & "   AND 表示企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 表示順 IN (" & aplngSelIndx & ")"
	xSql = xSql & "   AND 表示切替日 >= '" & apstrKitenDay & "'"

	'店舗CDﾃﾞｰﾀ取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetTenpoCd(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		aplngSelTenpo     = xData(0,0)
		apstrSelTenpoName = xData(1,0)
    Case SQL_DATA_NONE
		apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetTenpoCd = True

End Function
%>

<%
Function afGetHasuu()
'************************************************************************
'*  関数名　　　: Function afGetHasuu()
'*  機能概要　　: 端数値引区分を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xResultCode

	afGetHasuu = False

	'A_売上基本Fから端数値引区分の取得
	xSql = "SELECT 端数値引区分 FROM M_売上基本 WHERE 企業CD = " & aplngKigyoCd

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apintHasuu, "afGetHasuu(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		apintErrCd = 5
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetHasuu = True

End Function
%>

<%
Function afGetUriageData()
'************************************************************************
'*  関数名　　　: Function afGetUriageData()
'*  機能概要　　: A_日別売上Fﾃﾞｰﾀを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode

	afGetUriageData = False

	apintDataExistFlg = 1	'ﾃﾞｰﾀ有りﾓｰﾄﾞ

	'A_日別売上Fの取得
	xSql = ""
	xSql = xSql & " SELECT " & afMakeUriageKoumoku()
	xSql = xSql & "   FROM A_日別売上F"
	xSql = xSql & "  WHERE A_日別売上F.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND A_日別売上F.店舗CD = " & aplngSelTenpo
	xSql = xSql & "    AND A_日別売上F.売上日 = '" & apstrSelUriage & "'"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrTblData, "afGetUriageData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        For xIdx = 0 to 77
			If ISNULL(apstrTblData(xIdx,0)) Then 
                apstrTblData(xIdx,0) = "0"	'NULLの場合0をセット
            End If
		Next
    Case SQL_DATA_NONE
	    '検索データ無し
		Redim Preserve apstrTblData(77,0)
		For xIdx = 0 to 77
			apstrTblData(xIdx,0) = "0"	'全項目に0をセット
		Next
		apintDataExistFlg = 0	'ﾃﾞｰﾀ無しﾓｰﾄﾞ
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetUriageData = True

End Function
%>

<%
Function afMakeUriageKoumoku()
'************************************************************************
'*  関数名　　　: Function afMakeUriageKoumoku()
'*  機能概要　　: A_日別売上F の項目名を取得
'*  引数　　　　: 無し
'*  戻り値　　　: 項目名のSQL
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & "  企業CD"
	xSql = xSql & " ,店舗CD"
	xSql = xSql & " ,売上日"
	xSql = xSql & " ,売上年度"
	xSql = xSql & " ,週CD"
	xSql = xSql & " ,曜日区分"
	xSql = xSql & " ,休日区分"
	xSql = xSql & " ,天候"
	xSql = xSql & " ,総売上"
	xSql = xSql & " ,割引件数"
	xSql = xSql & " ,割引金額"
	xSql = xSql & " ,値引件数"
	xSql = xSql & " ,値引金額"
	xSql = xSql & " ,販促券件数"
	xSql = xSql & " ,販促券金額"
	xSql = xSql & " ,ｻｰﾋﾞｽ料"
	xSql = xSql & " ,純売上"
	xSql = xSql & " ,外税対象売上"
	xSql = xSql & " ,内税対象売上"
	xSql = xSql & " ,非課税対象売上"
	xSql = xSql & " ,消費税"
	xSql = xSql & " ,内税消費税"
	xSql = xSql & " ,組数"
	xSql = xSql & " ,客数"
	xSql = xSql & " ,現金売上件数"
	xSql = xSql & " ,現金売上金額"
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上件数"
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上金額"
	xSql = xSql & " ,金券売上件数"
	xSql = xSql & " ,金券売上金額"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり件数"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり金額"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし件数"
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし金額"
	xSql = xSql & " ,掛売売上件数"
	xSql = xSql & " ,掛売売上金額"
	xSql = xSql & " ,端数値引件数"
	xSql = xSql & " ,端数値引金額"
	xSql = xSql & " ,戻し件数"
	xSql = xSql & " ,戻し金額"
	xSql = xSql & " ,訂正件数"
	xSql = xSql & " ,訂正金額"
	xSql = xSql & " ,準備金"
	xSql = xSql & " ,入金件数"
	xSql = xSql & " ,入金金額"
	xSql = xSql & " ,出金件数"
	xSql = xSql & " ,出金金額"
	xSql = xSql & " ,返金件数"
	xSql = xSql & " ,返金金額"
	xSql = xSql & " ,ﾚｼﾞ残高"
	xSql = xSql & " ,銀行入金額"
	xSql = xSql & " ,釣銭回収額"
	xSql = xSql & " ,過不足"
	xSql = xSql & " ,仕入準備金"
	xSql = xSql & " ,仕入金"
	xSql = xSql & " ,繰越準備金"
	xSql = xSql & " ,入金後過不足"
	xSql = xSql & " ,金種10000"
	xSql = xSql & " ,金種5000"
	xSql = xSql & " ,金種2000"
	xSql = xSql & " ,金種1000"
	xSql = xSql & " ,金種500"
	xSql = xSql & " ,金種100"
	xSql = xSql & " ,金種50"
	xSql = xSql & " ,金種10"
	xSql = xSql & " ,金種5"
	xSql = xSql & " ,金種1"
	xSql = xSql & " ,値割引税"
	xSql = xSql & " ,ﾕｰｻﾞID"
    xSql = xSql & " ,更新日付"
	xSql = xSql & " ,外税対象売上_標準税率分"
    xSql = xSql & " ,外税対象売上_軽減税率分"
    xSql = xSql & " ,内税対象売上_標準税率分"
    xSql = xSql & " ,内税対象売上_軽減税率分"
    xSql = xSql & " ,消費税_標準税率分"
    xSql = xSql & " ,消費税_軽減税率分"
    xSql = xSql & " ,内税消費税_標準税率分"
    xSql = xSql & " ,内税消費税_軽減税率分"
    
	
	afMakeUriageKoumoku = xSql

End Function
%>

<%
Function afGetSumUriageData()
'************************************************************************
'*  関数名　　　: Function afGetSumUriageData()
'*  機能概要　　: A_日別売上Fﾃﾞｰﾀの合計を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode

	afGetSumUriageData = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  A_日別売上F.総売上"
	xSql = xSql & "  - A_日別売上F.割引金額"
	xSql = xSql & "  - A_日別売上F.値引金額"
	xSql = xSql & "  - A_日別売上F.販促券金額 AS 値引後売上"
	xSql = xSql & ", A_日別売上F.純売上"
	xSql = xSql & "  + A_日別売上F.消費税"
	xSql = xSql & "  - A_日別売上F.内税消費税 AS 合計"
	xSql = xSql & ", A_日別売上F.準備金"
	xSql = xSql & "  + A_日別売上F.現金売上金額"
	xSql = xSql & "  + A_日別売上F.入金金額"
	xSql = xSql & "  - A_日別売上F.出金金額"
	xSql = xSql & "  - A_日別売上F.返金金額 AS 理論残高"
	xSql = xSql & ", A_日別売上F.金種10000 * 10000"
	xSql = xSql & "  + A_日別売上F.金種5000 * 5000"
	xSql = xSql & "  + A_日別売上F.金種2000 * 2000"
	xSql = xSql & "  + A_日別売上F.金種1000 * 1000"
	xSql = xSql & "  + A_日別売上F.金種500 * 500"
	xSql = xSql & "  + A_日別売上F.金種100 * 100"
	xSql = xSql & "  + A_日別売上F.金種50 * 50"
	xSql = xSql & "  + A_日別売上F.金種10 * 10"
	xSql = xSql & "  + A_日別売上F.金種5 * 5"
	xSql = xSql & "  + A_日別売上F.金種1 AS 金種金額合計"
	xSql = xSql & ", SUM(A_日別ﾁｹｯﾄ売上F.金額) AS 金額の合計 "
	xSql = xSql & "   FROM A_日別売上F"
	xSql = xSql & "  INNER JOIN A_日別ﾁｹｯﾄ売上F AS A_日別ﾁｹｯﾄ売上F"
	xSql = xSql & "     ON A_日別売上F.売上日 = A_日別ﾁｹｯﾄ売上F.売上日"
	xSql = xSql & "    AND A_日別売上F.店舗CD = A_日別ﾁｹｯﾄ売上F.店舗CD"
	xSql = xSql & "    AND A_日別売上F.企業CD = A_日別ﾁｹｯﾄ売上F.企業CD"
	xSql = xSql & "  GROUP BY A_日別売上F.総売上 - A_日別売上F.割引金額 - A_日別売上F.値引金額 - A_日別売上F.販促券金額"
	xSql = xSql & "          ,A_日別売上F.企業CD"
	xSql = xSql & "          ,A_日別売上F.店舗CD"
	xSql = xSql & "          ,A_日別売上F.売上日"
	xSql = xSql & "          ,A_日別売上F.純売上 + A_日別売上F.消費税 - A_日別売上F.内税消費税"
	xSql = xSql & "          ,A_日別売上F.準備金 + A_日別売上F.現金売上金額 + A_日別売上F.入金金額 - A_日別売上F.出金金額 - A_日別売上F.返金金額"
	xSql = xSql & "          ,A_日別売上F.金種10000 * 10000 + A_日別売上F.金種5000 * 5000 + A_日別売上F.金種2000 * 2000"
	xSql = xSql & "           + A_日別売上F.金種1000 * 1000 + A_日別売上F.金種500 * 500 + A_日別売上F.金種100 * 100"
	xSql = xSql & "           + A_日別売上F.金種50 * 50 + A_日別売上F.金種10 * 10 + A_日別売上F.金種5 * 5 + A_日別売上F.金種1"
	xSql = xSql & " HAVING (A_日別売上F.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND A_日別売上F.店舗CD = " & aplngSelTenpo
	xSql = xSql & "    AND A_日別売上F.売上日 = '" & apstrSelUriage & "')"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrGoukeiData, "afGetSumUriageData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		Redim Preserve apstrGoukeiData(5,0)
		For xIdx = 0 To 5
			apstrGoukeiData(xIdx,0) = "0" '項目全てに0をセット
		Next
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetSumUriageData = True

End Function
%>

<%
Function afGetTicketData()
'************************************************************************
'*  関数名　　　: Function afGetTicketData()
'*  機能概要　　: A_日別ﾁｹｯﾄ売上Fﾃﾞｰﾀを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

	afGetTicketData = False

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  ﾁｹｯﾄCD"
	xSql = xSql & " ,ﾁｹｯﾄ名称"
	xSql = xSql & " ,売上日"
	xSql = xSql & " ,SUM(件数)"
	xSql = xSql & " ,SUM(金額)"
	xSql = xSql & "   FROM ("
	xSql = xSql & "         SELECT ﾁｹｯﾄCD,ﾁｹｯﾄ名称,売上日,件数,金額"
	xSql = xSql & "           FROM A_日別ﾁｹｯﾄ売上F"
	xSql = xSql & "          WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "            AND 店舗CD = " & aplngSelTenpo
	xSql = xSql & "            AND 売上日 = '" & apstrSelUriage & "'"
	xSql = xSql & "         UNION"
	xSql = xSql & "         SELECT ﾁｹｯﾄCD,名称 ﾁｹｯﾄ名称,'" & apstrSelUriage & "',0,0"
	xSql = xSql & "           FROM M_売上ﾁｹｯﾄ"
	xSql = xSql & "          WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "        ) TBL_ﾁｹｯﾄ"
	xSql = xSql & "  GROUP BY ﾁｹｯﾄCD,ﾁｹｯﾄ名称,売上日 "
''	xSql = xSql & "  ORDER BY 1,2"
	xSql = xSql & "  ORDER BY ﾁｹｯﾄCD,ﾁｹｯﾄ名称"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrTicketData, "afGetTicketData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	    '検索データ無し
		'チケットマスタからデータの取得
		If Not afGetTicketMasterData() Then Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetTicketData = True

End Function
%>

<%
Function afGetUriage2Data()
'************************************************************************
'*  関数名　　　: Function afGetUriage2Data()
'*  機能概要　　: A_日別売上F2ﾃﾞｰﾀを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.4.9 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode

	afGetUriage2Data = False

	xSql = ""
	xSql = xSql & " SELECT " & afMakeUriage2Koumoku()
	xSql = xSql & "   FROM A_日別売上F2 "
	xSql = xSql & "  WHERE A_日別売上F2.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND A_日別売上F2.店舗CD = " & aplngSelTenpo
	xSql = xSql & "    AND A_日別売上F2.売上日 = '" & apstrSelUriage & "'"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrTbl2Data, "afGetUriage2Data(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        For xIdx = 0 to 11
			If ISNULL(apstrTbl2Data(xIdx,0)) Then 
                apstrTbl2Data(xIdx,0) = "0"	'NULLの場合0をセット
            End If
		Next
    Case SQL_DATA_NONE
	'検索データ無し
		Redim Preserve apstrTbl2Data(11,0)
		For xIdx = 0 to 11
			apstrTbl2Data(xIdx,0) = "0"	'全項目に0をセット
		Next
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetUriage2Data = True

End Function
%>

<%
Function afMakeUriage2Koumoku()
'************************************************************************
'*  関数名　　　: Function afMakeUriage2Koumoku()
'*  機能概要　　: A_日別売上F2 の項目名を取得
'*  引数　　　　: 無し
'*  戻り値　　　: 項目名のSQL
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.4.9 新規作成 by 神田
'************************************************************************
Dim xSql

	xSql = ""
	xSql = xSql & "  企業CD"
	xSql = xSql & " ,店舗CD"
	xSql = xSql & " ,売上日"
	xSql = xSql & " ,販促対象売上"
	xSql = xSql & " ,立替金"
	xSql = xSql & " ,領収証発行金額"
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"
	xSql = xSql & " ,会計前一括取消件数"
	xSql = xSql & " ,会計前一括取消金額"
	xSql = xSql & " ,ﾕｰｻﾞID"
	xSql = xSql & " ,更新日付"
	
	afMakeUriage2Koumoku = xSql

End Function
%>

<%
Function afGetTicketMasterData()
'************************************************************************
'*  関数名　　　: Function afGetTicketMasterData()
'*  機能概要　　: M_売上ﾁｹｯﾄﾃﾞｰﾀを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode

	afGetTicketMasterData = False

	apintTicketMstFlg = 0

	xSql = ""
	xSql = xSql & " SELECT ﾁｹｯﾄCD,名称,ﾁｹｯﾄ区分,企業CD,ﾕｰｻﾞID"
	xSql = xSql & "   FROM M_売上ﾁｹｯﾄ"
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apstrTicketData, "afGetTicketMasterData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To Ubound(apstrTicketData,2)
			apstrTicketData(3,xIdx) = 0
			apstrTicketData(4,xIdx) = 0
		Next
    Case SQL_DATA_NONE
	    '検索データ無し
		apintTicketMstFlg = 1
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select
	
	afGetTicketMasterData = True

End Function
%>

<%
Function afGetReducedTaxRateStartDate()
'************************************************************************
'*  関数名　　　: Function afGetReducedTaxRateStartDate()
'*  機能概要　　: 軽減税率開始日を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************
Dim xSql
Dim xResultCode

	afGetReducedTaxRateStartDate = False

	xSql = " SELECT 軽減税率開始日 FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE ID = 1"

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apstrReducedTaxRateStartDate, "afGetReducedTaxRateStartDate(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		apintErrCd = 5
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	afGetReducedTaxRateStartDate = True

End Function
%>

<%
Sub asSetRequest()
'************************************************************************
'*  関数名　　　: Sub asSetRequest()
'*  機能概要　　: 登録用項目を取得
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'*              : Rev 19.8.27 NEC連携での金券反映に関して（s-964）　の対応追記 by 白水
'************************************************************************
Dim xIdx

	Redim Preserve apstrKoushinArray(79)
	'A_日別売上F
	apstrKoushinArray(0)  = aplngKigyoCd					'企業CD
	apstrKoushinArray(1)  = aplngSelTenpo					'店舗CD
	apstrKoushinArray(2)  = apstrSelUriage					'売上日
	apstrKoushinArray(3)  = Request("selWether")			'天候
	apstrKoushinArray(4)  = Clng(Request("txtSouuri"))		'総売上
	apstrKoushinArray(5)  = Clng(Request("txtWaribikiKumi"))'割引件数
	apstrKoushinArray(6)  = Clng(Request("txtWaribiki"))	'割引金額
	apstrKoushinArray(7)  = Clng(Request("txtNebikiKumi"))	'値引件数
	apstrKoushinArray(8)  = Clng(Request("txtNebiki"))		'値引金額
	apstrKoushinArray(9)  = Clng(Request("txtHansokuKumi"))	'販促件数
	apstrKoushinArray(10) = Clng(Request("txtHansoku"))		'販促金額
	apstrKoushinArray(12) = Clng(Request("txtService"))		'ｻｰﾋﾞｽ料
	apstrKoushinArray(13) = Request("hidJyun")				'純売上
	apstrKoushinArray(14) = Clng(Request("txtSoto"))		'外税
	apstrKoushinArray(15) = Clng(Request("txtUchi"))		'内税
	apstrKoushinArray(16) = Clng(Request("txtHika"))		'非課税
	apstrKoushinArray(17) = Clng(Request("txtSyouhi"))		'消費税
	apstrKoushinArray(18) = Clng(Request("txtUchiSyouhi"))	'内税消費税
	apstrKoushinArray(19) = Clng(Request("txtKumi"))		'組数
	apstrKoushinArray(20) = Clng(Request("txtKyaku"))		'客数
	apstrKoushinArray(21) = Clng(Request("txtGenkumi"))		'現金組数
	apstrKoushinArray(22) = Clng(Request("txtGen"))			'現金金額
	apstrKoushinArray(23) = Clng(Request("txtCrekumi"))		'クレジット件数
	apstrKoushinArray(24) = Clng(Request("txtCre"))			'クレジット売上
	apstrKoushinArray(25) = Clng(Request("txtKinkumi"))		'金券件数
	apstrKoushinArray(26) = Clng(Request("txtKin"))			'金券金額
	apstrKoushinArray(27) = Clng(Request("txtCTAkumi"))		'ｸｰﾎﾟﾝ釣銭有り組数
	apstrKoushinArray(28) = Clng(Request("txtCTA"))			'ｸｰﾎﾟﾝ釣銭有り金額
	apstrKoushinArray(29) = Clng(Request("txtCTNkumi"))		'ｸｰﾎﾟﾝ釣銭無し組数
	apstrKoushinArray(30) = Clng(Request("txtCTN"))			'ｸｰﾎﾟﾝ釣銭無し金額
	apstrKoushinArray(31) = Clng(Request("txtKakekumi"))	'掛売組数
	apstrKoushinArray(32) = Clng(Request("txtKake"))		'掛売金額
	apstrKoushinArray(33) = Clng(Request("txtHasukumi"))	'販促組数
	apstrKoushinArray(34) = Clng(Request("txtHasu"))		'販促金額
	apstrKoushinArray(35) = Clng(Request("txtModoken"))		'会計後一括取消組数
	apstrKoushinArray(36) = Clng(Request("txtModo"))		'会計後一括取消金額
	apstrKoushinArray(37) = Clng(Request("txtTeiken"))		'POSﾒﾆｭｰ組数
	apstrKoushinArray(38) = Clng(Request("txtTei"))			'POSﾒﾆｭｰ金額
	apstrKoushinArray(39) = Clng(Request("txtJyunbi"))		'準備金
	apstrKoushinArray(40) = Clng(Request("txtNyuken"))		'入金件数
	apstrKoushinArray(41) = Clng(Request("txtNyu"))			'入金金額
	apstrKoushinArray(42) = Clng(Request("txtSyuken"))		'出金組数
	apstrKoushinArray(43) = Clng(Request("txtSyu"))			'出金金額
	apstrKoushinArray(44) = Clng(Request("txtHenken"))		'返金組数
	apstrKoushinArray(45) = Clng(Request("txtHen"))			'返金金額
	apstrKoushinArray(46) = Clng(Request("txtRejiZan"))		'レジ残高
	apstrKoushinArray(47) = Clng(Request("txtGinnyu"))		'銀行入金額
	apstrKoushinArray(48) = Clng(Request("txtTuri"))		'釣銭回収額
	apstrKoushinArray(49) = Clng(Request("hidKabu"))        '過不足
	apstrKoushinArray(50) = Clng(Request("txtShiireJ"))		'仕入準備金
	apstrKoushinArray(51) = Clng(Request("txtShiire"))		'仕入金
	apstrKoushinArray(52) = Clng(Request("txtKuri"))		'繰越準備金
	apstrKoushinArray(53) = Request("hidNyugo")				'入金後過不足
	apstrKoushinArray(54) = Clng(Request("txt10000"))		'金種１００００
	apstrKoushinArray(55) = Clng(Request("txt5000"))		'金種５０００
	apstrKoushinArray(56) = Clng(Request("txt2000"))		'金種２０００
	apstrKoushinArray(57) = Clng(Request("txt1000"))		'金種１０００
	apstrKoushinArray(58) = Clng(Request("txt500"))			'金種５００
	apstrKoushinArray(59) = Clng(Request("txt100"))			'金種１００
	apstrKoushinArray(60) = Clng(Request("txt50"))			'金種５０
	apstrKoushinArray(61) = Clng(Request("txt10"))			'金種１０
	apstrKoushinArray(62) = Clng(Request("txt5"))			'金種５
	apstrKoushinArray(63) = Clng(Request("txt1"))			'金種１
	apstrKoushinArray(64) = Clng(Request("txtNewaribikiZei"))'値割引税

    apstrKoushinArray(72) = Clng(Request("txtSotoStandard"))'標準税率分(外税対象売上)
    apstrKoushinArray(73) = Clng(Request("txtSotoReduce"))'軽減税率分(外税対象売上)
    apstrKoushinArray(74) = Clng(Request("txtUchiStandard"))'標準税率分(内税対象売上)
    apstrKoushinArray(75) = Clng(Request("txtUchiReduce"))'軽減税率分(内税対象売上)
    apstrKoushinArray(76) = Clng(Request("txtSyouhiStandard"))'標準税率分(消費税)
    apstrKoushinArray(77) = Clng(Request("txtSyouhiReduce"))'軽減税率分(消費税)
    apstrKoushinArray(78) = Clng(Request("txtUchiSyouhiStandard"))'標準税率分(内税消費税)
    apstrKoushinArray(79) = Clng(Request("txtUchiSyouhiReduce"))'軽減税率分(内税消費税)

	'A_日別売上F2
	apstrKoushinArray(65) = Clng(Request("txtHansokuTaishoUriage"))	'販促対象売上
	apstrKoushinArray(66) = Clng(Request("txtTatekaeKin"))			'立替金
	apstrKoushinArray(67) = Clng(Request("txtRyoshushoHakkouKingaku"))'領収証発行金額
	apstrKoushinArray(68) = Clng(Request("txtHandyken"))			'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
	apstrKoushinArray(69) = Clng(Request("txtHandy"))               'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
	apstrKoushinArray(70) = Clng(Request("txtBeforeKaikeiken"))    	'会計前一括取消件数
	apstrKoushinArray(71) = Clng(Request("txtBeforeKaikei"))        '会計前一括取消金額
	
	'ﾁｹｯﾄ
	apintTicketCnt = Request("hidTicCnt")
	Redim Preserve apstrKoushinTicket(apintTicketCnt,4)
	For xIdx = 0 To apintTicketCnt
		apstrKoushinTicket(xIdx,1) = Request("hidTicNM" & xIdx & "")	'ﾁｹｯﾄ名称
		apstrKoushinTicket(xIdx,2) = Request("hidTicCD" & xIdx & "")	'ﾁｹｯﾄCD
		apstrKoushinTicket(xIdx,3) = Clng(Request("txtTM" & xIdx & ""))	'回数
		apstrKoushinTicket(xIdx,4) = Clng(Request("txtTK" & xIdx & ""))	'金額
	Next

End Sub
%>

<%
Function afGetTourokuData()
'************************************************************************
'*  関数名　　　: Function afGetTourokuData()
'*  機能概要　　: 登録用ﾃﾞｰﾀ(週CD,曜日区分,休日区分)を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xGetsudo
Dim xUriageDate		'売上日
Dim xWeekFirstDay	'週初曜日
Dim xWeekFirstDate	'週初日
Dim xHoliday		'祝日区分
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

	afGetTourokuData = False


	xUriageDate = apstrKoushinArray(2)	'売上日

	'月度を検索
	Call csGetGetudo(xUriageDate , apstrKessanDate , apingGetsudoFlg , xGetsudo)
	'年度を検索
	apstrUriageNendo = cfGetNendo(xGetsudo , apstrKessanMonth , apintNendoFlg)

	'週初曜日,週初日を取得
	xSql = " SELECT 週初曜日,週初日 FROM M_企業 WHERE 企業CD = " & apstrKoushinArray(0)

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetTourokuData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		apintErrCd = 1
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	xWeekFirstDay  = xData(0,0)
	xWeekFirstDate = xData(1,0)
	
	'週CDの取得
	aplngWeekCd = cfGetWeekCd(xUriageDate , xWeekFirstDay , xWeekFirstDate , cfZeroFmt(apstrKessanMonth , 2) & "/" & cfZeroFmt(apstrKessanDate , 2) , apintNendoFlg , apingGetsudoFlg)
	'曜日区分のｾｯﾄ
	apintYoubiKbn = weekday(xUriageDate)


	'入力する売上日が祝日がどうか判断
	xSql = "SELECT 名称 FROM M_祝祭日 WHERE 年月日 = '" & xUriageDate & "'"

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xHoliday, "afGetTourokuData(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		'検索ﾃﾞｰﾀ有り(祝日)
		xHoliday = 2
    Case SQL_DATA_NONE
    	'検索データ無し
		Select Case apintYoubiKbn
		Case 7
			xHoliday = 1
		Case 1
			xHoliday = 2
		Case Else 
			xHoliday = 0
		End Select
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	'休日区分をｾｯﾄ
	apintHolidayKbn = xHoliday


	afGetTourokuData = True

End Function
%>

<%
Function afSearchExist(vTableMode)
'************************************************************************
'*  関数名　　　: Function afSearchExist()
'*  機能概要　　: ﾃﾞｰﾀ存在ﾁｪｯｸ
'*  引数　　　　: vTableMode : ﾃｰﾌﾞﾙの種類
'*  戻り値　　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:ｴﾗｰ
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xData
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT 企業CD"
    If vTableMode = 0 Then
        xSql = xSql & "   FROM A_日別売上F"
    ElseIf vTableMode = 1 Then
        xSql = xSql & "   FROM A_日別売上F2"
    End If
	xSql = xSql & "  WHERE 企業CD = " & apstrKoushinArray(0)
	xSql = xSql & "    AND 店舗CD = " & apstrKoushinArray(1)
	xSql = xSql & "    AND 売上日 = '" & apstrKoushinArray(2) & "'"
	'ﾃﾞｰﾀ検索処理

    xResult = cfSelectFirstData_CPT(xSql, Nothing, xData, "afChkDataExist(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResult
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResult) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select
	
	'戻り値ｾｯﾄ
	afSearchExist = xResult	

End Function
%>

<%
Function afInsertUriage()
'************************************************************************
'*  関数名　　　: Function afInsertUriage()
'*  機能概要　　: A_日別売上F 登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt

	xSql = ""
	xSql = xSql & " INSERT INTO A_日別売上F ("
	xSql = xSql & afMakeUriageKoumoku()
	xSql = xSql & " )VALUES ("
	xSql = xSql &  apstrKoushinArray(0)
	xSql = xSql & ","  & apstrKoushinArray(1)
	xSql = xSql & ",'" & apstrKoushinArray(2) & "'"
	xSql = xSql & ","  & apstrUriageNendo
	xSql = xSql & ","  & aplngWeekCd
	xSql = xSql & ","  & apintYoubiKbn
	xSql = xSql & ","  & apintHolidayKbn
	xSql = xSql & ","  & apstrKoushinArray(3)
	xSql = xSql & ","  & apstrKoushinArray(4)
	xSql = xSql & ","  & apstrKoushinArray(5)
	xSql = xSql & ","  & apstrKoushinArray(6)
	xSql = xSql & ","  & apstrKoushinArray(7)
	xSql = xSql & ","  & apstrKoushinArray(8)
	xSql = xSql & ","  & apstrKoushinArray(9)
	xSql = xSql & ","  & apstrKoushinArray(10)
	xSql = xSql & ","  & apstrKoushinArray(12)
	xSql = xSql & ","  & apstrKoushinArray(13)
	xSql = xSql & ","  & apstrKoushinArray(14)
	xSql = xSql & ","  & apstrKoushinArray(15)
	xSql = xSql & ","  & apstrKoushinArray(16)
	xSql = xSql & ","  & apstrKoushinArray(17)
	xSql = xSql & ","  & apstrKoushinArray(18)
	xSql = xSql & ","  & apstrKoushinArray(19)
	xSql = xSql & ","  & apstrKoushinArray(20)
	xSql = xSql & ","  & apstrKoushinArray(21)
	xSql = xSql & ","  & apstrKoushinArray(22)
	xSql = xSql & ","  & apstrKoushinArray(23)
	xSql = xSql & ","  & apstrKoushinArray(24)
	xSql = xSql & ","  & apstrKoushinArray(25)
	xSql = xSql & ","  & apstrKoushinArray(26)
	xSql = xSql & ","  & apstrKoushinArray(27)
	xSql = xSql & ","  & apstrKoushinArray(28)
	xSql = xSql & ","  & apstrKoushinArray(29)
	xSql = xSql & ","  & apstrKoushinArray(30)
	xSql = xSql & ","  & apstrKoushinArray(31)
	xSql = xSql & ","  & apstrKoushinArray(32)
	xSql = xSql & ","  & apstrKoushinArray(33)
	xSql = xSql & ","  & apstrKoushinArray(34)
	xSql = xSql & ","  & apstrKoushinArray(35)
	xSql = xSql & ","  & apstrKoushinArray(36)
	xSql = xSql & ","  & apstrKoushinArray(37)
	xSql = xSql & ","  & apstrKoushinArray(38)
	xSql = xSql & ","  & apstrKoushinArray(39)
	xSql = xSql & ","  & apstrKoushinArray(40)
	xSql = xSql & ","  & apstrKoushinArray(41)
	xSql = xSql & ","  & apstrKoushinArray(42)
	xSql = xSql & ","  & apstrKoushinArray(43)
	xSql = xSql & ","  & apstrKoushinArray(44)
	xSql = xSql & ","  & apstrKoushinArray(45)
	xSql = xSql & ","  & apstrKoushinArray(46)
	xSql = xSql & ","  & apstrKoushinArray(47)
	xSql = xSql & ","  & apstrKoushinArray(48)
	xSql = xSql & ","  & apstrKoushinArray(49)
	xSql = xSql & ","  & apstrKoushinArray(50)
	xSql = xSql & ","  & apstrKoushinArray(51)
	xSql = xSql & ","  & apstrKoushinArray(52)
	xSql = xSql & ","  & apstrKoushinArray(53)
	xSql = xSql & ","  & apstrKoushinArray(54)
	xSql = xSql & ","  & apstrKoushinArray(55)
	xSql = xSql & ","  & apstrKoushinArray(56)
	xSql = xSql & ","  & apstrKoushinArray(57)
	xSql = xSql & ","  & apstrKoushinArray(58)
	xSql = xSql & ","  & apstrKoushinArray(59)
	xSql = xSql & ","  & apstrKoushinArray(60)
	xSql = xSql & ","  & apstrKoushinArray(61)
	xSql = xSql & ","  & apstrKoushinArray(62)
	xSql = xSql & ","  & apstrKoushinArray(63)
	xSql = xSql & ","  & apstrKoushinArray(64)
	xSql = xSql & ",'" & apstrTourokuSession & "'"
	xSql = xSql & ",'" & apstrTourokuSysDate & "'"
    xSql = xSql & ","  & apstrKoushinArray(72)
    xSql = xSql & ","  & apstrKoushinArray(73)
    xSql = xSql & ","  & apstrKoushinArray(74)
    xSql = xSql & ","  & apstrKoushinArray(75)
    xSql = xSql & ","  & apstrKoushinArray(76)
    xSql = xSql & ","  & apstrKoushinArray(77)
    xSql = xSql & ","  & apstrKoushinArray(78)
    xSql = xSql & ","  & apstrKoushinArray(79)
    xSql = xSql & ")"
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afInsertUriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select
	
	afInsertUriage = True

End Function
%>

<%
Function afUpdateUriage()
'************************************************************************
'*  関数名　　　: Function afUpdateUriage()
'*  機能概要　　: A_日別売上F 更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt

	afUpdateUriage = False

	xSql = ""
	xSql = xSql & " UPDATE A_日別売上F SET "
	xSql = xSql & "  天候 = " & apstrKoushinArray(3)
	xSql = xSql & " ,総売上 = " & apstrKoushinArray(4)
	xSql = xSql & " ,割引件数 = " & apstrKoushinArray(5)
	xSql = xSql & " ,割引金額 = " & apstrKoushinArray(6)
	xSql = xSql & " ,値引件数 = " & apstrKoushinArray(7)
	xSql = xSql & " ,値引金額 = " & apstrKoushinArray(8)
	xSql = xSql & " ,販促券件数 = " & apstrKoushinArray(9)
	xSql = xSql & " ,販促券金額 = " & apstrKoushinArray(10)
	xSql = xSql & " ,ｻｰﾋﾞｽ料 = " & apstrKoushinArray(12)
	xSql = xSql & " ,純売上 = " & apstrKoushinArray(13)
	xSql = xSql & " ,外税対象売上 = " & apstrKoushinArray(14)
	xSql = xSql & " ,内税対象売上 = " & apstrKoushinArray(15)
	xSql = xSql & " ,非課税対象売上 = " & apstrKoushinArray(16)
	xSql = xSql & " ,消費税 = " & apstrKoushinArray(17)
	xSql = xSql & " ,内税消費税 = " & apstrKoushinArray(18)
	xSql = xSql & " ,組数 = " & apstrKoushinArray(19)
	xSql = xSql & " ,客数 = " & apstrKoushinArray(20)
	xSql = xSql & " ,現金売上件数 = " & apstrKoushinArray(21)
	xSql = xSql & " ,現金売上金額 = " & apstrKoushinArray(22)
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上件数 = " & apstrKoushinArray(23)
	xSql = xSql & " ,ｸﾚｼﾞｯﾄ売上金額 = " & apstrKoushinArray(24)
	xSql = xSql & " ,金券売上件数 = " & apstrKoushinArray(25)
	xSql = xSql & " ,金券売上金額 = " & apstrKoushinArray(26)
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり件数 = " & apstrKoushinArray(27)
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭あり金額 = " & apstrKoushinArray(28)
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし件数 = " & apstrKoushinArray(29)
	xSql = xSql & " ,ｸｰﾎﾟﾝ売上釣銭なし金額 = " & apstrKoushinArray(30)
	xSql = xSql & " ,掛売売上件数 = " & apstrKoushinArray(31)
	xSql = xSql & " ,掛売売上金額 = " & apstrKoushinArray(32)
	xSql = xSql & " ,端数値引件数 = " & apstrKoushinArray(33)
	xSql = xSql & " ,端数値引金額 = " & apstrKoushinArray(34)
	xSql = xSql & " ,戻し件数 = " & apstrKoushinArray(35)
	xSql = xSql & " ,戻し金額 = " & apstrKoushinArray(36)
	xSql = xSql & " ,訂正件数 = " & apstrKoushinArray(37)
	xSql = xSql & " ,訂正金額 = " & apstrKoushinArray(38)
	xSql = xSql & " ,準備金 = " & apstrKoushinArray(39)
	xSql = xSql & " ,入金件数 = " & apstrKoushinArray(40)
	xSql = xSql & " ,入金金額 = " & apstrKoushinArray(41)
	xSql = xSql & " ,出金件数 = " & apstrKoushinArray(42)
	xSql = xSql & " ,出金金額 = " & apstrKoushinArray(43)
	xSql = xSql & " ,返金件数 = " & apstrKoushinArray(44)
	xSql = xSql & " ,返金金額 = " & apstrKoushinArray(45)
	xSql = xSql & " ,ﾚｼﾞ残高 = " & apstrKoushinArray(46)
	xSql = xSql & " ,銀行入金額 = " & apstrKoushinArray(47)
	xSql = xSql & " ,釣銭回収額 = " & apstrKoushinArray(48)
	xSql = xSql & " ,過不足 = " & apstrKoushinArray(49)
	xSql = xSql & " ,仕入準備金 = " & apstrKoushinArray(50)
	xSql = xSql & " ,仕入金 = " & apstrKoushinArray(51)
	xSql = xSql & " ,繰越準備金 = " & apstrKoushinArray(52)
	xSql = xSql & " ,入金後過不足 = " & apstrKoushinArray(53)
	xSql = xSql & " ,金種10000 = " & apstrKoushinArray(54)
	xSql = xSql & " ,金種5000 = " & apstrKoushinArray(55)
	xSql = xSql & " ,金種2000 = " & apstrKoushinArray(56)
	xSql = xSql & " ,金種1000 = " & apstrKoushinArray(57)
	xSql = xSql & " ,金種500 = " & apstrKoushinArray(58)
	xSql = xSql & " ,金種100 = " & apstrKoushinArray(59)
	xSql = xSql & " ,金種50 = " & apstrKoushinArray(60)
	xSql = xSql & " ,金種10 = " & apstrKoushinArray(61)
	xSql = xSql & " ,金種5 = " & apstrKoushinArray(62)
	xSql = xSql & " ,金種1 = " & apstrKoushinArray(63)
	xSql = xSql & " ,値割引税 = " & apstrKoushinArray(64)
	xSql = xSql & " ,ﾕｰｻﾞID = '" & apstrTourokuSession & "'"
	xSql = xSql & " ,更新日付 = '" & apstrTourokuSysDate & "'"
    xSql = xSql & " ,外税対象売上_標準税率分 = " & apstrKoushinArray(72)
    xSql = xSql & " ,外税対象売上_軽減税率分 = " & apstrKoushinArray(73)
    xSql = xSql & " ,内税対象売上_標準税率分 = " & apstrKoushinArray(74)
    xSql = xSql & " ,内税対象売上_軽減税率分 = " & apstrKoushinArray(75)
    xSql = xSql & " ,消費税_標準税率分 = " & apstrKoushinArray(76)
    xSql = xSql & " ,消費税_軽減税率分 = " & apstrKoushinArray(77)
    xSql = xSql & " ,内税消費税_標準税率分 = " & apstrKoushinArray(78)
    xSql = xSql & " ,内税消費税_軽減税率分 = " & apstrKoushinArray(79)
	xSql = xSql & " WHERE 企業CD = " & apstrKoushinArray(0)
	xSql = xSql & "   AND 店舗CD = " & apstrKoushinArray(1)
	xSql = xSql & "   AND 売上日 = '" & apstrKoushinArray(2) & "'"

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdateUriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select
	
	afUpdateUriage = True

End Function
%>

<%
Function afTourokuTicket()
'************************************************************************
'*  関数名　　　: Function afTourokuTicket()
'*  機能概要　　: A_日別チケット売上F 登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: ﾁｹｯﾄ売上はDelete & Insert
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'************************************************************************
Dim xSql
Dim xIdx
Dim xResultCode
Dim xResultCnt

	afTourokuTicket = False

	'*** DELETE ***
	xSql = ""
	xSql = xSql & " DELETE FROM A_日別チケット売上F"
	xSql = xSql & "  WHERE 企業CD = " & apstrKoushinArray(0)
	xSql = xSql & "    AND 店舗CD = " & apstrKoushinArray(1)
	xSql = xSql & "    AND 売上日 = '" & apstrKoushinArray(2) & "'"

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afTourokuTicket(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

	'*** INSERT ***
	For xIdx = 0 To apintTicketCnt
		If Ccur(apstrKoushinTicket(xIdx,4)) <> 0 Or Ccur(apstrKoushinTicket(xIdx,3)) <> 0 Then
		'0件データは登録しない
			xSql = ""
			xSql = xSql & " INSERT INTO A_日別チケット売上F ("
			xSql = xSql & "  企業CD"
			xSql = xSql & " ,店舗CD"
			xSql = xSql & " ,売上日"
			xSql = xSql & " ,ﾁｹｯﾄCD"
			xSql = xSql & " ,ﾁｹｯﾄ名称"
			xSql = xSql & " ,件数"
			xSql = xSql & " ,金額"
			xSql = xSql & " ,ﾕｰｻﾞID"
			xSql = xSql & " ,更新日付"
			xSql = xSql & " )VALUES("
			xSql = xSql &         apstrKoushinArray(0)
			xSql = xSql & " ,"  & apstrKoushinArray(1)
			xSql = xSql & " ,'" & apstrKoushinArray(2) & "'"
			xSql = xSql & " ,"  & apstrKoushinTicket(xIdx,2)
			xSql = xSql & " ,'" & apstrKoushinTicket(xIdx,1) & "'"
			xSql = xSql & " ,"  & apstrKoushinTicket(xIdx,3)
			xSql = xSql & " ,"  & apstrKoushinTicket(xIdx,4)
			xSql = xSql & " ,'" & apstrTourokuSession & "'"
			xSql = xSql & " ,'" & apstrTourokuSysDate & "')"

            xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afTourokuTicket(meisai.asp)", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
			        apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
			        apintErrCd = G_CON_RESULT_CODE_NG
                End If
		        Exit Function
            End Select
		End If
	Next

	afTourokuTicket = True

End Function
%>

<%
Function afInsert2Uriage()
'************************************************************************
'*  関数名　　　: Function afInsert2Uriage()
'*  機能概要　　: A_日別売上F2 登録処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.4.9 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt

	xSql = ""
	xSql = xSql & " INSERT INTO A_日別売上F2 ("
	xSql = xSql & afMakeUriage2Koumoku()
	xSql = xSql & " )VALUES ("
	xSql = xSql &  apstrKoushinArray(0)
	xSql = xSql & ","  & apstrKoushinArray(1)
	xSql = xSql & ",'" & apstrKoushinArray(2) & "'"
	xSql = xSql & ","  & apstrKoushinArray(65)			'販促対象売上
	xSql = xSql & ","  & apstrKoushinArray(66)			'立替金
	'xSql = xSql & ","  & 0								'領収証発行金額
	xSql = xSql & ","  & apstrKoushinArray(67)			'領収証発行金額
	xSql = xSql & ","  & apstrKoushinArray(68)			'ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数
	xSql = xSql & ","  & apstrKoushinArray(69)			'ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額
	xSql = xSql & ","  & apstrKoushinArray(70)			'会計前一括取消件数
	xSql = xSql & ","  & apstrKoushinArray(71)			'会計前一括取消金額
	xSql = xSql & ",'" & apstrTourokuSession & "'"
	xSql = xSql & ",'" & apstrTourokuSysDate & "')"

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afInsert2Uriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select
	
	afInsert2Uriage = True

End Function
%>

<%
Function afUpdate2Uriage()
'************************************************************************
'*  関数名　　　: Function afUpdate2Uriage()
'*  機能概要　　: A_日別売上F2 更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.4.9 新規作成 by 神田
'*              : Rev 16.1.26 No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt

	afUpdate2Uriage = False

	xSql = ""
	xSql = xSql & " UPDATE A_日別売上F2 SET "
	xSql = xSql & "  販促対象売上 = " & apstrKoushinArray(65)
	xSql = xSql & " ,立替金 = " & apstrKoushinArray(66)
	xSql = xSql & " ,領収証発行金額 = " & apstrKoushinArray(67)
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数 = " & apstrKoushinArray(68)
	xSql = xSql & " ,ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額 = " & apstrKoushinArray(69)
	xSql = xSql & " ,会計前一括取消件数 = " & apstrKoushinArray(70)
	xSql = xSql & " ,会計前一括取消金額 = " & apstrKoushinArray(71)
	xSql = xSql & " ,ﾕｰｻﾞID = '" & apstrTourokuSession & "'"
	xSql = xSql & " ,更新日付 = '" & apstrTourokuSysDate & "'"
	xSql = xSql & " WHERE 企業CD = " & apstrKoushinArray(0)
	xSql = xSql & "   AND 店舗CD = " & apstrKoushinArray(1)
	xSql = xSql & "   AND 売上日 = '" & apstrKoushinArray(2) & "'"

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdate2Uriage(meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
			apintErrCd = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select
	
	afUpdate2Uriage = True

End Function
%>

<%
Function afIncrement(ByRef rIndex)
'************************************************************************
'*  関数名      : Function afIncrement
'*  機能概要    : インクリメント（TabIndex付番用）
'*  引数        : rIndex ※参照渡し
'*  戻り値　　　: rIndexに 1 加算した値
'************************************************************************
	rIndex = rIndex + 1
	afIncrement = rIndex
End Function

Sub asMakeMeisaiHtml()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHtml()
'*  機能概要    : 明細を表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.7.11  新規作成 by 神田
'*              : Rev 16.1.26  No.15_060 取消項目追加及びレシート取消情報内訳機能  by 力久
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 19.5.27 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 松尾み
'*              : Rev 19.8.27 NEC連携での金券反映に関して（s-964）　の対応追記 by 白水
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
Dim xWeatherArray
Dim xIdx
Dim xTabIndex
xTabIndex = 0

	'天候のｾﾚｸﾄﾎﾞｯｸｽ用配列
	Redim xWeatherArray(2,5)
	xWeatherArray(0,0) = 0
	xWeatherArray(1,0) = "未入力"
	xWeatherArray(0,1) = 1
	xWeatherArray(1,1) = "晴"
	xWeatherArray(0,2) = 2
	xWeatherArray(1,2) = "曇"
	xWeatherArray(0,3) = 3
	xWeatherArray(1,3) = "雨"
	xWeatherArray(0,4) = 4
	xWeatherArray(1,4) = "雪"
	xWeatherArray(0,5) = 5
	xWeatherArray(1,5) = "その他"
%>
<%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'PC・ﾀﾌﾞﾚｯﾄ%>
<!-- ﾀｲﾄﾙ部 -->
<div class="divKensakuJyoken">
	<table>
		<tr>
			<td nowrap class="cell_left">売上日&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">
				<% = Left(apstrSelUriage,4) %>年&nbsp;
				<% = Mid(apstrSelUriage,6,2) %>月&nbsp;
				<% = Right(apstrSelUriage,2) %>日&nbsp;
				(<% = WeekDayName(Weekday(apstrSelUriage),True) %>)</td>
<%	If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
			<td nowrap class="cell_left" style="padding-left:35px;">店舗名&nbsp;&nbsp;&nbsp;：</td>
			<td nowrap class="cell_left" style="padding-left:5px;">&nbsp;<% = apstrSelTenpoName %></td>
<%	End If%>
		</tr>
	</table>
</div>
<br>
<%End If%>

<!-- 入力部 -->
<form name="frmMeisai" method="post" action="default.asp" target="_self" onsubmit="return false">
<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
<tr valign="top"><td>

	<table width="100%" class="tbl_radius tbl_border<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %> tbl_smartphone<% End If %>">

	<%'* 天候 *%>
	<tr height="24px">
        <%
        If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
            'PC・ﾀﾌﾞﾚｯﾄ%>
		    <td nowrap class="cell_header cell_left" width="110px">  ★ 天候 ★</td>
		    <td nowrap class="cell_field cell_right" width="130px">&nbsp;</td>
		    <td nowrap class="cell_field cell_left" width="130px">&nbsp;&nbsp;
        
        <% Else 'SmartPhone%>
		    <td nowrap class="cell_header cell_left">  ★ 天候 ★</td>
		    <td nowrap class="cell_field cell_right" width="30%">&nbsp;</td>
		    <td nowrap class="cell_field cell_left" width="39%">&nbsp;&nbsp;
        <%
        End If%>

		<%If Cstr(apintInputControl) = "0" Then%>	
				<select width="80px" size='1' name="selWether" style="HEIGHT: 20px; WIDTH: 80px">
			<%For xIdx = 0 To Ubound(xWeatherArray,2)%>
				<%If Cstr(xWeatherArray(0,xIdx)) = Cstr(apstrTblData(7,0)) Then%>
					<option value="<%= xWeatherArray(0,xIdx) %>" selected><%= xWeatherArray(1,xIdx) %></option>
				<%Else%>
					<option value="<%= xWeatherArray(0,xIdx) %>"><%= xWeatherArray(1,xIdx) %></option>
				<%End If%>
			<%Next%>
				</select>
		<%Else%>
			<%For xIdx = 0 To Ubound(xWeatherArray,2)
				If Cstr(xWeatherArray(0,xIdx)) = Cstr(apstrTblData(7,0)) Then%>
					<label><%= xWeatherArray(1,xIdx) %></label>
			<%	End If
			Next%>
		<%End If%>
		</td>
	</tr>
	<%'* 総売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">総売上</td>
		<td nowrap class="cell_field cell_right">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtSouuri" maxlength=11 class="txtNum11" value="<%=apstrTblData(8,0)%>"
			 onchange="afSetUriage(<%=apintHasuu%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblSouuri" class="numberArea number11"><% cwStr(apstrTblData(8,0))%></div>
				<input type="hidden" id="txtSouuri" name="txtSouuri"  value="<% cwStr(apstrTblData(8,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 割引 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;割引</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtWaribikiKumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(9,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;組&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">組</div>
				<div id="lblWaribikiKumi" class="numberArea number7"><% cwStr(apstrTblData(9,0))%></div>
				<input type="hidden" id="txtWaribikiKumi" name="txtWaribikiKumi"  value="<% cwStr(apstrTblData(9,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtWaribiki" maxlength=11 class="txtNum11" value="<%=apstrTblData(10,0)%>"
			 onchange="afSetUriage(<%=apintHasuu%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblWaribiki" class="numberArea number11"><% cwStr(apstrTblData(10,0))%></div>
				<input type="hidden" id="txtWaribiki" name="txtWaribiki"  value="<% cwStr(apstrTblData(10,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 値引 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;値引</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNebikiKumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(11,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;組&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">組</div>
				<div id="lblNebikiKumi" class="numberArea number7"><% cwStr(apstrTblData(11,0))%></div>
				<input type="hidden" id="txtNebikiKumi" name="txtNebikiKumi"  value="<% cwStr(apstrTblData(11,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNebiki" maxlength=11 class="txtNum11" value="<%=apstrTblData(12,0)%>"
			 onchange="afSetUriage(<%=apintHasuu%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblNebiki" class="numberArea number11"><% cwStr(apstrTblData(12,0))%></div>
				<input type="hidden" id="txtNebiki" name="txtNebiki"  value="<% cwStr(apstrTblData(12,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 販促券 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;販促券</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHansokuKumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(13,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lblHansokuKumi" class="numberArea number7"><% cwStr(apstrTblData(13,0))%></div>
				<input type="hidden" id="txtHansokuKumi" name="txtHansokuKumi"  value="<% cwStr(apstrTblData(13,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHansoku" maxlength=11 class="txtNum11" value="<%=apstrTblData(14,0)%>"
			 onchange="afSetUriage(<%=apintHasuu%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHansoku" class="numberArea number11"><% cwStr(apstrTblData(14,0))%></div>
				<input type="hidden" id="txtHansoku" name="txtHansoku"  value="<% cwStr(apstrTblData(14,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 値引後売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">値引後売上</td>
		<td nowrap class="cell_field cell_right">
		<%if apintHasuu <> "0" then%>
			<span class = "color-red">端数値引後</span>
		<%end if%>
		&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtNebikigo"><%=apstrTblData(0,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* ｻｰﾋﾞｽ料 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">ｻｰﾋﾞｽ料</td>
		<td nowrap class="cell_field cell_right">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtService" maxlength=11 class="txtNum11" value="<%=apstrTblData(15,0)%>"
			 onchange="afSetUriage(<%=apintHasuu%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblService" class="numberArea number11"><% cwStr(apstrTblData(15,0))%></div>
				<input type="hidden" id="txtService" name="txtService"  value="<% cwStr(apstrTblData(15,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 純売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">純売上</td>
		<td nowrap class="cell_field cell_right">
		<%if apintHasuu <> "0" then%>
			<span class = "color-red">端数値引後</span>
		<%end if%>
		&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" align="right" id="txtJyunuri"><%=apstrTblData(16,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 外税対象売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">外税対象売上</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
            <% If apstrSelUriage >= apstrReducedTaxRateStartDate Then %>
                <label style="margin-right:1px" id="lblSotoGoukei"><% cwStr(apstrTblData(17,0))%></label>&nbsp;円&nbsp;
                <input type="hidden" id="txtSoto" name="txtSoto"  value="<% cwStr(apstrTblData(17,0))%>" />
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		            <input type=text name="txtSoto" maxlength=11 class="txtNum11" value="<%=apstrTblData(17,0)%>"
		             onchange="afCanmaFormat(this);"
		             onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
		            <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblSoto" class="numberArea number11"><% cwStr(apstrTblData(17,0))%></div>
		            	<input type="hidden" id="txtSoto" name="txtSoto"  value="<% cwStr(apstrTblData(17,0))%>" />
		            </div>
		        <% End If %>
            <% End If %>
		</td>
	</tr>
    <% If apstrSelUriage >= apstrReducedTaxRateStartDate  Then %>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtSotoStandard" maxlength=11 class="txtNum11" value="<%=apstrTblData(70,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtSotoStandard, document.frmMeisai.txtSotoReduce, lblSotoGoukei, document.frmMeisai.txtSoto);"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblSotoStandard" class="numberArea number11"><% cwStr(apstrTblData(70,0))%></div>
		            	<input type="hidden" id="txtSotoStandard" name="txtSotoStandard"  value="<% cwStr(apstrTblData(70,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtSotoReduce" maxlength=11 class="txtNum11" value="<%=apstrTblData(71,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtSotoStandard, document.frmMeisai.txtSotoReduce, lblSotoGoukei, document.frmMeisai.txtSoto);"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblSotoReduce" class="numberArea number11"><% cwStr(apstrTblData(71,0))%></div>
		            	<input type="hidden" id="txtSotoReduce" name="txtSotoReduce"  value="<% cwStr(apstrTblData(71,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
    <% End If %>
	<%'* 内税対象売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">内税対象売上</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
            <% If apstrSelUriage >= apstrReducedTaxRateStartDate Then %>
                <label style="margin-right:1px" id="lblUchiGoukei"><%=apstrTblData(18,0)%></label>&nbsp;円&nbsp;
                <input type="hidden" id="txtUchi" name="txtUchi"  value="<% cwStr(apstrTblData(18,0))%>" />
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			        <input type=text name="txtUchi" maxlength=11 class="txtNum11" value="<%=apstrTblData(18,0)%>"
			         onchange="afCanmaFormat(this);"
			         onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
			        <div class="clearfix">
			        	<div class="textTani">円</div>
			        	<div id="lblUchi" class="numberArea number11"><% cwStr(apstrTblData(18,0))%></div>
			        	<input type="hidden" id="txtUchi" name="txtUchi"  value="<% cwStr(apstrTblData(18,0))%>" />
			        </div>
			    <% End If %>
            <% End If %>
		</td>
	</tr>
    <% If apstrSelUriage >= apstrReducedTaxRateStartDate  Then %>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtUchiStandard" maxlength=11 class="txtNum11" value="<%=apstrTblData(72,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtUchiStandard, document.frmMeisai.txtUchiReduce, lblUchiGoukei, document.frmMeisai.txtUchi);"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblUchiStandard" class="numberArea number11"><% cwStr(apstrTblData(72,0))%></div>
		            	<input type="hidden" id="txtUchiStandard" name="txtUchiStandard"  value="<% cwStr(apstrTblData(72,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtUchiReduce" maxlength=11 class="txtNum11" value="<%=apstrTblData(73,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtUchiStandard, document.frmMeisai.txtUchiReduce, lblUchiGoukei, document.frmMeisai.txtUchi);"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblUchiReduce" class="numberArea number11"><% cwStr(apstrTblData(73,0))%></div>
		            	<input type="hidden" id="txtUchiReduce" name="txtUchiReduce"  value="<% cwStr(apstrTblData(73,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
    <% End If %>
	<%'* 非課税対象売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">非課税対象売上</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHika" maxlength=11 class="txtNum11" value="<%=apstrTblData(19,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHika" class="numberArea number11"><% cwStr(apstrTblData(19,0))%></div>
				<input type="hidden" id="txtHika" name="txtHika"  value="<% cwStr(apstrTblData(19,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 消費税 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">消費税</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
            <% If apstrSelUriage >= apstrReducedTaxRateStartDate Then %>
                <label style="margin-right:1px" id="lblSyouhiGoukei"><% cwStr(apstrTblData(20,0))%></label>&nbsp;円&nbsp;
                <input type="hidden" id="txtSyouhi" name="txtSyouhi"  value="<% cwStr(apstrTblData(20,0))%>" />
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		            <input type=text name="txtSyouhi" maxlength=11 class="txtNum11" value="<%=apstrTblData(20,0)%>"
		             onchange="afSetGoukei();"
		             onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
		            <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblSyouhi" class="numberArea number11"><% cwStr(apstrTblData(20,0))%></div>
		            	<input type="hidden" id="txtSyouhi" name="txtSyouhi"  value="<% cwStr(apstrTblData(20,0))%>" />
		            </div>
		        <% End If %>
            <% End If %>
		</td>
	</tr>
    <% If apstrSelUriage >= apstrReducedTaxRateStartDate  Then %>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtSyouhiStandard" maxlength=11 class="txtNum11" value="<%=apstrTblData(74,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtSyouhiStandard, document.frmMeisai.txtSyouhiReduce, lblSyouhiGoukei, document.frmMeisai.txtSyouhi);afSetGoukei();"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblSyouhiStandard" class="numberArea number11"><% cwStr(apstrTblData(74,0))%></div>
		            	<input type="hidden" id="txtSyouhiStandard" name="txtSyouhiStandard"  value="<% cwStr(apstrTblData(74,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtSyouhiReduce" maxlength=11 class="txtNum11" value="<%=apstrTblData(75,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtSyouhiStandard, document.frmMeisai.txtSyouhiReduce, lblSyouhiGoukei, document.frmMeisai.txtSyouhi);afSetGoukei();"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblSyouhiReduce" class="numberArea number11"><% cwStr(apstrTblData(75,0))%></div>
		            	<input type="hidden" id="txtSyouhiReduce" name="txtSyouhiReduce"  value="<% cwStr(apstrTblData(75,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
    <% End If %>
	<%'* (内税消費税) *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">(内税消費税)</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
            <% If apstrSelUriage >= apstrReducedTaxRateStartDate Then %>
                <label style="margin-right:1px" id="lblUchiSyouhiGoukei"><%=apstrTblData(21,0)%></label>&nbsp;円&nbsp;
                <input type="hidden" id="txtUchiSyouhi" name="txtUchiSyouhi"  value="<% cwStr(apstrTblData(21,0))%>" />
            <% Else %>
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		        <input type=text name="txtUchiSyouhi" maxlength=11 class="txtNum11" value="<%=apstrTblData(21,0)%>"
		         onchange="afSetGoukei();"
		         onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
		            <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblUchiSyouhi" class="numberArea number11"><% cwStr(apstrTblData(21,0))%></div>
		            	<input type="hidden" id="txtUchiSyouhi" name="txtUchiSyouhi"  value="<% cwStr(apstrTblData(21,0))%>" />
		            </div>
		        <% End If %>
            <% End If %>
		</td>
	</tr>
    <% If apstrSelUriage >= apstrReducedTaxRateStartDate  Then %>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;標準税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtUchiSyouhiStandard" maxlength=11 class="txtNum11" value="<%=apstrTblData(76,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtUchiSyouhiStandard, document.frmMeisai.txtUchiSyouhiReduce, lblUchiSyouhiGoukei, document.frmMeisai.txtUchiSyouhi);"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblUchiSyouhiStandard" class="numberArea number11"><% cwStr(apstrTblData(76,0))%></div>
		            	<input type="hidden" id="txtUchiSyouhiStandard" name="txtUchiSyouhiStandard"  value="<% cwStr(apstrTblData(76,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
        <tr>
            <td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;軽減税率分</td>
            <td nowrap class="cell_field">&nbsp;</td>
            <td nowrap class="cell_field cell_right">
                <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
                <input type=text name="txtUchiSyouhiReduce" maxlength=11 class="txtNum11" value="<%=apstrTblData(77,0)%>"
	    	    	 onchange="afSetReducedTaxRateItemGoukei(document.frmMeisai.txtUchiSyouhiStandard, document.frmMeisai.txtUchiSyouhiReduce, lblUchiSyouhiGoukei, document.frmMeisai.txtUchiSyouhi);"
	    	    	 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
                <% Else %>
                    <div class="clearfix">
		            	<div class="textTani">円</div>
		            	<div id="lblUchiSyouhiReduce" class="numberArea number11"><% cwStr(apstrTblData(77,0))%></div>
		            	<input type="hidden" id="txtUchiSyouhiReduce" name="txtUchiSyouhiReduce"  value="<% cwStr(apstrTblData(77,0))%>" />
		            </div>
                <% End If %>
            </td>
        </tr>
    <% End If %>
	<%'* 値割引税 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">値割引税</td>
		<td nowrap class="cell_field cell_right">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNewaribikiZei" maxlength=11 class="txtNum11" value="<%=apstrTblData(67,0)%>"
			 onchange="afSetGoukei();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblNewaribikiZei" class="numberArea number11"><% cwStr(apstrTblData(67,0))%></div>
				<input type="hidden" id="txtNewaribikiZei" name="txtNewaribikiZei"  value="<% cwStr(apstrTblData(67,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 合計 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">合計</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtGoukei"><%=apstrGoukeiData(1,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 組数 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">組数</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(22,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;組&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">組</div>
				<div id="lblKumi" class="numberArea number7"><% cwStr(apstrTblData(22,0))%></div>
				<input type="hidden" id="txtKumi" name="txtKumi"  value="<% cwStr(apstrTblData(22,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* 客数 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">客数</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKyaku" maxlength=7 class="txtNum7" value="<%=apstrTblData(23,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;名&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">名</div>
				<div id="lblKyaku" class="numberArea number7"><% cwStr(apstrTblData(23,0))%></div>
				<input type="hidden" id="txtKyaku" name="txtKyaku"  value="<% cwStr(apstrTblData(23,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* 支払内訳 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">支払内訳</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* 現金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;現金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtGenkumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(24,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblGenkumi" class="numberArea number7"><% cwStr(apstrTblData(24,0))%></div>
				<input type="hidden" id="txtGenkumi" name="txtGenkumi"  value="<% cwStr(apstrTblData(24,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtGen" maxlength=11 class="txtNum11" value="<%=apstrTblData(25,0)%>"
			 onchange="afGenkin();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblGen" class="numberArea number11"><% cwStr(apstrTblData(25,0))%></div>
				<input type="hidden" id="txtGen" name="txtGen"  value="<% cwStr(apstrTblData(25,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* クレジット *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;クレジット</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCrekumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(26,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblCrekumi" class="numberArea number7"><% cwStr(apstrTblData(26,0))%></div>
				<input type="hidden" id="txtCrekumi" name="txtCrekumi"  value="<% cwStr(apstrTblData(26,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCre" maxlength=11 class="txtNum11" value="<%=apstrTblData(27,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblCre" class="numberArea number11"><% cwStr(apstrTblData(27,0))%></div>
				<input type="hidden" id="txtCre" name="txtCre"  value="<% cwStr(apstrTblData(27,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 金券 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;金券</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKinkumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(28,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblKinkumi" class="numberArea number7"><% cwStr(apstrTblData(28,0))%></div>
				<input type="hidden" id="txtKinkumi" name="txtKinkumi"  value="<% cwStr(apstrTblData(28,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKin" maxlength=11 class="txtNum11" value="<%=apstrTblData(29,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKin" class="numberArea number11"><% cwStr(apstrTblData(29,0))%></div>
				<input type="hidden" id="txtKin" name="txtKin"  value="<% cwStr(apstrTblData(29,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* ｸｰﾎﾟﾝ(釣銭有) *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;ｸｰﾎﾟﾝ
			<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%><br>&nbsp;&nbsp;&nbsp;&nbsp;<%End If%>(釣銭有)</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTAkumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(30,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblCTAkumi" class="numberArea number7"><% cwStr(apstrTblData(30,0))%></div>
				<input type="hidden" id="txtCTAkumi" name="txtCTAkumi"  value="<% cwStr(apstrTblData(30,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTA" maxlength=11 class="txtNum11" value="<%=apstrTblData(31,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblCTA" class="numberArea number11"><% cwStr(apstrTblData(31,0))%></div>
				<input type="hidden" id="txtCTA" name="txtCTA"  value="<% cwStr(apstrTblData(31,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* ｸｰﾎﾟﾝ(釣銭無) *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;ｸｰﾎﾟﾝ
			<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%><br>&nbsp;&nbsp;&nbsp;&nbsp;<%End If%>(釣銭無)</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTNkumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(32,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblCTNkumi" class="numberArea number7"><% cwStr(apstrTblData(32,0))%></div>
				<input type="hidden" id="txtCTNkumi" name="txtCTNkumi"  value="<% cwStr(apstrTblData(32,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtCTN" maxlength=11 class="txtNum11" value="<%=apstrTblData(33,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblCTN" class="numberArea number11"><% cwStr(apstrTblData(33,0))%></div>
				<input type="hidden" id="txtCTN" name="txtCTN"  value="<% cwStr(apstrTblData(33,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 掛売 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;掛売</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKakekumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(34,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblKakekumi" class="numberArea number7"><% cwStr(apstrTblData(34,0))%></div>
				<input type="hidden" id="txtKakekumi" name="txtKakekumi"  value="<% cwStr(apstrTblData(34,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKake" maxlength=11 class="txtNum11" value="<%=apstrTblData(35,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKake" class="numberArea number11"><% cwStr(apstrTblData(35,0))%></div>
				<input type="hidden" id="txtKake" name="txtKake"  value="<% cwStr(apstrTblData(35,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 端数値引 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">&nbsp;&nbsp;&nbsp;&nbsp;端数値引</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHasukumi" maxlength=7 class="txtNum7" value="<%=apstrTblData(36,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblHasukumi" class="numberArea number7"><% cwStr(apstrTblData(36,0))%></div>
				<input type="hidden" id="txtHasukumi" name="txtHasukumi"  value="<% cwStr(apstrTblData(36,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHasu" maxlength=11 class="txtNum11" value="<%=apstrTblData(37,0)%>"
			 onchange="afSetUriage(<%=apintHasuu%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHasu" class="numberArea number11"><% cwStr(apstrTblData(37,0))%></div>
				<input type="hidden" id="txtHasu" name="txtHasu"  value="<% cwStr(apstrTblData(37,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">取消</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field">&nbsp;</td>
	</tr>
	<%'* ﾊﾝﾃﾞｨﾒﾆｭｰ取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
               <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"ﾊﾝﾃﾞｨﾒﾆｭｰ<br>取消","ﾊﾝﾃﾞｨﾒﾆｭｰ取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHandyken" maxlength=7 class="txtNum7" value="<%=apstrTbl2Data(6,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblHandyken" class="numberArea number7"><% cwStr(apstrTbl2Data(6,0))%></div>
				<input type="hidden" id="txtHandyken" name="txtHandyken"  value="<% cwStr(apstrTbl2Data(6,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHandy" maxlength=11 class="txtNum11" value="<%=apstrTbl2Data(7,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHandy" class="numberArea number11"><% cwStr(apstrTbl2Data(7,0))%></div>
				<input type="hidden" id="txtHandy" name="txtHandy"  value="<% cwStr(apstrTbl2Data(7,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* POSﾒﾆｭｰ取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
              <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"POSﾒﾆｭｰ<br>取消","POSﾒﾆｭｰ取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTeiken" maxlength=7 class="txtNum7" value="<%=apstrTblData(40,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblTeiken" class="numberArea number7"><% cwStr(apstrTblData(40,0))%></div>
				<input type="hidden" id="txtTeiken" name="txtTeiken"  value="<% cwStr(apstrTblData(40,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTei" maxlength=11 class="txtNum11" value="<%=apstrTblData(41,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblTei" class="numberArea number11"><% cwStr(apstrTblData(41,0))%></div>
				<input type="hidden" id="txtTei" name="txtTei"  value="<% cwStr(apstrTblData(41,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 会計前一括取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
               <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"会計前<br>一括取消","会計前一括取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtBeforeKaikeiken" maxlength=7 class="txtNum7" value="<%=apstrTbl2Data(8,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblBeforeKaikeiken" class="numberArea number7"><% cwStr(apstrTbl2Data(8,0))%></div>
				<input type="hidden" id="txtBeforeKaikeiken" name="txtBeforeKaikeiken"  value="<% cwStr(apstrTbl2Data(8,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtBeforeKaikei" maxlength=11 class="txtNum11" value="<%=apstrTbl2Data(9,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblBeforeKaikei" class="numberArea number11"><% cwStr(apstrTbl2Data(9,0))%></div>
				<input type="hidden" id="txtBeforeKaikei" name="txtBeforeKaikei"  value="<% cwStr(apstrTbl2Data(9,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 会計後一括取消 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">
            <div style="padding-left:17px">
                <%= cfIIF(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE),"会計後<br>一括取消","会計後一括取消")%>
            </div>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtModoken" maxlength=7 class="txtNum7" value="<%=apstrTblData(38,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblModoken" class="numberArea number7"><% cwStr(apstrTblData(38,0))%></div>
				<input type="hidden" id="txtModoken" name="txtModoken"  value="<% cwStr(apstrTblData(38,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtModo" maxlength=11 class="txtNum11" value="<%=apstrTblData(39,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblModo" class="numberArea number11"><% cwStr(apstrTblData(39,0))%></div>
				<input type="hidden" id="txtModo" name="txtModo"  value="<% cwStr(apstrTblData(39,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 準備金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">準備金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtJyunbi" maxlength=11 class="txtNum11" value="<%=apstrTblData(42,0)%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblJyunbi" class="numberArea number11"><% cwStr(apstrTblData(42,0))%></div>
				<input type="hidden" id="txtJyunbi" name="txtJyunbi"  value="<% cwStr(apstrTblData(42,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 現金売上 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">現金売上</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtGenuri"><%=cfFormatCommaNumber(apstrTblData(25,0),0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 入金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">入金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNyuken" maxlength=7 class="txtNum7" value="<%=apstrTblData(43,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblNyuken" class="numberArea number7"><% cwStr(apstrTblData(43,0))%></div>
				<input type="hidden" id="txtNyuken" name="txtNyuken"  value="<% cwStr(apstrTblData(43,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtNyu" maxlength=11 class="txtNum11" value="<%=apstrTblData(44,0)%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblNyu" class="numberArea number11"><% cwStr(apstrTblData(44,0))%></div>
				<input type="hidden" id="txtNyu" name="txtNyu"  value="<% cwStr(apstrTblData(44,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 出金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">出金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtSyuken" maxlength=7 class="txtNum7" value="<%=apstrTblData(45,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblSyuken" class="numberArea number7"><% cwStr(apstrTblData(45,0))%></div>
				<input type="hidden" id="txtSyuken" name="txtSyuken"  value="<% cwStr(apstrTblData(45,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtSyu" maxlength=11 class="txtNum11" value="<%=apstrTblData(46,0)%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblSyu" class="numberArea number11"><% cwStr(apstrTblData(46,0))%></div>
				<input type="hidden" id="txtSyu" name="txtSyu"  value="<% cwStr(apstrTblData(46,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 返金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">返金</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHenken" maxlength=7 class="txtNum7" value="<%=apstrTblData(47,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;件&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">件</div>
				<div id="lblHenken" class="numberArea number7"><% cwStr(apstrTblData(47,0))%></div>
				<input type="hidden" id="txtHenken" name="txtHenken"  value="<% cwStr(apstrTblData(47,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHen" maxlength=11 class="txtNum11" value="<%=apstrTblData(48,0)%>"
			 onchange="afSetRiron();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHen" class="numberArea number11"><% cwStr(apstrTblData(48,0))%></div>
				<input type="hidden" id="txtHen" name="txtHen"  value="<% cwStr(apstrTblData(48,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 理論残高 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">理論残高</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtRiron"><%=apstrGoukeiData(2,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* レジ残高 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">レジ残高</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtRejiZan" maxlength=11 class="txtNum11" value="<%=apstrTblData(49,0)%>"
			 onchange="afSetNyukin();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblRejiZan" class="numberArea number11"><% cwStr(apstrTblData(49,0))%></div>
				<input type="hidden" id="txtRejiZan" name="txtRejiZan"  value="<% cwStr(apstrTblData(49,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 過不足 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">過不足</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text id="txtKabu" name="txtKabu" maxlength=11 class="txtNum11" value="<%=apstrTblData(52,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKabu" class="numberArea number11"><% cwStr(apstrTblData(52,0))%></div>
				<input type="hidden" id="txtKabu" name="txtKabu"  value="<% cwStr(apstrTblData(52,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
<%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'PC・ﾀﾌﾞﾚｯﾄ時は区切る%>
	</table>
	</td>
	
	<td valign="top">
	<table width="100%" class="tbl_radius tbl_border">

<%End If%>
	<%'* レジ残金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">レジ残金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtZan"><%=apstrTblData(49,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 仕入準備金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">仕入準備金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtShiireJ" maxlength=11 class="txtNum11" value="<%=apstrTblData(53,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblShiireJ" class="numberArea number11"><% cwStr(apstrTblData(53,0))%></div>
				<input type="hidden" id="txtShiireJ" name="txtShiireJ"  value="<% cwStr(apstrTblData(53,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 仕入金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">仕入金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtShiire" maxlength=11 class="txtNum11" value="<%=apstrTblData(54,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblShiire" class="numberArea number11"><% cwStr(apstrTblData(54,0))%></div>
				<input type="hidden" id="txtShiire" name="txtShiire"  value="<% cwStr(apstrTblData(54,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 繰越準備金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">繰越準備金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtKuri" maxlength=11 class="txtNum11" value="<%=apstrTblData(55,0)%>"
			 onchange="afSetNyukin();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblKuri" class="numberArea number11"><% cwStr(apstrTblData(55,0))%></div>
				<input type="hidden" id="txtKuri" name="txtKuri"  value="<% cwStr(apstrTblData(55,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 釣銭回収額 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">釣銭回収額</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTuri" maxlength=11 class="txtNum11" value="<%=apstrTblData(51,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblTuri" class="numberArea number11"><% cwStr(apstrTblData(51,0))%></div>
				<input type="hidden" id="txtTuri" name="txtTuri"  value="<% cwStr(apstrTblData(51,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 銀行入金額 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">銀行入金額</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtGinnyu" maxlength=11 class="txtNum11" value="<%=apstrTblData(50,0)%>"
			 onchange="afSetNyukin();"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblGinnyu" class="numberArea number11"><% cwStr(apstrTblData(50,0))%></div>
				<input type="hidden" id="txtGinnyu" name="txtGinnyu"  value="<% cwStr(apstrTblData(50,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 入金後過不足 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">入金後過不足</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtNyukabu"><%=apstrTblData(56,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	</table>

<%If Cstr(apintInputControl) = "0" Then%>
	<br>
	<table>
	<tr><td>
	<%'* 反映ﾎﾞﾀﾝ *%>
	<img src="<%= P_CON_SET_FOR_GINKOU%>" id="imgGinkou" name="imgGinkou" alt="金種合計金額を銀行入金額に反映します"
	 border="0" class="img_button img_left" onclick="afSetHanneiKinsyu(0);">
	<img src="<%= P_CON_SET_FOR_REJIZAN%>" id="imgRejizan" name="imgRejizan" alt="金種合計金額をレジ残高に反映します"
	 border="0" class="img_button img_right" onclick="afSetHanneiKinsyu(1);">
	</td></tr>
	</table>
<%End If%>
	<br>

	<table width="100%" class="tbl_radius tbl_border<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %> tbl_smartphone<% End If %>">
	<%'* 銀行入金内訳 *%>
	<tr height="24px">
        <%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
            'PC・ﾀﾌﾞﾚｯﾄ時%>
            <td nowrap class="cell_header cell_left" width="110px">銀行入金内訳</td>
		    <td nowrap class="cell_header cell_center" width="130px">数量</td>
		    <td nowrap class="cell_header cell_center" width="130px">金額</td>
        <%
        Else 'SmartPhone%>
            <td nowrap class="cell_header cell_left">銀行入金内訳</td>
		    <td nowrap class="cell_header cell_center" width="30%">数量</td>
		    <td nowrap class="cell_header cell_center" width="39%">金額</td>
        <%End If%>
	</tr>
	<%'* 金種10000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種10000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt10000" maxlength=4 class="txtNum5" value="<%=apstrTblData(57,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt10000,txt10000KG,10000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl10000" class="numberArea number5"><% cwStr(apstrTblData(57,0))%></div>
				<input type="hidden" id="txt10000" name="txt10000"  value="<% cwStr(apstrTblData(57,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt10000KG"><%=cfFormatCommaNumber(Clng(apstrTblData(57,0))*10000,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種5000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種5000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt5000" maxlength=4 class="txtNum5" value="<%=apstrTblData(58,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt5000,txt5000KG,5000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl5000" class="numberArea number5"><% cwStr(apstrTblData(58,0))%></div>
				<input type="hidden" id="txt5000" name="txt5000"  value="<% cwStr(apstrTblData(58,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt5000KG"><%=cfFormatCommaNumber(Clng(apstrTblData(58,0))*5000,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種2000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種2000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt2000" maxlength=4 class="txtNum5" value="<%=apstrTblData(59,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt2000,txt2000KG,2000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl2000" class="numberArea number5"><% cwStr(apstrTblData(59,0))%></div>
				<input type="hidden" id="txt2000" name="txt2000"  value="<% cwStr(apstrTblData(59,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt2000KG"><%=cfFormatCommaNumber(Clng(apstrTblData(59,0))*2000,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種1000 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種1000</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt1000" maxlength=4 class="txtNum5" value="<%=apstrTblData(60,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt1000,txt1000KG,1000);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl1000" class="numberArea number5"><% cwStr(apstrTblData(60,0))%></div>
				<input type="hidden" id="txt1000" name="txt1000"  value="<% cwStr(apstrTblData(60,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt1000KG"><%=cfFormatCommaNumber(Clng(apstrTblData(60,0))*1000,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種500 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種500</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt500" maxlength=4 class="txtNum5" value="<%=apstrTblData(61,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt500,txt500KG,500);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl500" class="numberArea number5"><% cwStr(apstrTblData(61,0))%></div>
				<input type="hidden" id="txt500" name="txt500"  value="<% cwStr(apstrTblData(61,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt500KG"><%=cfFormatCommaNumber(Clng(apstrTblData(61,0))*500,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種100 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種100</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt100" maxlength=4 class="txtNum5" value="<%=apstrTblData(62,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt100,txt100KG,100);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl100" class="numberArea number5"><% cwStr(apstrTblData(62,0))%></div>
				<input type="hidden" id="txt100" name="txt100"  value="<% cwStr(apstrTblData(62,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt100KG"><%=cfFormatCommaNumber(Clng(apstrTblData(62,0))*100,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種50 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種50</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt50" maxlength=4 class="txtNum5" value="<%=apstrTblData(63,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt50,txt50KG,50);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl50" class="numberArea number5"><% cwStr(apstrTblData(63,0))%></div>
				<input type="hidden" id="txt50" name="txt50"  value="<% cwStr(apstrTblData(63,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt50KG"><%=cfFormatCommaNumber(Clng(apstrTblData(63,0))*50,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種10 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種10</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt10" maxlength=4 class="txtNum5" value="<%=apstrTblData(64,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt10,txt10KG,10);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl10" class="numberArea number5"><% cwStr(apstrTblData(64,0))%></div>
				<input type="hidden" id="txt10" name="txt10"  value="<% cwStr(apstrTblData(64,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt10KG"><%=cfFormatCommaNumber(Clng(apstrTblData(64,0))*10,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種5 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種5</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt5" maxlength=4 class="txtNum5" value="<%=apstrTblData(65,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt5,txt5KG,5);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl5" class="numberArea number5"><% cwStr(apstrTblData(65,0))%></div>
				<input type="hidden" id="txt5" name="txt5"  value="<% cwStr(apstrTblData(65,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt5KG"><%=cfFormatCommaNumber(Clng(apstrTblData(65,0))*5,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<%'* 金種1 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">金種1</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txt1" maxlength=5 class="txtNum6" value="<%=apstrTblData(66,0)%>"
			 onchange="afSetKinsyu(document.frmMeisai.txt1,txt1KG,1);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;枚&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">枚</div>
				<div id="lbl1" class="numberArea number6"><% cwStr(apstrTblData(66,0))%></div>
				<input type="hidden" id="txt1" name="txt1"  value="<% cwStr(apstrTblData(66,0))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txt1KG"><%=cfFormatCommaNumber(Clng(apstrTblData(66,0)),0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	<tr height="24px">
		<td colspan="2" nowrap class="cell_header cell_left">合計</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtKG"><%=apstrGoukeiData(3,0)%></label>&nbsp;円&nbsp;
		</td>
	</tr>
	</table>

	<br>

<%
If apintTicketMstFlg = 0 Then%>
	<table width="100%" class="tbl_radius tbl_border<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %> tbl_smartphone<% End If %>">

	<%'* ﾁｹｯﾄ名称 *%>
	<tr height="24px">

    <%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'PC・ﾀﾌﾞﾚｯﾄ時%>
        <td nowrap class="cell_header cell_left" width="120px">チケット名称</td>
		<td nowrap class="cell_header cell_center" width="120px">回数</td>
		<td nowrap class="cell_header cell_center" width="120px">金額</td>
    <%
    Else 'SmartPhone%>
        <td nowrap class="cell_header cell_left" >あいうえおかきくけこ</td>
		<td nowrap class="cell_header cell_center" width="25%">回数</td>
		<td nowrap class="cell_header cell_center" width="35%">金額</td>
    <%End If%>
	</tr>
<%
	For xIdx = 0 To Ubound(apstrTicketData,2)%>
	<tr height="24px">
		<td class="cell_header cell_left"><%=apstrTicketData(1,xIdx)%></td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTM<%=xIdx%>" maxlength=7 class="txtNum7" value="<%=apstrTicketData(3,xIdx)%>"
			 onchange="afCanmaFormat(document.frmMeisai.txtTM<%=xIdx%>);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>">&nbsp;回&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">回</div>
				<div id="lblTM<% cwStr(xIdx) %>" class="numberArea number7"><% cwStr(apstrTicketData(3,xIdx))%></div>
				<input type="hidden" id="txtTM<% cwStr(xIdx) %>" name="txtTM<% cwStr(xIdx) %>"  value="<% cwStr(apstrTicketData(3,xIdx))%>" />
			</div>
			<% End If %>
		</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTK<%=xIdx%>" maxlength=11 class="txtNum11" value="<%=apstrTicketData(4,xIdx)%>"
			 onchange="if(afCanmaFormat(document.frmMeisai.txtTK<%=xIdx%>)){afTicketSum()};"
	<%'If xIdx <> Ubound(apstrTicketData,2) Then%>
			onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= (afIncrement(xTabIndex)) %>"
	<%'End If%>
			 >
			&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblTK<% cwStr(xIdx) %>" class="numberArea number11"><% cwStr(apstrTicketData(4,xIdx))%></div>
				<input type="hidden" id="txtTK<% cwStr(xIdx) %>" name="txtTK<% cwStr(xIdx) %>"  value="<% cwStr(apstrTicketData(4,xIdx))%>" />
			</div>
			<% End If %>
			<input type="hidden" name="hidTicNM<%=xIdx%>" id="hidTicNM<%=xIdx%>" value="<%= apstrTicketData(1,xIdx)%>">
			<input type="hidden" name="hidTicCD<%=xIdx%>" id="hidTicCD<%=xIdx%>" value="<%= apstrTicketData(0,xIdx)%>">
		</td>
	</tr>
<%
		apintTicketCnt = xIdx    'チケット数を変数に格納
	Next%>
	<tr height="24px">
		<td colspan="2" nowrap class="cell_header cell_left">合計</td>
		<td nowrap class="cell_field cell_right">
			<label style="margin-right:1px" id="txtTG">0</label>&nbsp;円&nbsp;
		</td>
	</tr>
	</table>

<%
Else
	apintTicketCnt = -1  	'チケット数を変数に格納%>
<%
End If%>

	<br>

	<table width="100%" class="tbl_radius tbl_border<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %> tbl_smartphone<% End If %>">
	<%'* 販促対象売上 *%>
	<tr height="24px">

    <%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'PC・ﾀﾌﾞﾚｯﾄ時%>
        <td nowrap class="cell_header cell_left" width="110px">販促対象売上</td>
		<td nowrap class="cell_field" width="130px">&nbsp;</td>
		<td nowrap class="cell_field cell_right" width="130px">
    <%
    Else 'SmartPhone%>
        <td nowrap class="cell_header cell_left">販促対象売上</td>
		<td nowrap class="cell_field" width="30%">&nbsp;</td>
		<td nowrap class="cell_field cell_right" width="39%">
    <%End If%>
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtHansokuTaishoUriage" maxlength="11" class="txtNum11" value="<%=apstrTbl2Data(3,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xTabIndex) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblHansokuTaishoUriage" class="numberArea number11"><% cwStr(apstrTbl2Data(3,0))%></div>
				<input type="hidden" id="txtHansokuTaishoUriage" name="txtHansokuTaishoUriage"  value="<% cwStr(apstrTbl2Data(3,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 立替金 *%>
	<tr height="24px">
		<td nowrap class="cell_header cell_left">立替金</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtTatekaeKin" maxlength="11" class="txtNum11" value="<%=apstrTbl2Data(4,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xTabIndex) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblTatekaeKin" class="numberArea number11"><% cwStr(apstrTbl2Data(4,0))%></div>
				<input type="hidden" id="txtTatekaeKin" name="txtTatekaeKin"  value="<% cwStr(apstrTbl2Data(4,0))%>" />
			</div>
			<% End If %>
		</td>
	</tr>
	<%'* 領収証発行金額 *%>
		<td class="cell_header cell_left">領収証発行金額</td>
		<td nowrap class="cell_field">&nbsp;</td>
		<td nowrap class="cell_field cell_right">
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<input type=text name="txtRyoshushoHakkouKingaku" maxlength="11" class="txtNum11" value="<%=apstrTbl2Data(5,0)%>"
			 onchange="afCanmaFormat(this);"
			 onKeyDown="if(event.keyCode==13){afEnterToTab(this)};" tabindex="<%= afIncrement(xTabIndex) %>">&nbsp;円&nbsp;
			<% Else %>
			<div class="clearfix">
				<div class="textTani">円</div>
				<div id="lblRyoshushoHakkouKingaku" class="numberArea number11"><% cwStr(apstrTbl2Data(5,0))%></div>
				<input type="hidden" id="txtRyoshushoHakkouKingaku" name="txtRyoshushoHakkouKingaku"  value="<% cwStr(apstrTbl2Data(5,0))%>" />
			</div>
			<% End If %>
		</td>
	</table>

		<input type="hidden" name="hidTicCnt"	value="<%= apintTicketCnt %>">
		<input type="hidden" name="hidJyun"		value="<%= apstrTblData(16,0) %>">	<%'純売上%>
		<input type="hidden" name="hidKabu"		value="<%= apstrTblData(52,0) %>">	<%'過不足%>
		<input type="hidden" name="hidNyugo"	value="0">							<%'入金後過不足%>
		<input type="hidden" name="hidSelTenpoCd" value="<%= aplngSelTenpo %>">		<%'店舗CD%>
		<input type="hidden" name="selTenpo"      value="<%= aplngSelIndx%>">		<%'店舗Index%>
		<input type="hidden" name="hidShoriMode">	<!-- 処理ﾓｰﾄﾞ -->
		<input type="hidden" name="hidDataExistFlg"  value="<%= apintDataExistFlg %>">	<%'データ存在ﾌﾗｸﾞ%>
		<input type="hidden" name="hidKeisanFlg"  value="1">	                        <%'計算ﾌﾗｸﾞ%>
		<input type="hidden" name="hidKabuCheck"  value="<%= apstrTblData(52,0) %>">	<%'過不足(手入力判定用)%>
		
		<%'検索ひきつぎ%>
		<input type="hidden" name="Taisyo_Year"  value="<%= Left(apstrSelUriage,4) %>">
		<input type="hidden" name="Taisyo_Month" value="<%= Mid(apstrSelUriage,6,2) %>">
		<input type="hidden" name="Taisyo_Day"   value="<%= Right(apstrSelUriage,2) %>">
		<!-- Reset用hidden項目 -->
		<input type="hidden" name="hidResetTenpoIdx" value="<%= aplngResetTenpoIdx %>">
		<input type="hidden" name="hidResetUriage"   value="<%= apstrResetUriage %>">
		<input type="hidden" name="hidResetYear"     value="<%= Left(apstrResetUriage,4) %>">
		<input type="hidden" name="hidResetMonth"    value="<%= Mid(apstrResetUriage,6,2) %>">
		<input type="hidden" name="hidResetDay"      value="<%= Right(apstrResetUriage,2) %>">
        <!-- 軽減税率対応用hidden項目 -->
        <input type="hidden" name="hidUriageDate" value="<%= apstrSelUriage  %>">
        <input type="hidden" name="hidReducedTaxRateStartDate" value="<%= apstrReducedTaxRateStartDate %>">
		<%'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()%>

		<%'☆☆ 画面遷移用hidden項目 ☆☆
		Call csMoveDisp_hiddenHtml(apstrDispCount , apstrCookieCount , apstrKensakuOn , P_CON_URL , apstrSeniMotoURL , apstrNextSearchExecuteFlg)%>
	</td>
</tr>
</table>
</form>

<script language="javascript">
<!--

	//更新ﾎﾞﾀﾝを使用可能に
	$("#imgUpdate").toggle(true);
	
	//検索部を非表示に
	asChangeKensakuDisplay("off");

	<%If Cstr(apintInputControl) = 1 Then%>
		//数値入力用オブジェクト呼び出し用idを削除
		$("#divMeisai").find('input[type="text"]').each(function(){
			$(this).attr("readonly","readonly");
			$(this).css("border","none");
			$(this).css("background-color","transparent");
		});
		$("#divMeisai").find('.numberArea').each(function(){
			$(this).removeAttr('id');
			$(this).css("border","none");
			$(this).css("box-shadow","none");
			$(this).css("background-color","transparent");
		});
		//更新ﾎﾞﾀﾝを使用不可に
		$("#imgUpdate").toggle(false);
	<%End If%>

	afSetUriage(<%=apintHasuu%>);	//純売上・値引後売上の値ｾｯﾄ
	afSetGoukei();					//合計の値ｾｯﾄ
	afSetRiron();					//理論残高の値ｾｯﾄ
	afSetKinsyuGoukei();			//金種合計の値ｾｯﾄ
	afSetNyukin();					//レジ残金・銀行入金額・入金後過不足・過不足の値ｾｯﾄ
	afTicketSum();					//ﾁｹｯﾄ金額合計の値ｾｯﾄ

//-->
</script>

<%
End Sub
%>

<%
Function afKanaFormat(vValue)
'************************************************************************
'*  関数名　　　: Function afKanaFormat()
'*  機能概要　　: カンマ編集(9桁まで)
'*  引数　　　　: vValue（編集対象変数)
'*  戻り値　　　: 変換後文字列
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
'*  　　　　　　: Rev 15.10.30 当関数の使用なし by 土井
'************************************************************************
Dim xResult
Dim xLength

	Select Case Len(vValue)
		Case 1,2,3
			xResult = vValue
		Case 6,5,4
			xLength = Len(vValue) - 3
			xResult = Left(vValue,xLength) & "," & Right(vValue,3)				
		Case 7,8,9
			xLength = Len(vValue) - 6
			xResult = Left(vValue,xLength) & "," & Mid(vValue,xLength + 1,3) & "," & Right(vValue,3)
	End Select 
	afKanaFormat = xResult

End Function
%>
