<!-- update.asp -->
<%
'************************************************************************
'*  ファイル名　　: update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 更新処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.4 新規作成 by 西野
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*                : Rev 15.8.18  勤怠入力強制更新仕様変更対応で交通費調整強制のロジックを追加 by 吉村
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim apintUpControl  '入力制御
Dim aplngUpSyainCd	'社員CD
Dim apstrUpDate		'日付
Dim apintKakunin    '確認ﾁｪｯｸ
Dim apintKinmKbn	'勤務区分
Dim apstrSyukkin	'出勤時間
Dim apstrTaisya		'退社時間
Dim apstrRest1S		'休憩1開始時間
Dim apstrRest1E		'休憩1終了時間
Dim apstrRest2S		'休憩2開始時間
Dim apstrRest2E		'休憩2終了時間
Dim apstrRest3S		'休憩3開始時間
Dim apstrRest3E		'休憩3終了時間
Dim apintCnt1		'ｶｳﾝﾄ1
Dim apintCnt2		'ｶｳﾝﾄ2
Dim apintCnt3		'ｶｳﾝﾄ3 
Dim apJitenOverDataTbl()     '自店交通費上限値ｵｰﾊﾞｰﾃﾞｰﾀ
Dim apJitenOverDataCnt       '自店交通費上限値ｵｰﾊﾞｰﾃﾞｰﾀ数
%>

<%
Function afUpdMain()
'************************************************************************
'*  関数名      : Function afUpdMain()
'*  機能概要    : 店舗CDを取得
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.1.5 新規作成 by 西野
'*              : Rev 12.9.3 B_自動打刻管理Fへの登録処理追加 by 西野
'*              : Rev 15. 6.8  応援交通費対応 by 田中
'*              : Rev 15.11.13 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】パラメータチェックを追加 by 吉村
'************************************************************************
Dim xDate    '年月日検索であれば、共通関数に日付を渡す
Dim xShainCd '従業員検索であれば、共通関数に社員CDを渡す
Dim xUpdFlg  '更新対象ﾌﾗｸﾞ
Dim xResult  '人件費共通更新処理結果
Dim xIdx

	apSessionId    = Request("hidSessionId")                        'SESSIONID
	apCreateDate   = Request("hidCreateDate")                       '作成日時
	apintUpControl   = split(Request("hidControl"),",")				'入力制御
	aplngUpSyainCd = split(Request("hidSyainCd"),",")				'社員CD
	apstrUpDate    = split(Request("hidYMD"),",")				    '日付
	apintKakunin   = split(Request("hidKakunin"),",")			    '確認
	apintKinmKbn   = split(Request("hidselKinmuKbn"),",")			'勤務区分
	apstrSyukkin   = split(cfSetSpace(Request("txtSyukkin")),",")	'出勤時間
	apstrTaisya    = split(cfSetSpace(Request("txtTaikin")),",")	'退社時間
	apstrRest1S    = split(cfSetSpace(Request("txtRest1S")),",")	'休憩1開始時間
	apstrRest1E    = split(cfSetSpace(Request("txtRest1E")),",")	'休憩1終了時間
	apstrRest2S    = split(cfSetSpace(Request("txtRest2S")),",")	'休憩2開始時間
	apstrRest2E    = split(cfSetSpace(Request("txtRest2E")),",")	'休憩2終了時間
	apstrRest3S    = split(cfSetSpace(Request("txtRest3S")),",")	'休憩3開始時間
	apstrRest3E    = split(cfSetSpace(Request("txtRest3E")),",")	'休憩3終了時間
	apintCnt1      = split(cfSetSpace(Request("txtCnt1")),",")	    'ｶｳﾝﾄ1
	apintCnt2      = split(cfSetSpace(Request("txtCnt2")),",")	    'ｶｳﾝﾄ2
	apintCnt3      = split(cfSetSpace(Request("txtCnt3")),",")	    'ｶｳﾝﾄ3
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apintMsgCd = 99
		Exit Function
	End If
    
    '--------------------------------------------------
    ' パラメータチェック
    '--------------------------------------------------
    For xIdx = 0 To Ubound(apintUpControl,1)
        If CLng(apintUpControl(xIdx)) = 0 Then
            If Not afValidateUpdateData_Numeric(apintKakunin(xIdx), 1) Then Exit Function
            If Not afValidateUpdateData_Numeric(Left(Cstr(Trim(apintKinmKbn(xIdx))),1), 1) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrSyukkin(xIdx)) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrTaisya(xIdx)) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrRest1S(xIdx)) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrRest1E(xIdx)) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrRest2S(xIdx)) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrRest2E(xIdx)) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrRest3S(xIdx)) Then Exit Function
            If Not afValidateUpdateData_HHMM(apstrRest3E(xIdx)) Then Exit Function
            If Not afValidateUpdateData_Numeric(apintCnt1(xIdx), 2) Then Exit Function
            If Not afValidateUpdateData_Numeric(apintCnt2(xIdx), 2) Then Exit Function
            If Not afValidateUpdateData_Numeric(apintCnt3(xIdx), 2) Then Exit Function
        End If
    Next
	
	'更新処理
	If apintPhase = 2 Then
        Call csCollectOperationLog("更新処理")

        If Not afUpdateData() Then
	        Exit Function
        End If 
	'強制更新処理
	Else
        Call csCollectOperationLog("強制更新処理")
	    If Not afAllUpdateData() Then
	   		Exit Function
	    End If 
	End If
	
	'更新対象検索
	If Not afUpdateCnt(xUpdFlg) Then
		Exit Function
	End If
	
	'更新対象が1件もなければ、処理を抜ける
	If xUpdFlg = 0 Then
		apintMsgCd = 13
		Exit Function
	End If
	
	'B_自動打刻管理Fへの登録処理
	If Not afDakokuUpdateData() Then
		Exit Function
	End If 	
	
	xShainCd = ""
	xDate = ""
	If apintrdoKensaku = 0 Then
		xDate = apstrKensakuYMD
	Elseif apintrdoKensaku = 1 Then
		xShainCd = aplngSyainCd
	End If
	
	'人件費共通処理
	xResult = cfKintaiDataUpdate(G_CON_TB_PROC_FLAG_KINTAI,apSessionId,apCreateDate,apstrLogonUserId,aplngKigyoCd,xShainCd,xDate,"","","","","",False)
	Select Case xResult
	Case G_CON_TB_RETURN_VAL_SUCCESS
		'正常終了
		apintMsgCd = 11

        '自店交通費上限ﾁｪｯｸ実施
        Call afGetJitenOverData(apJitenOverDataTbl, apJitenOverDataCnt)

        '強制更新時、検索条件：従業員の場合のみ、B_勤怠再計算対象のデータを削除
        If (apintPhase = 3) AND (apintrdoKensaku = 1) Then
	        If Not afDelete_SaikeisanTbl() Then
                Call cfCloseDatabase
		        Exit Function
	        End If
	    End If


	Case G_CON_TB_RETURN_VAL_SHIME_ZUMI
		'勤怠締済
		apintMsgCd = 20
	Case G_CON_TB_RETURN_VAL_NODATA
		'勤怠ﾃﾞｰﾀ無し
		apintMsgCd = 21
	Case G_CON_TB_RETURN_VAL_OUEN_OVERLAP
		'応援ﾃﾞｰﾀ重複
		apintMsgCd = 22
	Case G_CON_TB_RETURN_VAL_KAKUNINZUMI
		'勤怠確認済み
		apintMsgCd = 23
	Case G_CON_TB_RETURN_VAL_DAKOKUERR
	    '打刻マージエラー
		apintMsgCd = 24
	Case G_CON_TB_RETURN_VAL_DB_ERROR
		apintMsgCd = 99
	Case Else
		'その他ｴﾗｰ
		apintMsgCd = 99
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
End Function

'************************************************************************
'*  関数名      : Function afValidateUpdateData_Numeric()
'*  機能概要    : パラメータチェック（数値チェック）
'*  引数        : ByVal vstrValue   : チェック対象文字列(IN)
'*              : ByVal vlngLength  : 桁数(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 空文字列は許容
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'************************************************************************
Function afValidateUpdateData_Numeric(ByVal vstrValue, ByVal vlngLength)
    afValidateUpdateData_Numeric = False
    If Trim(vstrValue) <> "" Then
        If Len(Trim(vstrValue)) > vlngLength Then
            'パラメータチェックエラー
            Call asErrorLogicForValidateData("afValidateUpdateData_Numeric(update.asp)", "Too Long : [" & vstrValue & "]", SESSION("PROCID"))
            Exit Function
        End If
        If Not IsNumeric(Trim(vstrValue)) Then
            'パラメータチェックエラー
            Call asErrorLogicForValidateData("afValidateUpdateData_Numeric(update.asp)", "Not Numeric : [" & vstrValue & "]", SESSION("PROCID"))
            Exit Function
        End If
    End If
    afValidateUpdateData_Numeric = True
End Function

'************************************************************************
'*  関数名      : Function afValidateUpdateData_HHMM()
'*  機能概要    : パラメータチェック（時刻HH:MMチェック）
'*  引数        : ByVal vstrValue   : チェック対象文字列(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 空文字列は許容
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'************************************************************************
Function afValidateUpdateData_HHMM(ByVal vstrValue)
    afValidateUpdateData_HHMM = False
    If Trim(vstrValue) <> "" Then
        If Len(Trim(vstrValue)) > 5 Then
            'パラメータチェックエラー
            Call asErrorLogicForValidateData("afValidateUpdateData_HHMM(update.asp)", "Too Long : [" & vstrValue & "]", SESSION("PROCID"))
            Exit Function
        End If
        If Not IsDate("2000/01/01 " & Trim(vstrValue)) Then
            'パラメータチェックエラー
            Call asErrorLogicForValidateData("afValidateUpdateData_HHMM(update.asp)", "Not Time : [" & vstrValue & "]", SESSION("PROCID"))
            Exit Function
        End If
    End If
    afValidateUpdateData_HHMM = True
End Function


'************************************************************************
'*  関数名      : asErrorLogicForValidateData()
'*  機能概要    : パラメータチェックエラー時の処理
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vMessage       : メッセージ(IN)
'*              : ByVal vLogName       : ログファイル名(IN)
'*  備考        :
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'************************************************************************
Function asErrorLogicForValidateData(ByVal vPlaceName, ByVal vMessage, ByVal vLogName)
    apintMsgCd = 88 'パラメータチェックエラー
    Call csOutputLogTxt(err.number, vPlaceName & ":" & vMessage, "Error", vLogName)
    'リクエスト情報
    Call csOutputLogTxt(err.number, vPlaceName & ":REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Request.Form          ＝ " & Request.Form, "Error", vLogName)
    'セッション情報
    Call csOutputLogTxt(err.number, vPlaceName & ":Session.SessionID     ＝ " & Session.SessionID, "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""ComType"")    ＝ " & Session("ComType"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""ComCD"")      ＝ " & Session("ComCD"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""BrcCD"")      ＝ " & Session("BrcCD"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""LogonID"")    ＝ " & Session("LogonID"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""WK_ComType"") ＝ " & Session("WK_ComType"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""Wk_ComCd"")   ＝ " & Session("Wk_ComCd"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""WK_BrcCD"")   ＝ " & Session("WK_BrcCD"), "Error", vLogName)
    'クライアント情報
    Call csOutputLogTxt(err.number, vPlaceName & ":REMOTE_ADDR           ＝ " & Request.ServerVariables("REMOTE_ADDR"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":HTTP_USER_AGENT       ＝ " & Request.ServerVariables("HTTP_USER_AGENT"), "Error", vLogName)
End Function


Function afDelete_SaikeisanTbl()
'************************************************************************
'*  関数名　　　  : Function afDelete_SaikeisanTbl()
'*  機能概要　　  : B_勤怠再計算対象のデータを削除
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.11.13 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList
    
    afDelete_SaikeisanTbl = False
    
    Set xParameterList = New ParameterList

	xSql = xSql & " DELETE  "
	xSql = xSql & " FROM B_勤怠再計算対象 "
	xSql = xSql & "  WHERE 企業CD = ? "
	xSql = xSql & "    AND 社員CD = ? "
	xSql = xSql & "    AND 対象月度 = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8)
    Call xParameterList.AddNumeric(aplngUpSyainCd(0), 8, 0)      '社員CD, Numeric(8)
    Call xParameterList.AddVarchar(Left(apstrUpDate(0),7), 7)              '対象月度,   Varchar(7)


    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDelete_SaikeisanTbl(update.asp.asp)", Session("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
	
	afDelete_SaikeisanTbl = True
	
End Function
Function afUpdateData()
'************************************************************************
'*  関数名　　　  : Function afUpdateData()
'*  機能概要　　  : 更新処理
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*                : Rev 15.8.18  勤怠入力強制更新仕様変更対応と同時に、交通費更新漏れバグに対応 by 吉村
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xResultCode

	afUpdateData = False
	
    Set xParameterList = New ParameterList
	For xIdx = 0 To Ubound(apintUpControl,1)
	    
	    '入力制御がかかっていないﾃﾞｰﾀを更新対象とする
		If CLng(apintUpControl(xIdx)) = 0 Then
		    
		    '***勤怠ﾃﾞｰﾀの更新(検索時と画面ﾃﾞｰﾀが異なるまたは応援登録がある場合対象となる)***
			xSql = ""
			xSql = xSql & " UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
			xSql = xSql & " SET "
			xSql = xSql & " 	   対象ﾌﾗｸﾞ =1, " 
			xSql = xSql & "        確認ﾌﾗｸﾞ = " & cfNullToZero(Trim(apintKakunin(xIdx))) & ", "
			xSql = xSql & "        勤務区分 = " & Left(Cstr(Trim(apintKinmKbn(xIdx))),1) & ", "			
			xSql = xSql & "        出勤時間 = '" & Trim(apstrSyukkin(xIdx)) & "', "
			xSql = xSql & "        退勤時間 = '" & Trim(apstrTaisya(xIdx)) & "', "
			xSql = xSql & "        休憩1開始時間 = '" & Trim(apstrRest1S(xIdx)) & "', "
			xSql = xSql & "        休憩1終了時間 = '" & Trim(apstrRest1E(xIdx)) & "', "
			xSql = xSql & "        休憩2開始時間 = '" & Trim(apstrRest2S(xIdx)) &"', "
			xSql = xSql & "        休憩2終了時間 = '" & Trim(apstrRest2E(xIdx)) & "', "
			xSql = xSql & "        休憩3開始時間 = '" & Trim(apstrRest3S(xIdx)) & "', "
			xSql = xSql & "        休憩3終了時間 = '" & Trim(apstrRest3E(xIdx)) & "', "
			xSql = xSql & "        ｶｳﾝﾄ1 = " & cfNullToZero(Trim(apintCnt1(xIdx))) & ", "
			xSql = xSql & "        ｶｳﾝﾄ2 = " & cfNullToZero(Trim(apintCnt2(xIdx))) & " , "
			xSql = xSql & "        ｶｳﾝﾄ3 = " & cfNullToZero(Trim(apintCnt3(xIdx))) & " , "
			xSql = xSql & "        出勤ﾌﾗｸﾞ = " & Left(Cstr(Trim(apintKinmKbn(xIdx))),1) & " , "
			xSql = xSql & "        交通費変更フラグ = 更新元.交通費変更フラグ " & " , "
		    xSql = xSql & "        自店交通費 = CASE WHEN " & Right(Cstr(Trim(apintKinmKbn(xIdx))),1) & " = 0 THEN " & "CASE WHEN 更新元.交通費変更フラグ = 0 THEN WB_勤怠ﾃﾞｰﾀ更新F.社員交通費 ELSE 自店交通費 END ELSE 自店交通費 END"
			xSql = xSql & " FROM ( "
			xSql = xSql & " SELECT  "
			xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID, "
			xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.作成日時, "
			xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.企業CD, "
			xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.社員CD, "
			xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.年月日, "
			xSql = xSql & "        CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費区分 = 0 THEN "
			xSql = xSql & "             0 "
			xSql = xSql & "        ELSE "
			xSql = xSql & "             CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費変更フラグ = 1 THEN "
			xSql = xSql & "             1 "
			xSql = xSql & "             ELSE "
			xSql = xSql & "                 CASE WHEN 勤怠ｻﾌﾞF.企業CD IS NULL THEN "
                                                'マスタ交通費との比較	
			xSql = xSql & "                     CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.自店交通費 = WB_勤怠ﾃﾞｰﾀ更新F.社員交通費 THEN "
			xSql = xSql & "                         0"
			xSql = xSql & "                     ELSE"
			xSql = xSql & "                         1"
			xSql = xSql & "                     END"
			xSql = xSql & "                 ELSE"
			xSql = xSql & "                     CASE WHEN 勤怠ｻﾌﾞF.交通費 = 0 AND WB_勤怠ﾃﾞｰﾀ更新F.交通費変更フラグ = 0 THEN"
                                                    'マスタ交通費との比較(月給＆日単位交通費の場合、月度の最初に公休以外で更新するとその月度内のB_勤怠ｻﾌﾞFの交通費が全て0で作成されるため）	    
            xSql = xSql & "                         CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.自店交通費 = WB_勤怠ﾃﾞｰﾀ更新F.社員交通費 THEN "
			xSql = xSql & "                             0"
			xSql = xSql & "                         ELSE"
			xSql = xSql & "                             1"
			xSql = xSql & "                         END"
			xSql = xSql & "                     ELSE"
                                                    'B_勤怠ｻﾌﾞF.交通費との比較	
			xSql = xSql & "                         CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.自店交通費 = 勤怠ｻﾌﾞF.交通費 THEN "
			xSql = xSql & "                             0"
			xSql = xSql & "                         ELSE"
			xSql = xSql & "                             1"
			xSql = xSql & "                         END"
			xSql = xSql & "                     END"
			xSql = xSql & "                 END"
			xSql = xSql & "             END"
			xSql = xSql & "         END 交通費変更フラグ "
			xSql = xSql & "   FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
			'==応援更新対象有り=====================================================
			xSql = xSql & "   LEFT JOIN ( "
			xSql = xSql & "        SELECT SESSIONID,作成日時,企業CD,社員CD,年月日 "
			xSql = xSql & "           FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
			xSql = xSql & "          WHERE SESSIONID = '" & apSessionId & "' "
			xSql = xSql & "            AND 作成日時 = '" & apCreateDate & "' "
			xSql = xSql & "            AND 応援ﾌﾗｸﾞ = 1 "
			xSql = xSql & "            AND 対象ﾌﾗｸﾞ =1 "
			xSql = xSql & "          GROUP BY SESSIONID,作成日時,企業CD,社員CD,年月日 "
			xSql = xSql & "         ) 応援更新対象  "
			xSql = xSql & "     ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 応援更新対象.SESSIONID "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = 応援更新対象.作成日時 "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = 応援更新対象.企業CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = 応援更新対象.社員CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = 応援更新対象.年月日 "
			'==応援登録前ﾃﾞｰﾀ有り=====================================================
			xSql = xSql & "   LEFT JOIN ( "
			xSql = xSql & "        SELECT 企業CD,社員CD,年月日 "
			xSql = xSql & "           FROM B_応援F WITH(NOLOCK)"
			xSql = xSql & "          GROUP BY 企業CD,社員CD,年月日 "
			xSql = xSql & "         ) 応援更新前 "
			xSql = xSql & "     ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = '" & apCreateDate & "' "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = 応援更新前.企業CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = 応援更新前.社員CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = 応援更新前.年月日 "
			'==応援登録後ﾃﾞｰﾀ無し=====================================================
			xSql = xSql & "   LEFT JOIN ( "
			xSql = xSql & "        SELECT SESSIONID,作成日時,企業CD,社員CD,年月日 "
			xSql = xSql & "           FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
			xSql = xSql & "          WHERE SESSIONID = '" & apSessionId & "' "
			xSql = xSql & "            AND 作成日時 = '" & apCreateDate & "' "
			xSql = xSql & "            AND 応援ﾌﾗｸﾞ = 1 "
			xSql = xSql & "          GROUP BY SESSIONID,作成日時,企業CD,社員CD,年月日 "
			xSql = xSql & "         ) 応援更新後  "
			xSql = xSql & "     ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 応援更新後.SESSIONID "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = 応援更新後.作成日時 "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = 応援更新後.企業CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = 応援更新後.社員CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = 応援更新後.年月日 "
			'==B_勤怠ｻﾌﾞF=====================================================
			xSql = xSql & "   LEFT JOIN ( "
			xSql = xSql & "        SELECT 企業CD,社員CD,年月日,交通費 "
			xSql = xSql & "           FROM B_勤怠ｻﾌﾞF WITH(NOLOCK)"
			xSql = xSql & "          GROUP BY 企業CD,社員CD,年月日,交通費 "
			xSql = xSql & "         ) 勤怠ｻﾌﾞF  "
			xSql = xSql & "     ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = '" & apCreateDate & "' "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = 勤怠ｻﾌﾞF.企業CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = 勤怠ｻﾌﾞF.社員CD "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = 勤怠ｻﾌﾞF.年月日 "
			'==WHERE句================================================================
			xSql = xSql & "  WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
			xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
			xSql = xSql & "    AND (WB_勤怠ﾃﾞｰﾀ更新F.確認ﾌﾗｸﾞ <> " & cfNullToZero(Trim(apintKakunin(xIdx)))
			xSql = xSql & "    OR   WB_勤怠ﾃﾞｰﾀ更新F.勤務区分 <> '" & Left(Cstr(Trim(apintKinmKbn(xIdx))),1) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.出勤時間,'') <> '" & Trim(apstrSyukkin(xIdx)) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.退勤時間,'') <> '" & Trim(apstrTaisya(xIdx)) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.休憩1開始時間,'') <> '" & Trim(apstrRest1S(xIdx)) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.休憩1終了時間,'') <> '" & Trim(apstrRest1E(xIdx)) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.休憩2開始時間,'') <> '" & Trim(apstrRest2S(xIdx)) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.休憩2終了時間,'') <> '" & Trim(apstrRest2E(xIdx)) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.休憩3開始時間,'') <> '" & Trim(apstrRest3S(xIdx)) & "' "
			xSql = xSql & "    OR   ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.休憩3終了時間,'') <> '" & Trim(apstrRest3E(xIdx)) & "' "
			xSql = xSql & "    OR   WB_勤怠ﾃﾞｰﾀ更新F.ｶｳﾝﾄ1 <> " & cfNullToZero(Trim(apintCnt1(xIdx)))
			xSql = xSql & "    OR   WB_勤怠ﾃﾞｰﾀ更新F.ｶｳﾝﾄ2 <> " & cfNullToZero(Trim(apintCnt2(xIdx)))
			xSql = xSql & "    OR   WB_勤怠ﾃﾞｰﾀ更新F.ｶｳﾝﾄ3 <> " & cfNullToZero(Trim(apintCnt3(xIdx)))
			xSql = xSql & "    OR   勤怠ｻﾌﾞF.交通費 <> WB_勤怠ﾃﾞｰﾀ更新F.自店交通費 "
			xSql = xSql & "    OR   応援更新対象.企業CD IS NOT NULL "
			xSql = xSql & "    OR   (応援更新前.企業CD IS NOT NULL AND 応援更新後.企業CD IS NULL)) "
			xSql = xSql & " )更新元 "
			xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID ='" & apSessionId & "' "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  ='" & apCreateDate & "' "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 更新元.SESSIONID "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = 更新元.作成日時 "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = 更新元.企業CD "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = 更新元.社員CD "
			xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = 更新元.年月日 "
			
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateData(update.asp.asp)", Session("PROCID"), apblnDebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
			        apintMsgCd = P_CON_ERROR_RETRY
                Else
			        apintMsgCd = P_CON_ERROR_NOT_RETRY
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select

			xParameterList.Clear
					
			'***応援ﾃﾞｰﾀの更新(勤怠更新がある場合対象となる)※応援入力画面で更新をかけた場合は既に対象となっている***
			If xCnt > 0 Then
				If Not afUpdateOuen(xIdx,2) Then
					Set xParameterList = Nothing
					Exit Function
				End If
			End If	
		End If
	
	Next
	
	Set xParameterList = Nothing

	afUpdateData = True
	
End Function

Function afAllUpdateData()
'************************************************************************
'*  関数名　　　  : Function afAllUpdateData()
'*  機能概要　　  : 強制更新処理
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*                : Rev 15.8.18  勤怠入力強制更新仕様変更対応で交通費調整強制のロジックを追加 by 吉村
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode

	afAllUpdateData = False
	
	For xIdx = 0 To Ubound(apintUpControl,1)
		    
	    '入力制御がかかっていないﾃﾞｰﾀを更新対象とする
		If CLng(apintUpControl(xIdx)) = 0 Then
			
			'***勤怠ﾃﾞｰﾀの更新***		    
		    '勤務区分が出勤の場合
		    If Right(Cstr(Trim(apintKinmKbn(xIdx))),1) = "0" Then 
		    

				xSql = ""
				xSql = xSql & " UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
				xSql = xSql & " SET "
				xSql = xSql & " 	   対象ﾌﾗｸﾞ =1, "
				xSql = xSql & "        確認ﾌﾗｸﾞ = " & cfNullToZero(Trim(apintKakunin(xIdx))) & ", "
				xSql = xSql & "        勤務区分 = " & Left(Cstr(Trim(apintKinmKbn(xIdx))),1) & ", "			
				xSql = xSql & "        出勤時間 = '" & Trim(apstrSyukkin(xIdx)) & "', "
				xSql = xSql & "        退勤時間 = '" & Trim(apstrTaisya(xIdx)) & "', "
				xSql = xSql & "        休憩1開始時間 = '" & Trim(apstrRest1S(xIdx)) & "', "
				xSql = xSql & "        休憩1終了時間 = '" & Trim(apstrRest1E(xIdx)) & "', "
				xSql = xSql & "        休憩2開始時間 = '" & Trim(apstrRest2S(xIdx)) &"', "
				xSql = xSql & "        休憩2終了時間 = '" & Trim(apstrRest2E(xIdx)) & "', "
				xSql = xSql & "        休憩3開始時間 = '" & Trim(apstrRest3S(xIdx)) & "', "
				xSql = xSql & "        休憩3終了時間 = '" & Trim(apstrRest3E(xIdx)) & "', "
				xSql = xSql & "        ｶｳﾝﾄ1 = " & cfNullToZero(Trim(apintCnt1(xIdx))) & ", "
				xSql = xSql & "        ｶｳﾝﾄ2 = " & cfNullToZero(Trim(apintCnt2(xIdx))) & " , "
				xSql = xSql & "        ｶｳﾝﾄ3 = " & cfNullToZero(Trim(apintCnt3(xIdx))) & " , "
			    xSql = xSql & "        交通費変更フラグ = 更新元.交通費変更フラグ " & " , "
			    xSql = xSql & "        自店交通費 = CASE WHEN 更新元.交通費変更フラグ = 0 THEN WB_勤怠ﾃﾞｰﾀ更新F.社員交通費 ELSE 自店交通費 END"

			    xSql = xSql & " FROM ( "
			    xSql = xSql & " SELECT  "
			    xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID, "
			    xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.作成日時, "
			    xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.企業CD, "
			    xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.社員CD, "
			    xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.年月日, "
			    xSql = xSql & "        CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費区分 = 0 THEN "
			    xSql = xSql & "             0 "
			    xSql = xSql & "        ELSE "
			    xSql = xSql & "             CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費変更フラグ = 1 THEN "
			    xSql = xSql & "                 1 "
			    xSql = xSql & "             ELSE "
			    xSql = xSql & "                 CASE WHEN 勤怠ｻﾌﾞF.企業CD IS NULL THEN "
                                                    'マスタ交通費との比較	
			    xSql = xSql & "                     CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.自店交通費 = WB_勤怠ﾃﾞｰﾀ更新F.社員交通費 THEN "
			    xSql = xSql & "                         0"
			    xSql = xSql & "                     ELSE"
			    xSql = xSql & "                         1"
			    xSql = xSql & "                     END"
			    xSql = xSql & "                 ELSE"
			    xSql = xSql & "                     CASE WHEN 勤怠ｻﾌﾞF.交通費 = 0 AND WB_勤怠ﾃﾞｰﾀ更新F.交通費変更フラグ = 0 THEN"
                                                        'マスタ交通費との比較(月給＆日単位交通費の場合、月度の最初に公休以外で更新するとその月度内のB_勤怠ｻﾌﾞFの交通費が全て0で作成されるため）	    
                xSql = xSql & "                         CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.自店交通費 = WB_勤怠ﾃﾞｰﾀ更新F.社員交通費 THEN "
			    xSql = xSql & "                             0"
			    xSql = xSql & "                         ELSE"
			    xSql = xSql & "                             1"
			    xSql = xSql & "                         END"
			    xSql = xSql & "                     ELSE"
                                                        'B_勤怠ｻﾌﾞF.交通費との比較	
			    xSql = xSql & "                         CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.自店交通費 = 勤怠ｻﾌﾞF.交通費 THEN "
			    xSql = xSql & "                             0"
			    xSql = xSql & "                         ELSE"
			    xSql = xSql & "                             1"
			    xSql = xSql & "                         END"
			    xSql = xSql & "                     END"
			    xSql = xSql & "                 END"
			    xSql = xSql & "             END"
			    xSql = xSql & "         END 交通費変更フラグ "
			    xSql = xSql & "   FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"

			    '==B_勤怠ｻﾌﾞF=====================================================
			    xSql = xSql & "   LEFT JOIN ( "
			    xSql = xSql & "        SELECT 企業CD,社員CD,年月日,交通費 "
			    xSql = xSql & "           FROM B_勤怠ｻﾌﾞF WITH(NOLOCK)"
			    xSql = xSql & "          GROUP BY 企業CD,社員CD,年月日,交通費 "
			    xSql = xSql & "         ) 勤怠ｻﾌﾞF  "
			    xSql = xSql & "     ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = '" & apCreateDate & "' "
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = 勤怠ｻﾌﾞF.企業CD "
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = 勤怠ｻﾌﾞF.社員CD "
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = 勤怠ｻﾌﾞF.年月日 "
			    '==WHERE句================================================================
			    xSql = xSql & "  WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
			    xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
			    xSql = xSql & " )更新元 "

				xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID ='" & apSessionId & "' "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  ='" & apCreateDate & "' "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "

			    xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 更新元.SESSIONID "
			    xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = 更新元.作成日時 "
			    xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = 更新元.企業CD "
			    xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = 更新元.社員CD "
			    xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = 更新元.年月日 "
                xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afAllUpdateData(update.asp)", SESSION("PROCID"), apblnDebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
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
			
			    '勤務区分の種別が欠勤の場合、B_勤怠Fに同じデータがなければ更新対象
				xSql = ""
				xSql = xSql & " UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
				xSql = xSql & " SET "
				xSql = xSql & " 	   対象ﾌﾗｸﾞ =1, " 
				xSql = xSql & "        確認ﾌﾗｸﾞ = " & cfNullToZero(Trim(apintKakunin(xIdx))) & ", "
				xSql = xSql & "        勤務区分 = " & Left(Cstr(Trim(apintKinmKbn(xIdx))),1) & ", "			
				xSql = xSql & "        出勤時間 = '" & Trim(apstrSyukkin(xIdx)) & "', "
				xSql = xSql & "        退勤時間 = '" & Trim(apstrTaisya(xIdx)) & "', "
				xSql = xSql & "        休憩1開始時間 = '" & Trim(apstrRest1S(xIdx)) & "', "
				xSql = xSql & "        休憩1終了時間 = '" & Trim(apstrRest1E(xIdx)) & "', "
				xSql = xSql & "        休憩2開始時間 = '" & Trim(apstrRest2S(xIdx)) &"', "
				xSql = xSql & "        休憩2終了時間 = '" & Trim(apstrRest2E(xIdx)) & "', "
				xSql = xSql & "        休憩3開始時間 = '" & Trim(apstrRest3S(xIdx)) & "', "
				xSql = xSql & "        休憩3終了時間 = '" & Trim(apstrRest3E(xIdx)) & "', "
				xSql = xSql & "        ｶｳﾝﾄ1 = " & cfNullToZero(Trim(apintCnt1(xIdx))) & ", "
				xSql = xSql & "        ｶｳﾝﾄ2 = " & cfNullToZero(Trim(apintCnt2(xIdx))) & " , "
				xSql = xSql & "        ｶｳﾝﾄ3 = " & cfNullToZero(Trim(apintCnt3(xIdx))) & " , "
				xSql = xSql & "        交通費変更フラグ = 0 "
				xSql = xSql & " FROM ( "				
				xSql = xSql & " SELECT "
				xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID, "
				xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.作成日時, "
				xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.企業CD, "
				xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.社員CD, "
				xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
				xSql = xSql & "   FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
			    '==B_勤怠Fﾃﾞｰﾀ有り(画面と異なる勤務区分の場合、登録対象)===================
				xSql = xSql & "   LEFT JOIN ("
				xSql = xSql & "        SELECT 企業CD,社員CD,年月日,勤務区分 "
				xSql = xSql & "           FROM B_勤怠F WITH(NOLOCK)"
				xSql = xSql & " 		 WHERE 企業CD = " & aplngKigyoCd
				xSql = xSql & " 		   AND 社員CD = " & Trim(aplngUpSyainCd(xIdx))
				xSql = xSql & " 		   AND 年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
				xSql = xSql & "         )勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ "
				xSql = xSql & "     ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.企業CD "
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.社員CD "
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.年月日 "
				'==WHERE句================================================================
				xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
				xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
				'勤務区分=2の場合：ﾚｺｰﾄﾞが存在すれば勤務区分=2に更新
				If Left(Cstr(Trim(apintKinmKbn(xIdx))),1) = 2 Then
				xSql = xSql & "    AND 勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.企業CD IS NOT NULL "
				'xSql = xSql & "    AND 勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.勤務区分 <> " & Left(Cstr(Trim(apintKinmKbn(xIdx))),1)
				Else
				'勤務区分<>2の場合：全ﾚｺｰﾄﾞを更新対象
				'xSql = xSql & "    AND ((勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.企業CD IS NOT NULL AND 勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.勤務区分 <> " & Left(Cstr(Trim(apintKinmKbn(xIdx))),1) & ")"
				'xSql = xSql & "    OR    勤怠ﾃﾞｰﾀ存在ﾁｪｯｸ.企業CD IS NULL )"
				End IF
				xSql = xSql & "    )更新元 "
				xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID ='" & apSessionId & "' "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  ='" & apCreateDate & "' "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 更新元.SESSIONID "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = 更新元.作成日時 "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 更新元.企業CD "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 更新元.社員CD "
				xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 更新元.年月日 "

                xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afAllUpdateData(update.asp)", SESSION("PROCID"), apblnDebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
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
			
			'***応援ﾃﾞｰﾀの更新**
			If xCnt > 0 Then
				If Not afUpdateOuen(xIdx,3) Then
					Exit Function
				End If
			End If
		
		End If
	
	Next
	
	afAllUpdateData = True
	
End Function

Function afUpdateOuen(ByVal xIdx, ByVal xUpdatePhase)
'************************************************************************
'*  関数名　　　  : Function afUpdateOuen()
'*  機能概要　　  : 応援ﾃﾞｰﾀの更新
'*  引数　　　　  : xIdx：ｲﾝﾃﾞｯｸｽ , xUpdatePhase:更新モード(2:更新 3:強制更新)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.13 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

 	afUpdateOuen = False


	'***応援ﾃﾞｰﾀの更新**
	xSql = ""
	xSql = xSql & " UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
	xSql = xSql & " SET "
	xSql = xSql & " 	   対象ﾌﾗｸﾞ =1 " 

	xSql = xSql & " FROM ( "				
	xSql = xSql & " SELECT "
	xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID, "
	xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.作成日時, "
	xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.企業CD, "
	xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.社員CD, "
	xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "   FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	'==WHERE句================================================================
	xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
	xSql = xSql & "    )更新元 "
	xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID ='" & apSessionId & "' "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  ='" & apCreateDate & "' "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 1 "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 更新元.SESSIONID "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = 更新元.作成日時 "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 更新元.企業CD "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 更新元.社員CD "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 更新元.年月日 "
			
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateOuen(update.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select

	'***応援ﾃﾞｰﾀの更新(応援交通費変更フラグ・交通費支払元変更フラグ)**
	xSql = ""
	xSql = xSql & " UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
	xSql = xSql & " SET "
	xSql = xSql & "     応援交通費変更フラグ = CASE WHEN B_応援F.応援交通費変更フラグ = 1 THEN " 
	xSql = xSql & " 	                            1 " 
	xSql = xSql & " 	                       ELSE " 
	xSql = xSql & " 	                            CASE WHEN B_応援F.企業CD IS NULL THEN " 
                                                        'マスタ交通費との比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.応援交通費 = ISNULL(VM_従業員別応援先店舗.応援交通費,0) THEN " 
	xSql = xSql & " 	                                    0 " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    1 " 
	xSql = xSql & " 	                                END " 
	xSql = xSql & " 	                            ELSE " 
                                                        'B_応援Fとの比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.応援交通費 = B_応援F.応援交通費 THEN " 
	xSql = xSql & " 	                                    0 " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    1 " 
	xSql = xSql & " 	                                END "
	xSql = xSql & " 	                            END " 
	xSql = xSql & " 	                       END, " 

	xSql = xSql & "     交通費支払元変更フラグ = CASE WHEN B_応援F.交通費支払元変更フラグ = 1 THEN " 
	xSql = xSql & " 	                            1 " 
	xSql = xSql & " 	                         ELSE " 
	xSql = xSql & " 	                            CASE WHEN B_応援F.企業CD IS NULL THEN " 
                                                        'マスタ交通費との比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元 = VM_従業員別応援先店舗.交通費支払元 THEN " 
	xSql = xSql & " 	                                    0 " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    1 " 
	xSql = xSql & " 	                                END " 
	xSql = xSql & " 	                            ELSE " 
                                                        'B_応援Fとの比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元 = B_応援F.交通費支払元 THEN " 
	xSql = xSql & " 	                                    0 " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    1 " 
	xSql = xSql & " 	                                END "
	xSql = xSql & " 	                            END " 
	xSql = xSql & " 	                         END " 

	xSql = xSql & "     ,応援交通費 = CASE WHEN B_応援F.応援交通費変更フラグ = 1 THEN " 
	xSql = xSql & " 	                            WB_勤怠ﾃﾞｰﾀ更新F.応援交通費 " 
	xSql = xSql & " 	                       ELSE " 
	xSql = xSql & " 	                            CASE WHEN B_応援F.企業CD IS NULL THEN " 
                                                        'マスタ交通費との比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.応援交通費 = ISNULL(VM_従業員別応援先店舗.応援交通費,0) THEN " 
	xSql = xSql & " 	                                    ISNULL(VM_従業員別応援先店舗.応援交通費, 0) " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    WB_勤怠ﾃﾞｰﾀ更新F.応援交通費 " 
	xSql = xSql & " 	                                END " 
	xSql = xSql & " 	                            ELSE " 
                                                        'B_応援Fとの比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.応援交通費 = B_応援F.応援交通費 THEN " 
	xSql = xSql & " 	                                    ISNULL(VM_従業員別応援先店舗.応援交通費, 0) " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    WB_勤怠ﾃﾞｰﾀ更新F.応援交通費 " 
	xSql = xSql & " 	                                END "
	xSql = xSql & " 	                            END " 
	xSql = xSql & " 	                       END, "

	xSql = xSql & "     交通費支払元 = CASE WHEN B_応援F.交通費支払元変更フラグ = 1 THEN " 
	xSql = xSql & " 	                            WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元 " 
	xSql = xSql & " 	                         ELSE " 
	xSql = xSql & " 	                            CASE WHEN B_応援F.企業CD IS NULL THEN " 
                                                        'マスタ交通費との比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元 = VM_従業員別応援先店舗.交通費支払元 THEN " 
	xSql = xSql & " 	                                    ISNULL(VM_従業員別応援先店舗.交通費支払元,0) " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元 " 
	xSql = xSql & " 	                                END " 
	xSql = xSql & " 	                            ELSE " 
                                                        'B_応援Fとの比較
	xSql = xSql & " 	                                CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元 = B_応援F.交通費支払元 THEN " 
	xSql = xSql & " 	                                    ISNULL(VM_従業員別応援先店舗.交通費支払元,0) " 
	xSql = xSql & " 	                                ELSE " 
	xSql = xSql & " 	                                    WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元 " 
	xSql = xSql & " 	                                END "
	xSql = xSql & " 	                            END " 
	xSql = xSql & " 	                         END " 

	xSql = xSql & " FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"				

	'==B_応援F=====================================================
	xSql = xSql & " LEFT JOIN B_応援F WITH(NOLOCK)"				
	xSql = xSql & " ON  WB_勤怠ﾃﾞｰﾀ更新F.企業CD = B_応援F.企業CD "				
	xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = B_応援F.社員CD "				
	xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = B_応援F.年月日 "				
	xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.出勤時間 = B_応援F.応援開始時間 "				
	xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.退勤時間 = B_応援F.応援終了時間 "				

	'==VM_従業員別応援先店舗=====================================================
	xSql = xSql & " LEFT JOIN VM_従業員別応援先店舗 WITH(NOLOCK)"				
	xSql = xSql & " ON  WB_勤怠ﾃﾞｰﾀ更新F.企業CD = VM_従業員別応援先店舗.企業CD "				
	xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.応援先店舗CD = VM_従業員別応援先店舗.応援先店舗CD "				
	xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = VM_従業員別応援先店舗.社員CD "				

	'==WHERE句================================================================
	xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & Trim(aplngUpSyainCd(xIdx))
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & Trim(apstrUpDate(xIdx)) & "' "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 1 "
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.応援区分 = 1 "
			
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateOuen(update.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select

	
	afUpdateOuen = True

End Function


Function afUpdateCnt(Byref vUpdFlg)
'************************************************************************
'*  関数名　　　  : Function afUpdateCnt()
'*  機能概要　　  : 更新対象となるﾃﾞｰﾀのｶｳﾝﾄ
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.13 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xData()
Dim xCnt
Dim xIdx
Dim xResultCode
    
    afUpdateCnt = False
    
	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "     COUNT(企業CD) "
	xSql = xSql & " FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	'==WHERE句================================================================
	xSql = xSql & "  WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "    AND 対象ﾌﾗｸﾞ = 1 "

	'表示勤怠ﾃﾞｰﾀ取得

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afUpdateCnt(update.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'対象ﾌﾗｸﾞがたっているものが1件もなければ、人件費共通処理を行わない。
		If Clng(xData(0,0)) = 0 Then
			vUpdFlg = 0 
		Else
			vUpdFlg = 1 
		End If
    Case SQL_DATA_NONE
		apintMsgCd = P_CON_ERROR_RETRY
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
	
	afUpdateCnt = True
	
End Function
Function afDakokuUpdateData()
'************************************************************************
'*  関数名　　　  : Function afDakokuUpdateData()
'*  機能概要　　  : B_自動打刻管理Fへの登録及び更新
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.9.3 新規作成 by 西野
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

 	afDakokuUpdateData = False
 	
	'***B_自動打刻管理Fの登録**
	xSql = ""
	xSql = xSql & " INSERT INTO  B_自動打刻管理F "
	xSql = xSql & "      ( 企業CD,  "
	xSql = xSql & "        社員CD,  "
	xSql = xSql & "        年月日,  "
	xSql = xSql & "        状態,    "
	xSql = xSql & "        ﾕｰｻﾞID,  "
	xSql = xSql & "        更新日付 "
	xSql = xSql & "      ) "
	xSql = xSql & "  SELECT WBTBL.企業CD, "
	xSql = xSql & "         WBTBL.社員CD, "
	xSql = xSql & "         WBTBL.年月日, "
	xSql = xSql & "         8, "
	xSql = xSql & "         '" & apstrLogonUserId & "', "
	xSql = xSql & "         '" & apCreateDate & "'"
	xSql = xSql & "  FROM   M_社員 WITH(NOLOCK)"
	'===WB_勤怠ﾃﾞｰﾀ更新F==========================================================
	xSql = xSql & "  INNER JOIN ( "	
	xSql = xSql & "		   SELECT WB_勤怠ﾃﾞｰﾀ更新F.企業CD, "
	xSql = xSql & "			       WB_勤怠ﾃﾞｰﾀ更新F.社員CD, "
	xSql = xSql & "                WB_勤怠ﾃﾞｰﾀ更新F.年月日  "
	xSql = xSql & "         FROM   WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & "         WHERE  WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "         AND    WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "         AND    WB_勤怠ﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "         AND    WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "		   )WBTBL "
	xSql = xSql & "	 ON    M_社員.企業CD = WBTBL.企業CD "
	xSql = xSql & "	 AND   M_社員.社員CD = WBTBL.社員CD "
	'===B_自動打刻管理F===========================================================
	xSql = xSql & "  LEFT JOIN B_自動打刻管理F "
	xSql = xSql & "	 ON    WBTBL.企業CD = B_自動打刻管理F.企業CD "
	xSql = xSql & "	 AND   WBTBL.社員CD = B_自動打刻管理F.社員CD "
	xSql = xSql & "	 AND   WBTBL.年月日 = B_自動打刻管理F.年月日 "
	'===VM_店舗別勤怠設定=========================================================
	xSql = xSql & "  LEFT JOIN VM_店舗別勤怠設定 WITH(NOLOCK)"
	xSql = xSql & "	 ON    M_社員.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "	 AND   (CASE WHEN 新店舗開始日 <= WBTBL.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = VM_店舗別勤怠設定.店舗CD "
    '==WHERE句====================================================================
    xSql = xSql & "	 WHERE M_社員.出退勤管理区分 = 1 "
    xSql = xSql & "	 AND   VM_店舗別勤怠設定.退勤時間設定区分 > 0 "
    xSql = xSql & "	 AND   B_自動打刻管理F.企業CD IS NULL "
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afDakokuUpdateData(update.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select
	
	'***B_自動打刻管理Fの更新**
	xSql = ""
	xSql = xSql & " UPDATE B_自動打刻管理F "
	xSql = xSql & " SET "
	xSql = xSql & " 	   状態 = 8, " 
	xSql = xSql & " 	   ﾕｰｻﾞID = '" & apstrLogonUserId & "',"
	xSql = xSql & " 	   更新日付 = '" & apCreateDate & "'"
	xSql = xSql & " FROM ( "
    xSql = xSql & "  SELECT WBTBL.企業CD,WBTBL.社員CD,WBTBL.年月日 "
	xSql = xSql & "  FROM   M_社員 WITH(NOLOCK)"
	'===WB_勤怠ﾃﾞｰﾀ更新F==========================================================
	xSql = xSql & "  INNER JOIN ( "	
	xSql = xSql & "		   SELECT WB_勤怠ﾃﾞｰﾀ更新F.企業CD,"
	xSql = xSql & "			       WB_勤怠ﾃﾞｰﾀ更新F.社員CD, "
	xSql = xSql & "                WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "         FROM   WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & "         WHERE  WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "         AND    WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "         AND    WB_勤怠ﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "         AND    WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "		   )WBTBL "
	xSql = xSql & "	 ON    M_社員.企業CD = WBTBL.企業CD "
	xSql = xSql & "	 AND   M_社員.社員CD = WBTBL.社員CD "
	'===B_自動打刻管理F===========================================================
	xSql = xSql & "  INNER JOIN B_自動打刻管理F "
	xSql = xSql & "	 ON    WBTBL.企業CD = B_自動打刻管理F.企業CD "
	xSql = xSql & "	 AND   WBTBL.社員CD = B_自動打刻管理F.社員CD "
	xSql = xSql & "	 AND   WBTBL.年月日 = B_自動打刻管理F.年月日 "
	xSql = xSql & "	 AND   B_自動打刻管理F.状態 = 0 "
	'===VM_店舗別勤怠設定=========================================================
	xSql = xSql & "  LEFT JOIN VM_店舗別勤怠設定 WITH(NOLOCK)"
	xSql = xSql & "	 ON    M_社員.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "	 AND   (CASE WHEN 新店舗開始日 <= WBTBL.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = VM_店舗別勤怠設定.店舗CD "
    '==WHERE句====================================================================
    xSql = xSql & "	 WHERE M_社員.出退勤管理区分 = 1 "
    xSql = xSql & "	 AND   VM_店舗別勤怠設定.退勤時間設定区分 > 0 "
	xSql = xSql & "    )更新元 "
	xSql = xSql & " WHERE B_自動打刻管理F.企業CD = 更新元.企業CD "
	xSql = xSql & " AND   B_自動打刻管理F.社員CD = 更新元.社員CD "
	xSql = xSql & " AND   B_自動打刻管理F.年月日 = 更新元.年月日 "
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afDakokuUpdateData(update.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select
	
	afDakokuUpdateData = True

End Function

Function afGetJitenOverData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　　  : Function afGetJitenOverData
'*  機能概要　　  : 自店交通費上限値情報取得処理
'*	引数		  : ByRef rListTbl：ﾃﾞｰﾀ配列(OUT)
'*	引数		  : ByRef rListCnt：ﾃﾞｰﾀ数  (OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 by 田中
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode

	afGetJitenOverData = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "        WB_勤怠データ更新F.年月日 "
	xSql = xSql & "      , WB_勤怠データ更新F.氏名 "
	xSql = xSql & "      , WB_勤怠データ更新F.社員CD "
	xSql = xSql & "      , WB_勤怠データ更新F.自店交通費 "
	xSql = xSql & "      , B_勤怠ｻﾌﾞF.交通費 AS 更新値"
	xSql = xSql & " FROM WB_勤怠データ更新F WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN B_勤怠ｻﾌﾞF WITH(NOLOCK)"
	xSql = xSql & "   ON WB_勤怠データ更新F.企業CD = B_勤怠ｻﾌﾞF.企業CD "
	xSql = xSql & "  AND WB_勤怠データ更新F.社員CD = B_勤怠ｻﾌﾞF.社員CD "
	xSql = xSql & "  AND WB_勤怠データ更新F.年月日 = B_勤怠ｻﾌﾞF.年月日 "
	xSql = xSql & " WHERE WB_勤怠データ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "   AND WB_勤怠データ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "   AND WB_勤怠データ更新F.対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "   AND WB_勤怠データ更新F.交通費区分 = 2 "
	xSql = xSql & "   AND WB_勤怠データ更新F.応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "   AND WB_勤怠データ更新F.応援区分 = 1 "
	xSql = xSql & "   AND WB_勤怠データ更新F.出勤ﾌﾗｸﾞ = 0 "
	xSql = xSql & "   AND WB_勤怠データ更新F.自店交通費 <> B_勤怠ｻﾌﾞF.交通費 "

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetJitenOverData(ouen.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '上限値を超えたレコードが存在する場合、更新完了メッセージに追記する
        asMakeMessageData_LimitOver()
    Case SQL_DATA_NONE
		Exit function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select

	afGetJitenOverData = True

End Function

Sub asMakeMessageData_LimitOver()
'************************************************************************
'*  関数名　　　  : Sub asMakeMessageData_LimitOver
'*  機能概要　　  : 自店交通費上限値ｵｰﾊﾞｰﾒｯｾｰｼﾞ処理
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 by 田中
'************************************************************************
    Dim xIdx

    Redim apstrMsgData(4, apJitenOverDataCnt -1)
	For xIdx = 0 To apJitenOverDataCnt - 1
        apstrMsgData(0, xIdx) = apJitenOverDataTbl(0, xIdx)
        apstrMsgData(1, xIdx) = apJitenOverDataTbl(1, xIdx)
        apstrMsgData(2, xIdx) = apJitenOverDataTbl(2, xIdx)
        apstrMsgData(3, xIdx) = apJitenOverDataTbl(3, xIdx)
        apstrMsgData(4, xIdx) = apJitenOverDataTbl(4, xIdx)
    Next

End Sub
%>