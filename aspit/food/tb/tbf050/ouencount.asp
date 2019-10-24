<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouencount.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : ouencount.asp
'*  機能概要    : 明細ﾍｯﾀﾞｰ再計算処理(応援入・応援出)
'*  備考        :
'*  更新履歴    : Rev 11.12.20 新規作成 by 西野
'*              : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェック追加対応 by 吉村
'************************************************************************
Dim apSessionId			'ﾜｰｸ作成SESSIONID
Dim apCreateDate        'ﾜｰｸ作成作成日時
Dim apKigyoCd           '企業CD   
Dim apTenpoCd           '店舗CD
Dim apBusyoCd           '部署CD
Dim apOuenDataTbl()     '応援ﾃﾞｰﾀ
Dim apOuenDataCnt       '応援ﾃﾞｰﾀ数
Dim apOuenIn            '応援入数
Dim apOuenOut           '応援出数
Dim aplngResultCode

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'ﾒｲﾝ処理
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.20 新規作成 by 西野
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェック追加対応 by 吉村
'************************************************************************
		
	'POSTされた値を取得
	apSessionId			= Trim(CStr(Request("SessionId")))
	apCreateDate	    = Trim(CStr(Request("CreateDate")))
	apKigyoCd			= Trim(CStr(Request("KigyoCd")))
	apTenpoCd			= Trim(CStr(Request("TenpoCd")))
	apBusyoCd			= Right(Trim(CStr(Request("BusyoCd"))),4)   'afInsertSyainData(meisai_sql.asp)に合わせて部署CDは右から4文字を取得するように修正
	aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'応援ﾃﾞｰﾀ取得
    If Not afGetOuenData Then
        Response.Clear()
        Response.ContentType = "text/html"
        Response.Charset = "Shift_JIS"
        Response.Write "<input type=""hidden"" id=""lngResultCode_ouencount"" value=""" & aplngResultCode & """ />"
		Exit Sub
    End If
	
	Call asReturnHtml()

End Sub

Function afGetOuenData()
'************************************************************************
'*  関数名      : Function afGetOuenData()
'*  機能概要    : 応援ﾃﾞｰﾀ取得処理
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 11.12.20 新規作成 by 西野
'*              : Rev 12.9.3   応援データが複数ある場合、社員単位に人数がｶｳﾝﾄされていないﾊﾞｸﾞ修正 by 西野
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェックを追加 by 吉村
'************************************************************************
Dim xSql
Dim xResultCode
	
	afGetOuenData = False
    
    '--------------------------------------------------
    ' パラメータチェック
    '--------------------------------------------------
    If apBusyoCd <> "0" Then
        '部署CDはnumeric(4, 0)
        If Not IsNumeric(apBusyoCd) Or Len(apBusyoCd) > 4 Then
            aplngResultCode = 88
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp): BusyoCd is wrong : [" & apBusyoCd & "]", "Error", SESSION("PROCID"))
            'リクエスト情報
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Request.Form          ＝ " & Request.Form, "Error", SESSION("PROCID"))
            'セッション情報
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session.SessionID     ＝ " & Session.SessionID, "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session(""ComType"")    ＝ " & Session("ComType"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session(""ComCD"")      ＝ " & Session("ComCD"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session(""BrcCD"")      ＝ " & Session("BrcCD"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session(""LogonID"")    ＝ " & Session("LogonID"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session(""WK_ComType"") ＝ " & Session("WK_ComType"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session(""Wk_ComCd"")   ＝ " & Session("Wk_ComCd"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):Session(""WK_BrcCD"")   ＝ " & Session("WK_BrcCD"), "Error", SESSION("PROCID"))
            'クライアント情報
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):REMOTE_ADDR           ＝ " & Request.ServerVariables("REMOTE_ADDR"), "Error", SESSION("PROCID"))
            Call csOutputLogTxt(err.number, "afGetOuenData(ouencount.asp):HTTP_USER_AGENT       ＝ " & Request.ServerVariables("HTTP_USER_AGENT"), "Error", SESSION("PROCID"))
            Exit Function
        End If
    End If
    
	'==応援入===============================================
	xSql = ""
	xSql = xSql & " SELECT ISNULL(SUM(応援入TBL.ｶｳﾝﾄ),0) "
	xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT CASE WHEN COUNT(店舗CD) > 0 THEN 1 ELSE 0 END AS ｶｳﾝﾄ "
	xSql = xSql & "   FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & "   WHERE SESSIONID = '" & apSessionId &"' "
	xSql = xSql & "     AND 作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "     AND 企業CD = " & apKigyoCd
	xSql = xSql & "     AND 応援先店舗CD = " & apTenpoCd
	If apBusyoCd <> "0" Then
	xSql = xSql & "     AND 応援先部署CD = " & CLng(apBusyoCd)
	End If
	xSql = xSql & "     AND 応援ﾌﾗｸﾞ = 1 "
	xSql = xSql & "   GROUP BY 企業CD,社員CD,年月日,応援先店舗CD "
	If apBusyoCd <> "0" Then
	xSql = xSql & "          ,応援先部署CD "
	End If
	xSql = xSql & " )応援入TBL "
	xSql = xSql & " UNION ALL "
	'==応援出===============================================
	xSql = xSql & " SELECT ISNULL(SUM(応援出TBL.ｶｳﾝﾄ),0) "
	xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT CASE WHEN COUNT(店舗CD) > 0 THEN 1 ELSE 0 END AS ｶｳﾝﾄ "
	xSql = xSql & "   FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & "   WHERE SESSIONID = '" & apSessionId &"' "
	xSql = xSql & "     AND 作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "     AND 企業CD = " & apKigyoCd
	xSql = xSql & "     AND (応援先店舗CD <> " & apTenpoCd
	If apBusyoCd <> "0" Then
	xSql = xSql & "     OR (応援先店舗CD =  " & apTenpoCd
	xSql = xSql & "     AND  応援先部署CD <> " & CLng(apBusyoCd) & " ) "
	End If
	xSql = xSql & "   ) "
	xSql = xSql & "     AND 応援ﾌﾗｸﾞ = 1 "
	xSql = xSql & "   GROUP BY 企業CD,社員CD,年月日 "

	xSql = xSql & " )応援出TBL "


    If cfConnectDatabase = False Then	
        aplngResultCode = G_CON_RESULT_CODE_NG
	    Exit Function
    End If	

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apOuenDataCnt, apOuenDataTbl, "afGetOuenData(ouencount.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
	    apOuenIn = apOuenDataTbl(0,0)
	    apOuenOut = apOuenDataTbl(0,1)
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call cfCloseDatabase	
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Call cfCloseDatabase
        Exit Function
    End Select
	
    Call cfCloseDatabase	

	afGetOuenData = True
	
End Function

Sub asReturnHtml()
'************************************************************************
'*  関数名      : Sub asReturnHtml()
'*  機能概要    : 応援数引渡処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.7 新規作成 by 西野
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェック追加対応 by 吉村
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="lngResultCode_ouencount"  value="<%=aplngResultCode%>" />
<form name="frmReturn">
    <input type="hidden" id="hidOuenIn"  value="<%=apOuenIn%>" />
	<input type="hidden" id="hidOuenOut" value="<%=apOuenOut%>" />
</form>
<%
End Sub
%>