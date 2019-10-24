<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
        xMessage = Replace(MSG_INF005, "{0}", "業態")
    Case 104
        xMessage = Replace(MSG_INF005, "{0}", "地区")
    Case 105
        xMessage = Replace(MSG_INF005, "{0}", "大分類")
    Case 106
        xMessage = Replace(MSG_INF005, "{0}", "中分類")
    Case 107
        xMessage = Replace(MSG_INF005, "{0}", "仕入先")
    Case 108
        xMessage = Replace(MSG_INF005, "{0}", "店舗仕入先選択")
    Case 201
        xMessage = P_CON_MSG_DENIED_TENPO
    Case Else
        xMessage = MSG_ERR001
    End Select
    Call csOutputLogDebug("afGetMessage(default_vbsfunction.asp)", xMessage, agblnDebugMode)

    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function
%>

<%
Function afGetSiyoShokuzaiKubun(byVal vlngKigyoCd)
'************************************************************************
'*  関数名      : afGetSiyoShokuzaiKubun
'*  機能概要    : 使用食材設定区分の取得
'*  引数        : vlngKigyoCd：対象企業CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
	
	afGetSiyoShokuzaiKubun = False
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "    [使用食材設定区分] "
	xSql = xSql & "  , [業態取扱終了設定使用区分] "
	xSql = xSql & "FROM [M_企業修正] WITH (NOLOCK)  "
	xSql = xSql & "WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)

    Set apSiyoShokuzaiKubun = cfSelectArrayData(xSql, xParameterList, "afGetSiyoShokuzaiKubun(default_vbsfunction.asp)")
    Select Case apSiyoShokuzaiKubun.Code
    Case SQL_SUCCESS
        aplngSiyoShokuzaiKubunValue  = cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0))
        aplngGyotaiEndSiyoKubunValue = cLng(apSiyoShokuzaiKubun.RecordTbl(1, 0))
    Case Else
        'SQL_NG
        If apSiyoShokuzaiKubun.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetSiyoShokuzaiKubun = True

End Function


Function afGetShokuzaiName(byVal vlngKigyoCd, byVal vstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : afGetShokuzaiName
'*  機能概要    : 仕入先の使用食材設定区分の取得
'*  引数        : vlngKigyoCd         ：対象企業CD
'*              : vstrKigyoShokuzaiCd ：対象企業食材CD
'*  戻り値      : 正常時：食材名、異常時：""
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
	
	afGetShokuzaiName = ""
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "    [企業食材名称] "
	xSql = xSql & "FROM [M_企業食材] WITH (NOLOCK)  "
	xSql = xSql & "WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    xSql = xSql & "  AND [企業食材CD] = ? "
    Call xParameterList.AddVarchar(vstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetShokuzaiName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetShokuzaiName = xDBResult.RecordTbl(0, 0)
    Case SQL_DATA_NONE
        '処理無し（空文字を返す）
    Case Else
        'SQL_NG
        '初期起動時に使う処理のため、エラーはaplngErrorCodeにセット
        aplngErrorCode = 9999
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afFormat_Date(ByVal vValue)
'************************************************************************
'*  関数名      : Sub afFormat_Date()
'*  機能概要    : 日付をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み日付
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	If vValue = "0000/00/00" Or vValue = "9999/99/99" Then
		afFormat_Date = ""
	Else
		afFormat_Date = cfHtmlEncode(vValue)
	End If
End Function


Function afGet_TankaByTekiyoKubun(byVal vlngBaseTanka, byVal vlngUpTanka, byVal vlngTekiyoKubun)
'************************************************************************
'*  関数名      : Sub afGet_TankaByTekiyoKubun()
'*  機能概要    : 基本の単価に対して、増加分の単価と適用区分を渡して単価計算を行う
'*  引数        : ByVal vlngBaseTanka   ：基本の単価
'*              : ByVal vlngUpTanka     ：増加分の単価
'*              : ByVal vlngTekiyoKubun ：適用区分
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xlngTenpoTanka
    Const P_CON_TANKA_RITSU = 0
    Const P_CON_TANKA_GAKU  = 1
    Const P_CON_TANKA_FIXED = 2

    afGet_TankaByTekiyoKubun = vlngBaseTanka

    Select Case vlngTekiyoKubun
        Case P_CON_TANKA_RITSU
            xlngTenpoTanka = vlngBaseTanka * (1 + vlngUpTanka * 0.01)
        Case P_CON_TANKA_GAKU
            xlngTenpoTanka = vlngBaseTanka + vlngUpTanka
        Case P_CON_TANKA_FIXED
            xlngTenpoTanka = vlngUpTanka
    End Select

    afGet_TankaByTekiyoKubun = xlngTenpoTanka
End Function
%>