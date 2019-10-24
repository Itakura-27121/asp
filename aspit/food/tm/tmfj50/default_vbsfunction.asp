<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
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
        xMessage = Replace(MSG_INF005, "{0}", "営業所")
	Case 104
		xMessage = Replace(MSG_INF005, "{0}", "仕入先")
	Case 105
	    xMessage = "MNT_業務ﾒｰﾙ管理にデータを登録して下さい"
    
    Case G_CON_RESULT_CODE_NO_DATA
	    xMessage = MSG_INF007

	Case P_CON_RESULT_CODE_KANKYO_MASTER_NONE
	    xMessage = "売上ポータルに出力する項目が設定されていません。先に売上ポータル出力項目の設定を行ってください。"
    
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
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
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonShiiresakiCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
        rintKessanDay     = CInt(xTempTbl(0,0))
        rintGatsudoFlg    = CInt(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetJusinNaiyo(vstrComType)
'************************************************************************
'*  関数名      : Function afGetJusinNaiyo()
'*  機能概要    : 検索実行可能な受信内容の取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************

	
	Dim xSql
	Dim xParameterList
	
	afGetJusinNaiyo = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 業務区分"
	xSql = xSql & ",業務名称"
	xSql = xSql & " FROM MNT_業務ﾒｰﾙ管理"
	xSql = xSql & " WHERE 利用者区分 = ?"
	Call xParameterList.AddNumeric(vstrComType, 10, 0)		'利用者区分…Numeric(10, 0)
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintJushinNaiyoCnt, aparrJushinNaiyoTbl, "afGetJusinNaiyo(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetJusinNaiyo(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
        afGetJusinNaiyo = True
    End Select
    Set xParameterList = Nothing
	
End Function


Function afIsExist_UriageKihon()
'************************************************************************
'*  関数名      : Function afIsExist_UriageKihon()
'*  機能概要    : 売上基本マスタの存在チェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
	
	afIsExist_UriageKihon = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM M_売上基本 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'企業CD:Numeric(8, 0)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExist_UriageKihon(default_vbsfunction.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnExist_UriageKihon = True
    Case SQL_DATA_NONE
        apblnExist_UriageKihon = False
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

	afIsExist_UriageKihon = True

    Set xParameterList = Nothing
	
End Function
%>
