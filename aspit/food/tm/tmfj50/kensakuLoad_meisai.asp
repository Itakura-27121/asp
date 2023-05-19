<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
Dim apblnUriageMailDisp         '売上報告メール表示制御
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngSelKigyoCd				= apRequestDataMap.GetStr("lngKigyo")
    apintSelEigyoshoCd			= apRequestDataMap.GetInt("intEigyosho", -1)
	aplngSelShiiresakiCd		= apRequestDataMap.GetLng("lngShiiresaki",0)
    apstrMailAddress			= apRequestDataMap.GetStr("strMailAddress")
    apstrSelJushinNaiyo			= apRequestDataMap.GetStr("strJushinNaiyo")
    apstrSelKigyoName			= apRequestDataMap.GetStr("strSelKigyoName")
	apstrSelEigyoshoName		= apRequestDataMap.GetStr("strSelEigyoshoName") 
	apstrSelShiiresakiName		= apRequestDataMap.GetStr("strSelShiiresakiName")
    apintTohoNewFlg	= apRequestDataMap.GetStr("intTohoNewFlg")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    

    '検索実行可能な受信内容を取得
    If Not afGetJusinNaiyo(apstrWkComType) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
    End If
        
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

	If Not afGetJushinNaiyoName() Then
		Exit Sub
	End If

    If (apstrWkComType <> CON_SIIRE) Then
		'売上基本マスタの存在チェック
		If Not afIsExist_UriageKihon() Then
			Exit Sub
		End If

		'売上報告メールマスタの存在チェック
	    If Not afIsExist_UriageMail() Then
		    Exit Sub
	    End If
    End If

    If apstrSourceId = "" And aplngDataCount = 0  And apintMailConfigCnt = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    Dim xPageHoukou
    Dim xUriageMail_Flg
    Dim xKeijiban_Flg

    
    afGetWorkDataList = False
    

 	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 2)
	xPageHoukou = 1
   
    Set xParameterList = New ParameterList
    


    aparrSelJushinNaiyoTbl	= Split(apstrSelJushinNaiyo,",")
    aparrSelKigyoCdTbl		= Split(aplngSelKigyoCd,",")
    
    'SQL文(明細件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理] WITH(NOLOCK)"
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & " WHERE [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾛｸﾞｲﾝ仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) 'ﾛｸﾞｲﾝ仕入先CD, numeric(8,0)
    Else
		xSql = xSql & " WHERE [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾛｸﾞｲﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   'ﾛｸﾞｲﾝ企業CD, Numeric(8,0)
	End If

	If apstrMailAddress <> "" Then
		xSql = xSql & " AND  [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ] LIKE ?"
		Call xParameterList.AddVarchar("%" & apstrMailAddress & "%", 52)   'ﾒｰﾙｱﾄﾞﾚｽ, Varchar(52)
	End If


    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select
    xParameterList.Clear()
    
	If (apintCurrentPage - 1) * apintDisplayCount = aplngDataCount Then
		apintCurrentPage = apintCurrentPage - 1
	End If
    
	'表示用ﾒｰﾙｱﾄﾞﾚｽリスト取得
    xSql = ""
    xSql = xSql & " SELECT"
	xSql = xSql & " [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",[受信設定名称]"
    xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理] WITH(NOLOCK)"

	If apstrWkComType = CON_SIIRE Then
	    xSql = xSql & " WHERE [ﾛｸﾞｲﾝ仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) 'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	Else
		xSql = xSql & " WHERE [ﾛｸﾞｲﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) 'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	End If


	If apstrMailAddress <> "" Then
		xSql = xSql & " AND  [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ] LIKE ?"
		Call xParameterList.AddVarchar("%" & apstrMailAddress & "%", 52)   'ﾒｰﾙｱﾄﾞﾚｽ, Varchar(52)
	End If
	xSql = xSql & " ORDER BY ﾒｰﾙｱﾄﾞﾚｽID"
	

	
    Select Case cfMkSearchTbl_Param(xSql, xParameterList, xPageHoukou, apintDisplayCount, xlngRecordFrom, aplngDataCount, aparrMailConfigTbl, "afGetWorkDataList(kensaku_loss_rateLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_SUCCESS
		apintMailConfigCnt = aplngDataCount - apintDisplayCount * (apintCurrentPage - 1)
		If apintDisplayCount < apintMailConfigCnt Then
			apintMailConfigCnt = apintDisplayCount
		End If
	    aplngCurrentMailAddressId = CLng(aparrMailConfigTbl(0,0))
    End Select

	
	xParameterList.Clear()


	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",[受信設定名称]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[業務区分]"
	xSql = xSql & ",[業務名称]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[企業CD]"
	xSql = xSql & ",CASE WHEN [M_送信ﾒｰﾙ管理].[企業CD] = 0 THEN '全企業' ELSE [企業名称] END"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[仕入先CD]"
	xSql = xSql & ",[M_送信ﾒｰﾙ管理].[営業所CD]"
	xSql = xSql & ",[営業所名称]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[食材明細表示区分]"
	xSql = xSql & ",CASE WHEN [通知時刻_00] = 1 THEN '00:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_01] = 1 THEN '01:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_02] = 1 THEN '02:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_03] = 1 THEN '03:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_04] = 1 THEN '04:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_05] = 1 THEN '05:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_06] = 1 THEN '06:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_07] = 1 THEN '07:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_08] = 1 THEN '08:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_09] = 1 THEN '09:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_10] = 1 THEN '10:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_11] = 1 THEN '11:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_12] = 1 THEN '12:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_13] = 1 THEN '13:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_14] = 1 THEN '14:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_15] = 1 THEN '15:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_16] = 1 THEN '16:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_17] = 1 THEN '17:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_18] = 1 THEN '18:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_19] = 1 THEN '19:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_20] = 1 THEN '20:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_21] = 1 THEN '21:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_22] = 1 THEN '22:30' ELSE '' END"
	xSql = xSql & ",CASE WHEN [通知時刻_23] = 1 THEN '23:30' ELSE '' END"
	xSql = xSql & ",LTRIM(STR([通知時刻_00])) + ',' + LTRIM(STR([通知時刻_01])) + ',' + LTRIM(STR([通知時刻_02])) + ',' + LTRIM(STR([通知時刻_03])) + ',' +"
	xSql = xSql & " + LTRIM(STR([通知時刻_04])) + ',' + LTRIM(STR([通知時刻_05])) + ',' + LTRIM(STR([通知時刻_06])) + ',' + LTRIM(STR([通知時刻_07])) + ',' +"
	xSql = xSql & " + LTRIM(STR([通知時刻_08])) + ',' + LTRIM(STR([通知時刻_09])) + ',' + LTRIM(STR([通知時刻_10])) + ',' + LTRIM(STR([通知時刻_11])) + ',' +"
	xSql = xSql & " + LTRIM(STR([通知時刻_12])) + ',' + LTRIM(STR([通知時刻_13])) + ',' + LTRIM(STR([通知時刻_14])) + ',' + LTRIM(STR([通知時刻_15])) + ',' +"
	xSql = xSql & " + LTRIM(STR([通知時刻_16])) + ',' + LTRIM(STR([通知時刻_17])) + ',' + LTRIM(STR([通知時刻_18])) + ',' + LTRIM(STR([通知時刻_19])) + ',' +"
	xSql = xSql & " + LTRIM(STR([通知時刻_20])) + ',' + LTRIM(STR([通知時刻_21])) + ',' + LTRIM(STR([通知時刻_22])) + ',' + LTRIM(STR([通知時刻_23]))"
	xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",CASE WHEN EXISTS"
    xSql = xSql & " (SELECT [M_FTP企業管理_新].[企業CD] FROM [M_FTP企業管理_新]"
    xSql = xSql & " WHERE [M_FTP企業管理_新].[企業CD] = [M_送信ﾒｰﾙ管理].[企業CD]"
    xSql = xSql & ") THEN 1 ELSE 0 END AS FTP企業管理_新"
	xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " ON [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID] = [M_送信ﾒｰﾙ管理].[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & " LEFT JOIN [M_承認却下ﾒｰﾙ管理]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[ﾒｰﾙｱﾄﾞﾚｽID] = [M_承認却下ﾒｰﾙ管理].[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & "	AND [M_送信ﾒｰﾙ管理].[企業CD] = [M_承認却下ﾒｰﾙ管理].[企業CD] "
	xSql = xSql & "	AND [M_送信ﾒｰﾙ管理].[業務区分] = 2"
	xSql = xSql & " LEFT JOIN [M_企業]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[企業CD] = [M_企業].[企業CD]"
	xSql = xSql & " LEFT JOIN [M_店舗]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先営業所]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[仕入先CD] = [M_仕入先営業所].[仕入先CD]"
	xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[営業所CD] = [M_仕入先営業所].[営業所CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[仕入先CD] = [M_仕入先].[仕入先CD]"
	xSql = xSql & " LEFT JOIN [MNT_業務ﾒｰﾙ管理]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[業務区分] = [MNT_業務ﾒｰﾙ管理].[業務区分]"
	xSql = xSql & " AND [MNT_業務ﾒｰﾙ管理].[利用者区分] = ?"
	Call xParameterList.AddNumeric(apstrWkComType, 10, 0)		'利用者区分…Numeric(10, 0)
    xSql = xSql & " LEFT JOIN [M_企業仕入先]"
	xSql = xSql & " ON [M_送信ﾒｰﾙ管理].[企業CD] = [M_企業仕入先].[企業CD]"
    xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[仕入先CD] = [M_企業仕入先].[仕入先CD]"

    xKeijiban_Flg = false
    xUriageMail_Flg = false

	xSql = xSql & " WHERE [M_送信ﾒｰﾙ管理].[業務区分] IN("    
    For xIdx = 0 To UBound(aparrSelJushinNaiyoTbl)
		If xIdx =  0 Then
			xSql = xSql & " ?"
		Else
		    xSql = xSql & ",?"
		End If
		Call xParameterList.AddNumeric(aparrSelJushinNaiyoTbl(xIdx), 1,0)   '業務区分, Numeric(1,0)		
        If (Clng(aparrSelJushinNaiyoTbl(xIdx)) = P_CON_KBN_GYOMU_KEIJIBAN) Then
            xKeijiban_Flg = true
        End If
        If (Clng(aparrSelJushinNaiyoTbl(xIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL) Then
            xUriageMail_Flg = true
        End If

    Next 
	xSql = xSql & " )"
	If apstrWkComType = CON_SIIRE Then

		xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(8,0)
		If aparrSelKigyoCdTbl(0) <> "-1" Then
			xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[企業CD] IN (0,"

			For xIdx = 0 To UBound(aparrSelKigyoCdTbl)
				If xIdx =  0 Then
					xSql = xSql & " ?"
				Else
					xSql = xSql & ",?"
				End If
				Call xParameterList.AddNumeric(aparrSelKigyoCdTbl(xIdx), 8,0)   '企業CD, Numeric(8,0)
				If xIdx = UBound(aparrSelKigyoCdTbl) Then
					xSql = xSql & ")"
				End If
			Next
		End If

		If apintSelEigyoshoCd <> -1 Then 
            If (apintSelEigyoshoCd = 0) Then
			    xSql = xSql & " AND ([M_送信ﾒｰﾙ管理].[業務区分] = 2 "
                xSql = xSQl & "     OR ( [M_送信ﾒｰﾙ管理].[業務区分] <> 2 AND [M_送信ﾒｰﾙ管理].[営業所CD] = ? ))"
            Else
			    xSql = xSql & " AND ([M_送信ﾒｰﾙ管理].[業務区分] = 2 "
                xSql = xSQl & "     OR ( [M_送信ﾒｰﾙ管理].[業務区分] <> 2 AND [M_送信ﾒｰﾙ管理].[営業所CD] IN (9999,?) ))"

            End If

			Call xParameterList.AddNumeric(apintSelEigyoshoCd, 4,0)		'営業所CD, numeric(4,0)
		End If

		xSql = xSql & " AND [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾛｸﾞｲﾝ仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) 'ﾛｸﾞｲﾝ仕入先CD, numeric(8,0)

	    If apstrMailAddress <> "" Then
		    xSql = xSql & " AND  [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ] LIKE ?"
		    Call xParameterList.AddVarchar("%" & apstrMailAddress & "%", 52)   'ﾒｰﾙｱﾄﾞﾚｽ, Varchar(52)
	    End If

	Else

        If (xKeijiban_Flg) Then
		    xSql = xSql & " AND "
            If (xUriageMail_Flg) Then
		        xSql = xSql & " ( "
            End If
		    xSql = xSql & " ([M_送信ﾒｰﾙ管理].[業務区分] =  " & P_CON_KBN_GYOMU_KEIJIBAN
            
            If aplngSelShiiresakiCd <> 0 Then
		        xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[仕入先CD] IN (0, ?)"
		        Call xParameterList.AddNumeric(aplngSelShiiresakiCd, 8,0)		'選択仕入先CD, numeric(8,0)
            End If

		    If apintSelEigyoshoCd <> -1 Then 
                If (apintSelEigyoshoCd = 0) Then
			        xSql = xSql & " AND  [M_送信ﾒｰﾙ管理].[営業所CD] IN (?) "
                Else
			        xSql = xSql & " AND  [M_送信ﾒｰﾙ管理].[営業所CD] IN (9999,?) "
                End If

			    Call xParameterList.AddNumeric(apintSelEigyoshoCd, 4,0) '営業所CD, numeric(4,0)
            End If

	        If apstrMailAddress <> "" Then
		        xSql = xSql & " AND  [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ] LIKE ?"
		        Call xParameterList.AddVarchar("%" & apstrMailAddress & "%", 52)   'ﾒｰﾙｱﾄﾞﾚｽ, Varchar(52)
	        End If

	        xSql = xSql & " AND [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID] BETWEEN ? AND ?"
	        Call xParameterList.AddNumeric(CLng(aparrMailConfigTbl(0,0)), 12, 0)   'ﾒｰﾙｱﾄﾞﾚｽID, Numeric(12,0)
	        Call xParameterList.AddNumeric(CLng(aparrMailConfigTbl(0,apintMailConfigCnt - 1)), 12, 0)   'ﾒｰﾙｱﾄﾞﾚｽID, Numeric(12,0)

             xSql = xSql & " )"
            
        End If

        If (xUriageMail_Flg) Then
            If (xKeijiban_Flg) Then
		        xSql = xSql & " OR "
            Else
		        xSql = xSql & " AND "
            End If
		    xSql = xSql & "  ([M_送信ﾒｰﾙ管理].[業務区分] =  " & P_CON_KBN_GYOMU_URIAGE_MAIL 

	        If apstrMailAddress <> "" Then
		        xSql = xSql & " AND  [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ] LIKE ?"
		        Call xParameterList.AddVarchar("%" & apstrMailAddress & "%", 52)   'ﾒｰﾙｱﾄﾞﾚｽ, Varchar(52)
	        End If

	        xSql = xSql & " AND [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽID] BETWEEN ? AND ?"
	        Call xParameterList.AddNumeric(CLng(aparrMailConfigTbl(0,0)), 12, 0)   'ﾒｰﾙｱﾄﾞﾚｽID, Numeric(12,0)
	        Call xParameterList.AddNumeric(CLng(aparrMailConfigTbl(0,apintMailConfigCnt - 1)), 12, 0)   'ﾒｰﾙｱﾄﾞﾚｽID, Numeric(12,0)

            xSql = xSql & " )"
    
            If (xKeijiban_Flg) Then
		        xSql = xSql & " ) "
            End If
        End If

		xSql = xSql & " AND [M_送信ﾒｰﾙ管理].[企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ企業CD, Numeric(8,0)
		xSql = xSql & " AND [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾛｸﾞｲﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   'ﾛｸﾞｲﾝ企業CD, Numeric(8,0)
	End If

    xSql = xSql & " ORDER BY ﾒｰﾙｱﾄﾞﾚｽID,業務区分,企業CD,仕入先CD,店舗CD,営業所CD"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE

    Case Else
        'SQL_SUCCESS
        
    End Select

    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Function afGetJushinNaiyoName()
'************************************************************************
'*  関数名      : Sub afGetJushinNaiyoName()
'*  機能概要    : 選択した受信内容名称を全て取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx

	afGetJushinNaiyoName = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT [業務名称]"
	xSql = xSql & " FROM MNT_業務ﾒｰﾙ管理"
	xSql = xSql & " WHERE [業務区分] IN("    
	For xIdx = 0 To UBound(aparrSelJushinNaiyoTbl)
		If xIdx =  0 Then
			xSql = xSql & " ?"
		Else
			xSql = xSql & ",?"
		End If
		Call xParameterList.AddNumeric(aparrSelJushinNaiyoTbl(xIdx), 1,0)   '業務区分, Numeric(1,0)		
	Next 
	xSql = xSql & " )"
	xSql = xSql & " AND 利用者区分 = ?"
	Call xParameterList.AddNumeric(apstrWkComType, 10, 0)		'利用者区分…Numeric(10, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetJushinNaiyoName(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetJushinNaiyoName(kensakuLoad_meisai.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
		apstrSelJushinNaiyoName = ""
		For xIdx = 0 To UBound(xTempTbl,2)
			If xIdx <> 0 Then
				apstrSelJushinNaiyoName = apstrSelJushinNaiyoName & "、"
			End If
			apstrSelJushinNaiyoName = apstrSelJushinNaiyoName & xTempTbl(0, xIdx)
		Next		
		afGetJushinNaiyoName = True
    End Select
    Set xParameterList = Nothing

End Function

Function afIsExist_UriageMail()
'************************************************************************
'*  関数名      : Function afIsExist_UriageMail()
'*  機能概要    : 売上報告ﾒｰﾙ設定マスタの存在チェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
	
	afIsExist_UriageMail = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM M_売上報告ﾒｰﾙ設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'企業CD:Numeric(8, 0)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afIsExist_UriageMail(kensakuLoad_meisai.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If (apblnExist_UriageKihon) Then
            apblnUriageMailDisp = True
        Else
            apblnUriageMailDisp = False
        End If
    Case SQL_DATA_NONE
        apblnUriageMailDisp = False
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

	afIsExist_UriageMail = True

    Set xParameterList = Nothing
	
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>

<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Dim xIdx2
    ' 総ページ数
    xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
    If xMaxPage = 0 Then
		xMaxPage  = 1
    End If
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apintMailConfigCnt > 0 And apintCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
    <table>
    <tr>
        <td>
            <div class="divKensakuJyoken" style="margin : 5px;">
                <table>
                <colgroup>
                    <col width="80px">
                    <col width="*">
                    <col width="150px">
                    <col width="80px">
                    <col width="*">
                    <col width="150px">
                </colgroup>
                <tr>
                    <td nowrap>受信内容</td>
                    <td nowrap>：</td>
                    <td colspan="4" nowrap>
					<% cwStr(apstrSelJushinNaiyoName) %>
                    </td>

                </tr>
                <tr>
                    <td nowrap><% cwStr(cfIIf(apstrWkComType = CON_SIIRE,"企業","仕入先")) %></td>
                    <td nowrap>：</td>
                    <td nowrap><% cwStr(cfIIf(apstrWkComType = CON_SIIRE, apstrSelKigyoName, apstrSelShiiresakiName)) %></td>

					<td nowrap>営業所</td>
                    <td nowrap>：</td>
					<td nowrap><% cwStr(apstrSelEigyoshoName) %></td>
                </tr>

                </table>
            </div>
        </td>

    </tr>
    </table>
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="intCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apintMailConfigCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, apintCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>1</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="intMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>

<%'レイヤ用メッセージ領域'%>
<div id="idMessageBlock_UriageMail" class="nodisp messageBlock" style="width:100%;">
    <div id="spanMessage_UriageMail" class="forMessage"></div>
</div>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()

For xIdx = 0 To apintMailConfigCnt - 1
	Call asCreateHtml_MeisaiSearch_TableField_MailAddress(xIdx)
    For xIdx2 = 0 To aplngRecordCnt - 1
        If CLng(aparrMailConfigTbl(0,xIdx)) = CLng(aparrRecordTbl(0,xIdx2)) Then
			'メールアドレス設定をHTML出力
            Call asCreateHtml_MeisaiSearch_TableField(xIdx2)
        End If
    Next
Next

%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="strSelShiiresakiName"  value="<% cwStr(apstrSelShiiresakiName) %>" />
<input type="hidden" id="strSelKigyoName"		value="<% cwStr(apstrSelKigyoName) %>"/>
<input type="hidden" id="strSelEigyoshoName"		value="<% cwStr(apstrSelEigyoshoName) %>"/>
<input type="hidden" id="intEigyosho"		value="<% cwStr(apintSelEigyoshoCd) %>"/>
<input type="hidden" id="strMailAddress" value="<% cwStr(apstrMailAddress) %>"/>
<input type="hidden" id="hidblnUriageMailDisp"    value="<% cwStr(apblnUriageMailDisp) %>"/>
<input type="hidden" id="hidblnExist_UriageKihon" value="<% cwStr(apblnExist_UriageKihon) %>"/>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'************************************************************************
%>
<% If apstrWkComType = CON_SIIRE Then %>
    <tr>
	    <td class="cell_orange cell_center" colspan="2" nowrap>受信設定名【メールアドレス】</td>
        <td class="cell_header cell_center" rowspan="2" nowrap>メール本文に<br />食材明細を表示</td>
	    <td class="cell_header cell_center" colspan="3" nowrap>設定対象</td>
        <td class="cell_header cell_center" style="width:70px;" rowspan="2" nowrap>通知時刻</td>
        <td class="cell_header cell_center" colspan="2" nowrap>送信する</td>
    </tr>
    <tr>
        <td class="cell_header cell_center" style="width:150px;" nowrap>内容変更</td>
        <td class="cell_header cell_center" style="width:120px;" nowrap>受信内容</td>
        <td class="sub_cell_header2 cell_center" style="width:150px;" nowrap>企業名</td>
        <td class="sub_cell_header2 cell_center" style="width:150px;" nowrap>店舗名</td>
        <td class="sub_cell_header2 cell_center" style="width:150px;" nowrap>営業所名</td>    
        <td class="cell_header cell_center" style="width:80px;" nowrap>タイミング</td>
        <td class="cell_header cell_center" style="width:60px;" nowrap>時刻</td>
    </tr>
<% Else %>
    <tr>
	    <td class="cell_orange cell_center" colspan="2" nowrap>受信設定名【メールアドレス】</td>
	    <td class="cell_header cell_center" colspan="3" nowrap>設定対象</td>
    </tr>
    <tr>
        <td class="cell_header cell_center" style="width:150px;" nowrap>内容変更</td>
        <td class="cell_header cell_center" style="width:120px;" nowrap>受信内容</td>
        <td class="sub_cell_header2 cell_center" style="width:200px;" nowrap>仕入先名</td>
        <td class="sub_cell_header2 cell_center" style="width:200px;" nowrap>営業所名</td>    
        <td class="sub_cell_header2 cell_center" style="width:200px;" nowrap>店舗名</td>
    </tr>
<% End If %>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_MailAddress(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_MailAddress()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
    Const IDX_MAILADDRESS_ID				= 0		'ﾒｰﾙｱﾄﾞﾚｽID
    Const IDX_MAILADDRESS					= 1		'ﾒｰﾙｱﾄﾞﾚｽ
    Const IDX_RECEPTION_CONFIG_NAME			= 2		'受信設定名称
    Dim xIdx
%>
<% If apstrWkComType = CON_SIIRE Then %>
    <tr>
        <td class="cell_orange" colspan="1" nowrap>
		    <img src="<% cwStr(G_CON_IMG_BTN_UPDATE_MAILADDRESS) %>" name="imgUpdateMailAddress" class="img_button left"
		    alt="メールアドレスの設定修正する" title="メールアドレスの設定修正する" onclick="asOpenPopupInsertLayer(1,<% cwStr(vIdx) %>);"/>
        </td>
        <td  class="cell_orange" colspan="3" nowrap>
		    <label style="padding-left:20px;vertical-align: middle;"><% cwStr(aparrMailConfigTbl(IDX_RECEPTION_CONFIG_NAME,vIdx) & "【" & aparrMailConfigTbl(IDX_MAILADDRESS, vIdx) & "】") %> </label>    
        </td>
        <td class="cell_orange" colspan="2" nowrap>
		    <select id="selGyomuNaiyo_<% cwStr(vIdx) %>" class="sel_100per">
		    <% Call csMakeTblList(aparrJushinNaiyoTbl, apintJushinNaiyoCnt, 0, 1, "0") %>
		    </select>
        </td>
        <td class="cell_orange" colspan="3" nowrap>
		    <img src="<% cwStr(G_CON_IMG_BTN_ADD_MEISAI) %>" name="imgInsertMeisai" class="img_button left"
		    alt="追加する" title="追加する" onclick="asOpenPopupMailConfigLayer(0,<% cwStr(vIdx) %>)" />    
        </td>
    </tr>
<% Else %>
    <tr>
        <td class="cell_orange" nowrap>
		    <img src="<% cwStr(G_CON_IMG_BTN_UPDATE_MAILADDRESS) %>" name="imgUpdateMailAddress" class="img_button left"
		    alt="メールアドレスの設定修正する" title="メールアドレスの設定修正する" onclick="asOpenPopupInsertLayer(1,<% cwStr(vIdx) %>);"/>
        </td>
        <td  class="cell_orange" colspan="2" nowrap>
		    <label style="padding-left:20px;vertical-align: middle;"><% cwStr(aparrMailConfigTbl(IDX_RECEPTION_CONFIG_NAME,vIdx) & "【" & aparrMailConfigTbl(IDX_MAILADDRESS, vIdx) & "】") %> </label>    
        </td>
        <td class="cell_orange" nowrap>
		    <select id="selGyomuNaiyo_<% cwStr(vIdx) %>" class="sel_100per">
            <% For xIdx = 0 To apintJushinNaiyoCnt -1 %>
                <% If (Clng(aparrJushinNaiyoTbl(0,xIdx)) <> P_CON_KBN_GYOMU_URIAGE_MAIL) OR (Clng(aparrJushinNaiyoTbl(0,xIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL) And apblnExist_UriageKihon Then %>
                <option value="<% cwStr(aparrJushinNaiyoTbl(0,xIdx)) %>"><% cwStr(aparrJushinNaiyoTbl(1,xIdx)) %></option>
                <% End If %>
            <% Next %>
		    </select>
        </td>
        <td class="cell_orange" nowrap>
		    <img src="<% cwStr(G_CON_IMG_BTN_ADD_MEISAI) %>" name="imgInsertMeisai" class="img_button left"
		    alt="追加する" title="追加する" onclick="asOpenPopupMailConfigLayer(0,<% cwStr(vIdx) %>)" />    
        </td>
    </tr>

<% End If %>

<input type="hidden" id="strMailAddress_<% cwStr(vIdx) %>" value="<% cwStr(aparrMailConfigTbl(IDX_MAILADDRESS,vIdx)) %>" />
<input type="hidden" id="strJushinConfigName_<% cwStr(vIdx) %>" value="<% cwStr(aparrMailConfigTbl(IDX_RECEPTION_CONFIG_NAME,vIdx)) %>" />
<input type="hidden" id="strMailAddressId_<% cwStr(vIdx) %>" value="<% cwStr(aparrMailConfigTbl(IDX_MAILADDRESS_ID,vIdx)) %>" />
<%

End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
    Const IDX_MAILADDRESS_ID				= 0		'ﾒｰﾙｱﾄﾞﾚｽID
    Const IDX_MAILADDRESS					= 1		'ﾒｰﾙｱﾄﾞﾚｽ
    Const IDX_RECEPTION_CONFIG_NAME			= 2		'受信設定名称
    Const IDX_GYOMU_KBN						= 3		'業務区分
    Const IDX_GYOMU_NAME					= 4		'業務名称
    Const IDX_KIGYO_CODE					= 5		'企業CD
    Const IDX_KIGYO_NAME					= 6		'企業名称
    Const IDX_TENPO_CODE					= 7		'店舗CD
    Const IDX_TENPO_NAME					= 8		'店舗名称
    Const IDX_SHIIRESAKI_CODE				= 9		'仕入先CD
    Const IDX_EIGYOSHO_CODE					= 10    '営業所CD
    Const IDX_EIGYOSHO_NAME					= 11	'営業所名称
    Const IDX_SENDING_KBN					= 12	'送信区分
    Const IDX_SENDING_TIME					= 13	'送信時刻
    Const IDX_JUCHU_MEISAI_DISPLAY_FLG		= 14	'受注明細表示区分
    Const IDX_SHOKUZAI_MEISAI_DISPLAY_FLG	= 15	'食材明細表示区分
    Const IDX_SENDING_TIME_CSV				= 40	'通知時刻ﾌﾗｸﾞ(CSV形式)
    Const IDX_SHIIRESAKI_NAME				= 41	'仕入先名称
    Const IDX_TOHONEW_FLG                   = 42    '管理パターン「専用（トーホー発注）」
    Dim xIdx
    Dim xCnt
    Dim xstrTime
    Dim xKubun
    Dim xblnMailAddressFlg
    
    
    
    '通知時刻を取得
    xstrTime = ""
    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_SHONIN Then 
		For xIdx = 0 To 23
			If aparrRecordTbl(IDX_SHOKUZAI_MEISAI_DISPLAY_FLG + 1 + xIdx, vIdx) <> "" Then
				If xCnt = 2 Then
					xstrTime = xstrTime & " 他"
					Exit For
				End If
				If xCnt <> 0 Then
					xstrTime = xstrTime & "、"
				End If

				xstrTime = xstrTime & aparrRecordTbl(IDX_SHOKUZAI_MEISAI_DISPLAY_FLG + 1 + xIdx, vIdx)
				xCnt = xCnt + 1
			End If
		Next
	Else
		xstrTime = "-"
    End If
    
    xKubun = aparrRecordTbl(IDX_RECEPTION_CONFIG_NAME, vIdx)

%>

<% If apstrWkComType = CON_SIIRE Then %>
    <tr>
	    <td class="cell_field cell_left" nowrap>
		    <img src="<% cwStr(G_CON_IMG_BTN_UPDATE_MEISAI) %>" name="imgUpdateMeisai" class="img_button left"
		    alt="内容変更・削除する" title="内容変更・削除する" onclick="asOpenPopupMailConfigLayer(1,<% cwStr(vIdx) %>)"/>
	    </td>
	    <td class="cell_field cell_left" nowrap>
	        <% cwStr(aparrRecordTbl(IDX_GYOMU_NAME, vIdx)) %>
	    </td>
	    <td class="cell_field cell_center" nowrap>
		    <% 
		    Select Case aparrRecordTbl(IDX_SHOKUZAI_MEISAI_DISPLAY_FLG, vIdx)
		    Case "0"
			    cwStr("明細表示しない") 
		    Case "1"
			    cwStr("明細表示する") 
		    Case Else
			    cwStr("-") 
		    End Select
		    %>
        </td>
        <td class="cell_field cell_left" nowrap>
		    <% cwStr(aparrRecordTbl(IDX_KIGYO_NAME,vIdx)) %>
        </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_TENPO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% cwStr(cfIIf(aparrRecordTbl(IDX_TENPO_CODE,vIdx) = "0", "-",aparrRecordTbl(IDX_TENPO_NAME,vIdx))) %>
        </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% 
			    Select Case aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)
			    Case "9999"
				    cwStr("全営業所")
			    Case "0"
				    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_SHONIN Then
					    cwStr("-")
				    Else
					    cwStr(" ")
				    End If
			    Case Else
				    cwStr(aparrRecordTbl(IDX_EIGYOSHO_NAME,vIdx)) 
			    End Select			
		    %>
        </td>
        <td class="cell_field cell_center" nowrap>
		    <% cwStr(xstrTime) %>
        </td>
        <td class="cell_field cell_center" nowrap>
		    <% 
		    Select Case aparrRecordTbl(IDX_SENDING_KBN, vIdx)
		    Case "0"
			    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_JUCHU_OSHIRASE Or Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_HACCHU Then
				    cwStr("常時") 
			    Else
				    cwStr("-")
			    End If
		    Case "1"
			    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) <> P_CON_KBN_GYOMU_SHOKUZAI_SHONIN Then
				    cwStr("受注有り時") 
			    Else
				    cwStr("-")
			    End If
		    Case Else
			    cwStr("-") 
		    End Select
		    %>
        </td>
        <td class="cell_field cell_center" nowrap>
		    <% 
		    Select Case Trim(aparrRecordTbl(IDX_SENDING_TIME,vIdx))
		    Case ""
			    If Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_JUCHU_OSHIRASE Or Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_HACCHU Then
				    cwStr("") 
			    Else
				    cwStr("-")
			    End If
            Case "99:99"
                cwStr("即時") 
		    Case Else
			    cwStr(aparrRecordTbl(IDX_SENDING_TIME,vIdx)) 
		    End Select
			    %>
        </td>
    </tr>

<% Else %>
    <tr>
	    <td class="cell_field cell_left" nowrap>
		    <img src="<% cwStr(G_CON_IMG_BTN_UPDATE_MEISAI) %>" name="imgUpdateMeisai" class="img_button left"
		    alt="内容変更・削除する" title="内容変更・削除する" onclick="asOpenPopupMailConfigLayer(1,<% cwStr(vIdx) %>)"/>
	    </td>
	    <td class="cell_field cell_left" nowrap>
	        <% cwStr(aparrRecordTbl(IDX_GYOMU_NAME, vIdx)) %>
	    </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL, "cell_center","cell_left")) %>" nowrap>
        <% IF (Clng(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL) Then %>
            <%cwStr("-")%>
        <% Else %>
            <% 
			    Select Case aparrRecordTbl(IDX_SHIIRESAKI_CODE,vIdx)
			    Case "0"
				    cwStr("全仕入先")
			    Case Else
				    cwStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME,vIdx)) 
			    End Select
            %>
        <% End If %>
        </td>
        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% 
			    Select Case aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)
			    Case "9999"
				    cwStr("全営業所")
			    Case "0"
				    If (Cint(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_SHOKUZAI_SHONIN) OR (Clng(aparrRecordTbl(IDX_GYOMU_KBN,vIdx)) = P_CON_KBN_GYOMU_URIAGE_MAIL) Then
					    cwStr("-")
				    Else
					    cwStr(" ")
				    End If
			    Case Else
				    cwStr(aparrRecordTbl(IDX_EIGYOSHO_NAME,vIdx)) 
			    End Select			
		    %>
        </td>

        <td class="cell_field <% cwStr(cfIIf(Cint(aparrRecordTbl(IDX_TENPO_CODE,vIdx)) = 0, "cell_center","cell_left")) %>" nowrap>
		    <% cwStr(cfIIf(aparrRecordTbl(IDX_TENPO_CODE,vIdx) = "0", "-",aparrRecordTbl(IDX_TENPO_NAME,vIdx))) %>
        </td>
    </tr>
<% End If %>

<input type="hidden" id="intGyomuNaiyo_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_GYOMU_KBN, vIdx)) %>" />
<input type="hidden" id="strMailAddress_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_MAILADDRESS,vIdx)) %>" />
<input type="hidden" id="strMailAddressId_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_MAILADDRESS_ID,vIdx)) %>" />
<input type="hidden" id="lngShiiresakiCd_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE,vIdx)) %>" />
<input type="hidden" id="intEigyoshoCd_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_EIGYOSHO_CODE,vIdx)) %>" />
<input type="hidden" id="strEigyoshoName_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_EIGYOSHO_NAME,vIdx)) %>" />
<input type="hidden" id="lngKigyoCd_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_KIGYO_CODE,vIdx)) %>" />
<input type="hidden" id="strKigyoName_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_KIGYO_NAME,vIdx)) %>" />
<input type="hidden" id="intTenpoCd_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_TENPO_CODE,vIdx)) %>" />
<input type="hidden" id="strTenpoName_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_TENPO_NAME,vIdx)) %>" />
<input type="hidden" id="intShokuzaiMeisaiDispKbn_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_SHOKUZAI_MEISAI_DISPLAY_FLG,vIdx)) %>" />
<input type="hidden" id="intSendingKbn_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_SENDING_KBN,vIdx)) %>" />
<input type="hidden" id="strSendingTime_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_SENDING_TIME,vIdx)) %>" />
<input type="hidden" id="intJuchuMeisaiDispKbn_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_JUCHU_MEISAI_DISPLAY_FLG,vIdx)) %>" />
<input type="hidden" id="strSendingTimeKbnCSV_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_SENDING_TIME_CSV,vIdx)) %>"/>
<input type="hidden" id="intTohoNewFlg_Meisai_<% cwStr(vIdx) %>" value="<% cwStr(aparrRecordTbl(IDX_TOHONEW_FLG,vIdx)) %>"/>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div id="divResult_MeisaiSearch">
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="intMeisaiDisplayCount" value="<% cwStr(apintDisplayCount) %>" />
<input type="hidden" id="lngRecordCnt"          value="0" />
<input type="hidden" id="intCurrentPage"        value="1" />
<input type="hidden" id="hidCurrentPage"        value="1" />
<input type="hidden" id="hidMaxPage"            value="0" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="strSelShiiresakiName"  value="<% cwStr(apstrSelShiiresakiName) %>" />
<input type="hidden" id="strSelKigyoName"		value="<% cwStr(apstrSelKigyoName) %>"/>
<input type="hidden" id="strSelEigyoshoName"		value="<% cwStr(apstrSelEigyoshoName) %>"/>
</div>
<%  
End Sub
%>
