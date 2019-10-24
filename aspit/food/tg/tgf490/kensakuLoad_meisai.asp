<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf490/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap        = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintShoriMode              = apRequestDataMap.GetInt("intShoriMode",P_CON_SHORI_MODE_ZAIKOSHIME)
    
	apintKessanDay              = apRequestDataMap.GetInt("intKessanDay",99)
	apintGatsudoFlg             = apRequestDataMap.GetInt("intGatsudoFlg",0)
	apstrZaikoShimeKitenDay     = apRequestDataMap.GetStr("strZaikoShimeKitenDay")
	apstrZaikoShimeEndDay       = apRequestDataMap.GetStr("strZaikoShimeEndDay")
	
	apstrTenpoList              = apRequestDataMap.GetStr("intTenpoCsv")
	apstrZaikoShimeDate         = apRequestDataMap.GetStr("dateZaikoShimeDate")
    apstrZaikoShimeDate_Zenkai  = apRequestDataMap.GetStr("dateZaikoShimeDate_Zenkai")
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
	Call csMonitorLog("kensakuLoad_meisai.asp	", "START")
    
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
    
    Call asCreateHtml_MeisaiSearch()
    
    Set apRequestDataMap = Nothing
    
	Call csMonitorLog("kensakuLoad_meisai.asp	", "END" & vbCrLf)
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
Dim xintStatusNumber  '前回処理状況

    '処理前チェック・表示データ取得
	If Not afChkZaikoShime() Then
		Exit Sub
	End If
	
    '前回締or洗替処理の処理状況を変数へ格納
    If aplngZaikoShimeKanriCnt = 0 Then
    	xintStatusNumber    = P_CON_SHIME_STATUS_SUCCESS
    Else
        xintStatusNumber    = CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS,0))
	End If
	
	If apstrSourceId = "" AND xintStatusNumber <> P_CON_SHIME_STATUS_PROCESSING AND apintKyouseiSyuryoFlg <> 1 Then
		
		If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
			Call csMonitorLog("kensakuLoad_meisai.asp	", "ShimeSyoriStart")
		Else
			Call csMonitorLog("kensakuLoad_meisai.asp	", "AraigaeSyoriStart")
		End If
	
		objConn.BeginTrans

		'G_在庫締管理Fの登録
		If Not afInsertZaikoShimeKanri() Then
			objConn.RollbackTrans
			Exit Sub
		End If
		
		'WG_単価洗替店舗の登録(単価再計算のときのみ) --> DELETE-INSERT
		If apintShoriMode = P_CON_SHORI_MODE_TANKA_ARAIGAE Then
			If Not afDeleteTankaAraigaeTenpo() Then
				objConn.RollbackTrans
				Exit Sub
			End If
			
			If Not afInsertTankaAraigaeTenpo() Then
				objConn.RollbackTrans
				Exit Sub
			End If
		End If
		
		'バッチファイルの呼び出し
		If Not afStartUpEXE() Then
			objConn.RollbackTrans
			Exit Sub
		End If
		
		objConn.CommitTrans
    	
    End If

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetZaikoShimeDataList() Then
        Exit Sub
    End If
    
End Sub



Function afChkZaikoShime()
'************************************************************************
'*  関数名      : Function afChkZaikoShime
'*  機能概要    : 在庫締めの処理前チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
	
	afChkZaikoShime = False
	
    apintKyouseiSyuryoFlg = 0
    'G_在庫締管理F(前回実行結果の詳細)のデータ取得
    If Not afGetZaikoShimeKanriF() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	If( aplngZaikoShimeKanriCnt > 0 )Then
		If( CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS,0)) <> P_CON_SHIME_STATUS_PROCESSING )Then
			'M_在庫ｺﾝﾄﾛｰﾙ(在庫締年月)のデータ取得
			If Not afGetZaikoControlM() Then
				apintResultCode = G_CON_RESULT_CODE_NG
				Exit Function
			End If
		End If
	Else
		'M_在庫ｺﾝﾄﾛｰﾙ(在庫締年月)のデータ取得
		If Not afGetZaikoControlM() Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Function
		End If
		apstrZaikoShimeDate_Zenkai = apstrZaikoShimeDate
	End If
	

	
	apstrZaikoShimeDateMsg = Left(apstrZaikoShimeDate,4) & "年" & Right(apstrZaikoShimeDate,2) & "月度"
    
    '在庫締の月度終了日を取得
    Call csGetGetudoDate(apstrZaikoShimeDate, apintKessanDay, apintGatsudoFlg, apstrZaikoShimeKitenDay, apstrZaikoShimeEndDay)
    
    '(在庫締処理のみ)未来日チェック(在庫締の月度終了日≧システム日付の場合、"在庫締不可")
    If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
	    If( apstrZaikoShimeEndDay >= Format(Now(),"yyyy/mm/dd") )Then
	    	apintResultCode = P_CON_SHIME_NOT_EXECUTE
	    	Exit Function
	    End If
	End If
    
	'在庫締め処理と単価再計算処理の相互処理中チェック
	' (       在庫締処理中：単価再計算不可
	'   単価再計算処理中：在庫締め不可      )
    If Not afChkProcess_ZaikoShime_TankaAraigae() Then
    	apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    	Exit Function
	End If
    
    afChkZaikoShime = True
    
End Function


Function afInsertZaikoShimeKanri()
'************************************************************************
'*  関数名      : Function afInsertZaikoShimeKanri
'*  機能概要    : G_在庫締管理Fへのデータ登録(MARGE)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xRecCnt
    Dim xParameterList

    afInsertZaikoShimeKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
	xSql = xSql & "   [締年月]"
    xSql = xSql & " FROM [G_在庫締管理F] "
    xSql = xSql & " WHERE "
    xSql = xSql & "      [企業CD] = ? "
    xSql = xSql & "  AND [締年月] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrZaikoShimeDate, 7)          '締年月:Varchar(7)
    
    Select Case cfIsExistData_Param(xSql, xParameterList, "afInsertZaikoShimeKanri(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
		'-----INSERT---------
	     xParameterList.Clear()
	    'SQL文
	    xSql = ""
	    xSql = xSql & " INSERT INTO G_在庫締管理F "
		xSql = xSql & " (  [企業CD]"
		xSql = xSql & "  , [締年月]"
		If( apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME )Then
			xSql = xSql & "  , [処理回]"
			xSql = xSql & "  , [処理ｽﾃｰﾀｽ]"
			xSql = xSql & "  , [処理ﾒｯｾｰｼﾞ]"
		Else
			xSql = xSql & "  , [処理ｽﾃｰﾀｽ_単価洗替]"
			xSql = xSql & "  , [処理ﾒｯｾｰｼﾞ_単価洗替]"
		End If
		xSql = xSql & "  , [処理開始日]"
		xSql = xSql & "  , [処理終了日]"
		xSql = xSql & "  , [ﾕｰｻﾞID]"
		xSql = xSql & "  , [更新日付]"
		xSql = xSql & " ) "
		xSql = xSql & " VALUES "
		xSql = xSql & " (  ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
		xSql = xSql & "  , ? "
		Call xParameterList.AddVarchar(apstrZaikoShimeDate, 7)          '締年月:Varchar(7)
		
		If( apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME )Then
			xSql = xSql & "  , 1 "                                            '処理回
			xSql = xSql & "  , 1 "                                            '処理ｽﾃｰﾀｽ
			xSql = xSql & "  , ? "
			Call xParameterList.AddVarchar(apstrZaikoShimeDateMsg & "の在庫締処理を開始しました" , 200)  '処理ﾒｯｾｰｼﾞ:Varchar(200)
		Else
			xSql = xSql & "  , 1 "                                            '処理ｽﾃｰﾀｽ
			xSql = xSql & "  , ? "
			Call xParameterList.AddVarchar(apstrZaikoShimeDateMsg & "の評価単価再計算処理を開始しました" , 200)  '処理ﾒｯｾｰｼﾞ:Varchar(200)
		End If
		xSql = xSql & "  , ? "
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)           '処理開始日:Varchar(19)
		xSql = xSql & "  , '' "                                           '処理終了日
		xSql = xSql & "  , ? "
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)              'ﾕｰｻﾞID:Varchar(8)
		xSql = xSql & "  , ? "
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)          '更新日付:Varchar(19)
		xSql = xSql & " ) "
		'SQL実行
	    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afInsertZaikoShimeKanri(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    apintResultCode = G_CON_RESULT_CODE_NG
	        Exit Function
	    End If
    Case Else
        'SQL_SUCCESS
        '-----UPDATE---------
	     xParameterList.Clear()
	    'SQL文
	    xSql = ""
	    xSql = xSql & " UPDATE G_在庫締管理F SET "
		If( apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME )Then
			xSql = xSql & "    [処理回]     = [処理回] + 1 "
			xSql = xSql & "  , [処理ｽﾃｰﾀｽ]  = 1 "
			xSql = xSql & "  , [処理ﾒｯｾｰｼﾞ] = ? "
			Call xParameterList.AddVarchar(apstrZaikoShimeDateMsg & "の在庫締処理を開始しました" , 200)  '処理ﾒｯｾｰｼﾞ:Varchar(200)
			xSql = xSql & "  , [処理開始日] = ? "
			Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)          '処理開始日:Varchar(19)
			xSql = xSql & "  , [処理終了日] = '' "
		Else
			xSql = xSql & "    [処理ｽﾃｰﾀｽ_単価洗替]  = 1 "
			xSql = xSql & "  , [処理ﾒｯｾｰｼﾞ_単価洗替] = ? "
			Call xParameterList.AddVarchar(apstrZaikoShimeDateMsg & "の評価単価再計算処理を開始しました" , 200)  '処理ﾒｯｾｰｼﾞ:Varchar(200)
			xSql = xSql & "  , [処理開始日] = ? "
			Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)          '処理開始日:Varchar(19)
		End If
		xSql = xSql & "  ,     [ﾕｰｻﾞID] = ? "
		xSql = xSql & "  ,   [更新日付] = ?"
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)              'ﾕｰｻﾞID:Varchar(8)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)          '更新日付:Varchar(19)
		xSql = xSql & " FROM G_在庫締管理F "
		xSql = xSql & " WHERE 企業CD = ? "
		xSql = xSql & "   AND 締年月 = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
		Call xParameterList.AddVarchar(apstrZaikoShimeDate, 7)          '締年月:Varchar(7)
		'SQL実行
	    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afInsertZaikoShimeKanri(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    apintResultCode = G_CON_RESULT_CODE_NG
	        Exit Function
	    End If
    End Select
    
    
    Set xParameterList = Nothing
    
    afInsertZaikoShimeKanri = True
    
End Function


Function afDeleteTankaAraigaeTenpo()
'************************************************************************
'*  関数名      : Function afDeleteTankaAraigaeTenpo
'*  機能概要    : WG_単価洗替店舗のデータ削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteTankaAraigaeTenpo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WG_単価洗替店舗] "
    xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteTankaAraigaeTenpo(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteTankaAraigaeTenpo = True
End Function

Function afInsertTankaAraigaeTenpo()
'************************************************************************
'*  関数名      : Function afInsertTankaAraigaeTenpo
'*  機能概要    : WG_単価洗替店舗へのデータ登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    
    afInsertTankaAraigaeTenpo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WG_単価洗替店舗] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & ",TMP_店舗.[企業CD]"
    xSql = xSql & ",TMP_店舗.[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & " FROM ( " & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonKigyoCd, apintLogonTenpoCd, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrTenpoList, xParameterList)
    xSql = xSql & " ) TMP_店舗 "

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertTankaAraigaeTenpo = True

End Function


Function afStartUpEXE()
'************************************************************************
'*  関数名      : Function afStartUpEXE
'*  機能概要    : 在庫締/単価再計算の実行(バッチファイルの呼び出し)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
	Dim wshShell		'オブジェクト
	Dim xintModeParam   'バッチに渡す引数(在庫締めか単価再計算か)
	Dim xstrCommand		'VBに渡す引数 [企業CD(8),締年月(7),締日(2),月度フラグ(1),ユーザ(8)]
						'VBに渡す引数 [処理ﾌﾗｸﾞ(1),企業CD(8),締め開始年月日(7),締め最終年月日(2),sessionid(),作成日時(),ｻｰﾊﾞｰ名(),ユーザ(8)]
	
	afStartUpEXE = False
	
	If( apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME )Then
		xintModeParam = P_CON_BATCH_PARAMETER_ZAIKOSHIME
	Else
		xintModeParam = P_CON_BATCH_PARAMETER_TANKA_ARAIGAE
	End If

	xstrCommand = 				" """ & CStr(xintModeParam)           & """"		'処理ﾌﾗｸﾞ(1)
	xstrCommand = xstrCommand & " """ & CStr(aplngLogonKigyoCd)       & """"		'企業CD(8)
	xstrCommand = xstrCommand & " """ & CStr(apstrZaikoShimeDate)     & """"		'締年月(7)
	xstrCommand = xstrCommand & " """ & CStr(apstrZaikoShimeKitenDay) & """"		'締め開始年月日(10)
	xstrCommand = xstrCommand & " """ & CStr(apstrZaikoShimeEndDay)   & """"		'締め終了年月日(10)
	xstrCommand = xstrCommand & " """ & CStr(Session.SessionID)       & """"		'SESSIONID(20)
	xstrCommand = xstrCommand & " """ & CStr(apstrWorkCreateDate)     & """"		'作成日時(19)
	xstrCommand = xstrCommand & " """ & CStr(cfGetServerName())       & """"		'ｻｰﾊﾞｰ名(20)
	xstrCommand = xstrCommand & " """ & CStr(apstrLogonUserId)        		'ﾕｰｻﾞID(8)

	Call csOutputLogDebug("afStartUpEXE(kensakuLoad_meisai.asp)", "【xstrCommand】" & xstrCommand, apblnConst_DebugMode)
	
	Set wshShell = Server.CreateObject("WScript.Shell")

	''バッチが未製造のため、現時点ではコメントアウトとする
	wshShell.Run(SERVER_EXEPATH & "BATCH\TGP490\" & P_CON_EXECUTE_NAME & xstrCommand)

	Set wshShell = Nothing
	
	If err <> 0 Then
		apintResultCode = SQL_NG
		Exit Function
	End If
	
	afStartUpEXE = True

End Function


Function afGetZaikoShimeDataList()
'************************************************************************
'*  関数名      : Function afGetZaikoShimeDataList
'*  機能概要    : 在庫締/単価再計算状況表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
	afGetZaikoShimeDataList = False
    
    'G_在庫締管理F(前回実行結果の詳細)のデータ取得
    If Not afGetZaikoShimeKanriF() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	End If
	
	'１件以上ある前回実行結果で、ステータスがエラーだった場合、エラー詳細のデータを取得
	If( aplngZaikoShimeKanriCnt > 0 )Then
		If( CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS,0)) = P_CON_SHIME_STATUS_FAILUED )Then
			If Not afGetZaikoShimeErrorDetail() Then
				apintResultCode = G_CON_RESULT_CODE_NG
				Exit Function
			End If
		End If
	End If
	
	'WG_単価洗替店舗のデータ取得(単価再計算のときのみ)
	If apintShoriMode = P_CON_SHORI_MODE_TANKA_ARAIGAE Then
	    If Not afGetTankaAraigaeTenpo() Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Function
		End If
	End If
    
    afGetZaikoShimeDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************

	Call asCreateHtml_ShimeInfo()
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="intShoriMode"          value="<% cwStr(apintShoriMode) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub



Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
