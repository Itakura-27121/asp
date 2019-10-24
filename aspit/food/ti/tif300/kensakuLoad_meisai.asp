<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../tif300/include_ajax.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim objBASP
	Set objBASP = Server.CreateObject("BASP21")
    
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
    apintDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())

    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    
    apstrTenpoCdBfr             = apRequestDataMap.GetStr("intTenpo")
    apstrTenpoCdAft             = apRequestDataMap.GetStr("intTenpo2")
    apstrInputPassword          = apRequestDataMap.GetStr("txtPassword")
    
    apintReDisplayKbn           = apRequestDataMap.GetInt("intReDisplayKbn",0)
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)    
    apintRdoAreaSelect          = apRequestDataMap.GetInt("intRdoAreaSelect",0)
    
    apintResultCode = G_CON_RESULT_CODE_NG
    
    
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
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    ElseIf( apintPasswordUnMatchedFlg <> P_CON_MATCHED_PASSWORD )Then
        Response.Clear()
        Call asCreateHtml_MeisaiSearch_PasswordUnMatched()
    Else
        Response.Clear()
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 選択表示順⇒店舗CDへ
    '--------------------------------------------------------
    apstrTenpoCdBfr = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngLogonKigyoCd, apstrTenpoCdBfr, apblnConst_DebugMode)
    apstrTenpoCdAft = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngLogonKigyoCd, apstrTenpoCdAft, apblnConst_DebugMode)
    
    
    If apstrSourceId = "" Then
	    '--------------------------------------------------------
	    ' パスワードチェック
	    '--------------------------------------------------------
		If( Not afValidate_Matching_InputPassword() )Then
			Exit Sub
		End If
    
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    If apstrSourceId = "" Then
    	If(  aplngDataCount_Bfr = 0 )Then
            apintResultCode = P_CON_RESULT_CODE_NO_DATA_IKOUMOTO
        ElseIf( aplngDataCount_Aft = 0 )Then
            apintResultCode = P_CON_RESULT_CODE_NO_DATA_IKOUSAKI
        Else
        	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        End If
    Else
        apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End If
    
End Sub


Function afValidate_Matching_InputPassword()
'************************************************************************
'*  関数名      : Function afValidate_Matching_InputPassword
'*  機能概要    : パスワード一致チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xSysDate
    Dim xDate
    
    afValidate_Matching_InputPassword = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " ﾊﾟｽﾜｰﾄﾞ期限,更新日付"
    xSql = xSql & " FROM [M_ﾕｰｻﾞ権限]"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & "  AND  [ﾕｰｻﾞID] = ?"
    xSql = xSql & "  AND  [ﾊﾟｽﾜｰﾄﾞ] = ?"
    xSql = xSql & "  AND  [権限区分] = 0 "
    xSql = xSql & "  AND  [ﾊﾟｽﾜｰﾄﾞ区分] = 1 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrInputPassword, 16)      'ﾊﾟｽﾜｰﾄﾞ, varchar(16)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngPasswordCnt, aparrPasswordTbl, "afValidate_Matching_InputPassword(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        'ﾊﾟｽﾜｰﾄﾞ一致結果なし
        apintPasswordUnMatchedFlg = P_CON_UNMATCHED_PASSWORD
        Erase aparrRecordTbl_Bfr
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
	xSysDate = Format(now,"yyyy/mm/dd")
	xDate = DateDiff("d", xSysDate, format(dateadd("d",CDbl(aparrPasswordTbl(0,0)),left(CStr(aparrPasswordTbl(1,0)),10)),"yyyy/mm/dd"))
    
    If( xDate <= 0 )Then
    	'ﾊﾟｽﾜｰﾄﾞの有効期限切れ
        apintPasswordUnMatchedFlg = P_CON_YUKOKIGENGIRE_PASSWORD
        Exit Function
    End If
    
    apintPasswordUnMatchedFlg = P_CON_MATCHED_PASSWORD
    afValidate_Matching_InputPassword = True
    
End Function


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WI_顧客データ_移行元] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
	Call csMonitorLog("kensakuLoad_meisai.asp", "START")

	afInsertWork_MeisaiSearch = False
	
	Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_MeisaiSearch")
	
	'移行元データ明細
    If Not afInsertWork_MeisaiSearch_Bfr Then
    	Exit Function
    End If
    
	'移行先データ明細
    If Not afInsertWork_MeisaiSearch_Aft Then
    	Exit Function
    End If
    
	afInsertWork_MeisaiSearch = True
	
	Call csMonitorLog("kensakuLoad_meisai.asp", "END")
End Function



Function afInsertWork_MeisaiSearch_Bfr()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Bfr
'*  機能概要    : 検索結果をワークテーブルに登録(移行元データ/WI_顧客データ_移行元)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsertWork_MeisaiSearch_Bfr = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WI_顧客データ_移行元] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[地域CD]"
    xSql = xSql & ",[地域名称]"
    xSql = xSql & ",[件数]"
    xSql = xSql & ",[実施日時]"
    xSql = xSql & ",[移行先地域名称]"
    xSql = xSql & ",[購入ﾌﾗｸﾞ]"
    xSql = xSql & ",[ｸﾚｰﾑﾌﾗｸﾞ]"
    xSql = xSql & ",[備考ﾌﾗｸﾞ]"
    xSql = xSql & ",[備考2ﾌﾗｸﾞ]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ") "

    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
	xSql = xSql & "  , M_店舗住所.[企業CD]"
	xSql = xSql & "  , M_店舗住所.[店舗CD]"
	xSql = xSql & "  , [店舗名称]"
	xSql = xSql & "  , [M_店舗住所].[地域CD]"
	xSql = xSql & "  , [M_店舗住所].[地域名称]"
	xSql = xSql & "  , ISNULL(I_顧客_CNT.顧客数,0) AS [件数]"
	xSql = xSql & "  , ISNULL([実施日時],'') AS [実行日時]"
	xSql = xSql & "  , ISNULL([移行先住所].地域名称,'') as [移行先地域名称]"
	xSql = xSql & "  , ISNULL(I_顧客移行履歴_地域.[購入ﾌﾗｸﾞ],0)"
	xSql = xSql & "  , ISNULL(I_顧客移行履歴_地域.[ｸﾚｰﾑﾌﾗｸﾞ],0)"
	xSql = xSql & "  , ISNULL(I_顧客移行履歴_地域.[備考ﾌﾗｸﾞ],0)"
	xSql = xSql & "  , ISNULL(I_顧客移行履歴_地域.[備考2ﾌﾗｸﾞ],0)"
	xSql = xSql & "  , ROW_NUMBER() over (order by M_店舗住所.[地域CD],I_顧客移行履歴_地域.実施日時) as 行番号"
	xSql = xSql & " FROM M_店舗住所"
	xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD = M_店舗住所.企業CD AND M_店舗.店舗CD = M_店舗住所.店舗CD "
	xSql = xSql & "  LEFT JOIN ("
	xSql = xSql & "    SELECT"
	xSql = xSql & "      企業CD"
	xSql = xSql & "      , 店舗CD"
	xSql = xSql & "	  , 地域CD"
	xSql = xSql & "      , COUNT(*) AS 顧客数"
	xSql = xSql & "    FROM I_顧客"
	xSql = xSql & "    GROUP BY"
	xSql = xSql & "      企業CD"
	xSql = xSql & "      , 店舗CD"
	xSql = xSql & "	  , 地域CD"
	xSql = xSql & "  ) I_顧客_CNT"
	xSql = xSql & "    ON M_店舗住所.企業CD = I_顧客_CNT.企業CD"
	xSql = xSql & "	AND M_店舗住所.店舗CD = I_顧客_CNT.店舗CD"
	xSql = xSql & "	AND M_店舗住所.地域CD = I_顧客_CNT.地域CD"
	xSql = xSql & "  LEFT JOIN I_顧客移行履歴_地域"
	xSql = xSql & "    ON M_店舗住所.企業CD = I_顧客移行履歴_地域.企業CD"
	xSql = xSql & "	AND M_店舗住所.店舗CD = I_顧客移行履歴_地域.移行元店舗CD"
	xSql = xSql & "	AND M_店舗住所.地域CD = I_顧客移行履歴_地域.移行元地域CD"
	xSql = xSql & "  LEFT JOIN M_店舗住所 AS 移行先住所"
	xSql = xSql & "    ON I_顧客移行履歴_地域.企業CD  = 移行先住所.企業CD"
	xSql = xSql & "    AND I_顧客移行履歴_地域.移行先店舗CD = 移行先住所.店舗CD"
	xSql = xSql & "    AND I_顧客移行履歴_地域.移行先地域CD = 移行先住所.地域CD"
	xSql = xSql & " WHERE"
	xSql = xSql & "  M_店舗住所.企業CD = ?"
	xSql = xSql & "  AND M_店舗住所.店舗CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdBfr, 8, 0)       '店舗CD, numeric(8, 0)
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch_Bfr(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertWork_MeisaiSearch_Bfr = True
    
End Function


Function afInsertWork_MeisaiSearch_Aft()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Aft
'*  機能概要    : 検索結果をワークテーブルに登録(移行先データ/WI_顧客データ_移行先)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afInsertWork_MeisaiSearch_Aft = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WI_顧客データ_移行先] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[地域CD]"
    xSql = xSql & ",[地域名称]"
    xSql = xSql & ",[件数]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ") "

    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
	xSql = xSql & "  , [M_店舗住所].[企業CD]"
	xSql = xSql & "  , [M_店舗住所].[店舗CD]"
	xSql = xSql & "  , [店舗名称]"
	xSql = xSql & "  , [M_店舗住所].[地域CD]"
	xSql = xSql & "  , [M_店舗住所].[地域名称]"
	xSql = xSql & "  , ISNULL(I_顧客_CNT.顧客数,0) AS [件数]"
	xSql = xSql & "  , ROW_NUMBER() over (order by M_店舗住所.[地域CD]) as 行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "  M_店舗住所"
	xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD = M_店舗住所.企業CD AND M_店舗.店舗CD = M_店舗住所.店舗CD "
	xSql = xSql & "  LEFT JOIN ("
	xSql = xSql & "    SELECT"
	xSql = xSql & "      企業CD"
	xSql = xSql & "      , 店舗CD"
	xSql = xSql & "	  , 地域CD"
	xSql = xSql & "      , COUNT(*) AS 顧客数"
	xSql = xSql & "    FROM"
	xSql = xSql & "      I_顧客"
	xSql = xSql & "    GROUP BY"
	xSql = xSql & "      企業CD"
	xSql = xSql & "      , 店舗CD"
	xSql = xSql & "	  , 地域CD"
	xSql = xSql & "  ) I_顧客_CNT"
	xSql = xSql & "    ON M_店舗住所.企業CD = I_顧客_CNT.企業CD"
	xSql = xSql & "	AND M_店舗住所.店舗CD = I_顧客_CNT.店舗CD"
	xSql = xSql & "	AND M_店舗住所.地域CD = I_顧客_CNT.地域CD"
	xSql = xSql & " WHERE"
	xSql = xSql & "  [M_店舗住所].企業CD = ?"
	xSql = xSql & "  AND [M_店舗住所].店舗CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apstrTenpoCdAft, 8, 0)       '店舗CD, numeric(8, 0)
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch_Aft(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertWork_MeisaiSearch_Aft = True
    
End Function



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************

	afGetWorkDataList = False
	
	'レコード件数の初期化
	aplngRecordCnt_Bfr = 0
	aplngRecordCnt_Aft = 0
	
	'移行元データ取得
	If Not afGetWorkDataList_Aft() Then
		Exit Function
	End If
	
	'移行先データ取得
	If Not afGetWorkDataList_Bfr() Then
		Exit Function
	End If
    
    afGetWorkDataList = True
    
End Function


Function afGetWorkDataList_Bfr()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Bfr
'*  機能概要    : 明細表示用データを取得(移行元データ)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    
    afGetWorkDataList_Bfr = False
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    '-----------------------------------------
    '-------------移行元データ取得------------
    '-----------------------------------------
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WI_顧客データ_移行元] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList_Bfr(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount_Bfr = CLng(xTemp)
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[WI_顧客データ_移行元].[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[地域CD]"
    xSql = xSql & ",[地域名称]"
    xSql = xSql & ",[件数]"
    xSql = xSql & ",[実施日時]"
    xSql = xSql & ",[移行先地域名称]"
    xSql = xSql & ",[購入ﾌﾗｸﾞ]"
    xSql = xSql & ",[ｸﾚｰﾑﾌﾗｸﾞ]"
    xSql = xSql & ",[備考ﾌﾗｸﾞ]"
    xSql = xSql & ",[備考2ﾌﾗｸﾞ]"
    xSql = xSql & ",[行番号] "
    xSql = xSql & " FROM [WI_顧客データ_移行元] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt_Bfr, aparrRecordTbl_Bfr, "afGetWorkDataList_Bfr(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrRecordTbl_Bfr
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList_Bfr = True
    
End Function



Function afGetWorkDataList_Aft()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Aft
'*  機能概要    : 明細表示用データを取得(移行先データ)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xTemp
    
    afGetWorkDataList_Aft = False
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    '-----------------------------------------
    '-------------移行先データ取得------------
    '-----------------------------------------
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WI_顧客データ_移行先] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList_Aft(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngDataCount_Aft = CLng(xTemp)
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[地域CD]"
    xSql = xSql & ",[地域名称]"
    xSql = xSql & ",[件数]"
    xSql = xSql & ",[行番号] "
    xSql = xSql & " FROM [WI_顧客データ_移行先] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt_Aft, aparrRecordTbl_Aft, "afGetWorkDataList_Aft(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrRecordTbl_Aft
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList_Aft = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>

<table style="width:1140px" id="MainLayoutTable">
	<tr>
		<%' 移行元店舗タイトル '%>
		<td>
			<% Call asCreateHtml_MeisaiSearch_Top(P_CON_IKOUMOTO_DIV_SENNI) %>
		</td>
		
		<td></td>
		
		<%' 移行先店舗タイトル '%>
		<td>
			<% Call asCreateHtml_MeisaiSearch_Top(P_CON_IKOUSAKI_DIV_SENNI) %>
		</td>
	</tr>
	
	<tr>
		<%' 移行元 明細 '%>
		<td style="vertical-align:top;">
			<div id="divResult_MeisaiSearch_Bfr" style="width:700px; margin-top:30px;">
			<% Call asCreateHtml_MeisaiSearch_Result(P_CON_IKOUMOTO_DIV_SENNI) %>
			</div>
		</td>
		
		<%' 矢印（⇒）画像 '%>
		<td>
			<div style="float:left; margin:80px 30px 0px 30px;">
			<img class="img_center" src="<%= G_CON_IMG_ICON_ARROW_RIGHT_BIG%>">
			</div>
		</td>
		
		<%' 移行先 明細 '%>
		<td style="vertical-align:top;">
			<div id="divResult_MeisaiSearch_Aft" style="margin-top:30px;">
			<% Call asCreateHtml_MeisaiSearch_Result(P_CON_IKOUSAKI_DIV_SENNI) %>
			</div>
		</td>
	</tr>
	
	<tr>
		<%' 移行項目選択 '%>
		<td style="float:right;">
			<% Call asCreateHtml_MeisaiSearch_Bottom(P_CON_IKOUMOTO_DIV_SENNI) %>
		</td>
		
		<td></td>
		
		<%' 更新ボタン '%>
		<td  style="vertical-align:top">
			<% Call asCreateHtml_MeisaiSearch_Bottom(P_CON_IKOUSAKI_DIV_SENNI) %>
		</td>
	</tr>
</table>
<%
    Else
        'ページ遷移時
	    Call asCreateHtml_MeisaiSearch_Result(apintReDisplayKbn)
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result(Byval vShoriFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xlngRecordCnt       '画面表示データ件数
    Dim xlngDataCount       '総データ件数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Dim xstrIkouShoriMei    '"Bfr"or"Aft"を格納(移行元か移行先)
    
    '出力処理の判断
    If( vShoriFlg = P_CON_IKOUMOTO_DIV_SENNI )Then
    	xstrIkouShoriMei = "Bfr"
    	xlngRecordCnt = aplngRecordCnt_Bfr
    	xlngDataCount = aplngDataCount_Bfr
    Else
    	xstrIkouShoriMei = "Aft"
    	xlngRecordCnt = aplngRecordCnt_Aft
    	xlngDataCount = aplngDataCount_Aft
    End If
    
    ' 総ページ数
    xMaxPage = (xlngDataCount + apintDisplayCount - 1) \ apintDisplayCount

    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    
    If xlngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
	<table id="tblPageButtons_<% = xstrIkouShoriMei %>">
<% Else %>
	<table id="tblPageButtons_<% = xstrIkouShoriMei %>" style="margin-left:-27px">
<% End If %>
<tr>
    <% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
    <td width="135px">
    </td>
    <% End If %>
    <td width="45px">
        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch_<% = xstrIkouShoriMei %>" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch_<% = xstrIkouShoriMei %>" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="125px" class="cell_right" nowrap>
        <select id="intCurrentPage_<% = xstrIkouShoriMei %>" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
        <% If xlngRecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% = xMaxPage %>ページ
    </td>
    <td width="50px" class="cell_left" nowrap>
        （<% = xlngDataCount %>件）
    </td>
    <td width="45px">
        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch_<% = xstrIkouShoriMei %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch_<% = xstrIkouShoriMei %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
        <td width="140px" class="cell_right"></td>
    <% End If %>
</tr>
</table>

<% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
	<table class="tbl_radius tbl_shadow tbl_border" style="width:100%;">
<% Else %>
	<table class="tbl_radius tbl_shadow tbl_border"style="width:300px">
<% End If %>

<%
Call asCreateHtml_MeisaiSearch_TableHeader(vShoriFlg)
If xlngRecordCnt > 0 Then
    For xIdx = 0 To xlngRecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx,vShoriFlg)
    Next
End If
%>
</table>

<input type="hidden" id="hidCurrentPage_<%=xstrIkouShoriMei%>"  value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage_<%=xstrIkouShoriMei%>"            value="<% = xMaxPage %>" />
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="intReDisplayKbn" />
<input type="hidden" id="lngRecordCnt"          value="<% = xlngRecordCnt %>" />
<input type="hidden" id="intRdoAreaSelect" >
<input type="hidden" id="hidUpdateAndReSearchFlg" value="<% = CDbl(Request("hidUpdateAndReSearchFlg")) %>" >
<input type="hidden" id="hidUpdateAndReSearchMsg" value="<% = CStr(Request("hidUpdateAndReSearchMsg")) %>" >
<input type="hidden" id="hidUpdateTenpoMeiBfr" value="<% = objBASP.Base64(Trim(CStr(Request("hidUpdateTenpoMeiBfr"))), 5) %>" >
<input type="hidden" id="hidUpdateTenpoMeiAft" value="<% = objBASP.Base64(Trim(CStr(Request("hidUpdateTenpoMeiAft"))), 5) %>" >
<input type="hidden" id="hidUpdateAreaMeiBfr" value="<% = objBASP.Base64(Trim(CStr(Request("hidUpdateAreaMeiBfr"))), 5) %>" >
<input type="hidden" id="hidUpdateAreaMeiAft" value="<% = objBASP.Base64(Trim(CStr(Request("hidUpdateAreaMeiAft"))), 5) %>" >
<input type="hidden" id="hidUpdateKokyakuKensuBfr" value="<% = Request("hidUpdateKokyakuKensuBfr") %>" >

<% If( vShoriFlg = P_CON_IKOUSAKI_DIV_SENNI )Then %>
	<input type="hidden" id="hidFirstRdoId" value="rdoAreaSelect_<% = xstrIkouShoriMei & "_" &aparrRecordTbl_Aft(5,0) %>" />
	<input type="hidden" id="hidAreaSelect_Bfr" value="<% = CStr(Request("hidAreaSelect_Bfr")) %>" >
	<input type="hidden" id="hidAreaSelect_Aft" value="<% = cfIif(apintRdoAreaSelect<>0,apintRdoAreaSelect,"") %>">
<% Else %>
	<input type="hidden" id="hidFirstRdoId" value="rdoAreaSelect_<% = xstrIkouShoriMei & "_" &aparrRecordTbl_Bfr(5,0) %>" />
	<input type="hidden" id="hidAreaSelect_Bfr" value="<% = cfIif(apintRdoAreaSelect<>0,apintRdoAreaSelect,"") %>" >
	<input type="hidden" id="hidAreaSelect_Aft" value="<% = CStr(Request("hidAreaSelect_Aft")) %>">
<% End If %>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader(ByVal vShoriFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : ByVal vShoriFlg : 移行元(P_CON_IKOUMOTO_DIV_SENNI)or移行先(P_CON_IKOUSAKI_DIV_SENNI)
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
<colgroup>
    <col width="40px"><%'選択%>
    <col width="*"><%'対象地域%>
    <col width="70px"><%'件数%>
	<% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
    <col width="130px"><%'実施日時%>
    <col width="*"><%'移行先地域%>
    <col width="30px"><%'購入%>
    <col width="35px"><%'クレーム%>
    <col width="30px"><%'備考%>
    <col width="30px"><%'備考2%>
    <% End If %>
</colgroup>
<tr>
	<% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
    <td class="cell_header cell_center" colspan="3">移行元地域</td>
    <td class="cell_header cell_center" colspan="6">移行履歴</td>
    <% Else %>
    <td class="cell_header cell_center" colspan="3">移行先地域</td>
    <% End If %>
</tr>
<tr>
    <td class="cell_header cell_center" nowrap>選択</td>
    <td class="cell_header cell_center" nowrap>対象地域</td>
    <td class="cell_header cell_center" nowrap>件数</td>
    <% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
    <td class="cell_header cell_center" nowrap>実施日時</td>
    <td class="cell_header cell_center" nowrap>移行先地域</td>
    <td class="cell_header cell_center" nowrap>購入</td>
    <td class="cell_header cell_center" nowrap>ｸﾚｰﾑ</td>
    <td class="cell_header cell_center" nowrap>備考</td>
    <td class="cell_header cell_center" nowrap>備考2</td>
    <% End If %>
</tr>
<%
End Sub



Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx , ByVal vShoriFlg )
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*              : ByVal vShoriFlg : 移行元(P_CON_IKOUMOTO_DIV_SENNI)or移行先(P_CON_IKOUSAKI_DIV_SENNI)
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Const IDX_KIGYO_CODE         = 2
    Const IDX_TENPO_CODE         = 3
    Const IDX_TENPO_MEI          = 4
    Const IDX_AREA_CODE          = 5
    Const IDX_AREA_MEI           = 6
    Const IDX_KOKYAKU_KENSU      = 7
    Const IDX_JISSHI_NICHIJI     = 8
    Const IDX_AREA_MEI_IKOUSAKI  = 9
    Const IDX_FLG_KOUNYU         = 10
    Const IDX_FLG_CLAIM          = 11
    Const IDX_FLG_BIKOU          = 12
    Const IDX_FLG_BIKOU2         = 13
    Const IDX_ROW_NUMBER         = 14

    'RowSpanの計算
    Dim xAreaMeiOutputFlg
    Dim xAreaMeiRowSpan
    
	xAreaMeiOutputFlg = 0
	xAreaMeiRowSpan = 1
	
	'移行前地域出力のときのみ
	If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then
		If( vIdx = 0 )Then
			'1行目であれば、無条件にラジオボタン・地域名出力
			xAreaMeiOutputFlg = 1
			xAreaMeiRowSpan =  afCalcRowspan(vIdx)
	    Else
	    	If( CDbl(aparrRecordTbl_Bfr(IDX_AREA_CODE,vIdx-1)) <> CDbl(aparrRecordTbl_Bfr(IDX_AREA_CODE,vIdx)) )Then
				xAreaMeiOutputFlg = 1
				xAreaMeiRowSpan =  afCalcRowspan(vIdx)
			End If
		End If
	End If
	
    
%>
<tr>
	<% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
		<% If( xAreaMeiOutputFlg = 1 )Then %>
        <td class="cell_field cell_center" rowspan="<% = xAreaMeiRowSpan %>">
                <input type="radio" id="rdoAreaSelect_Bfr_<% = cfHtmlEncode(aparrRecordTbl_Bfr(IDX_AREA_CODE, vIdx)) %>" name="rdoAreaSelect_Bfr" <% = cfCompareToChecked(apintRdoAreaSelect, aparrRecordTbl_Bfr(IDX_AREA_CODE, vIdx)) %>
                onClick="afClick_rdoAreaSelect(<%=P_CON_IKOUMOTO_DIV_SENNI%>,<%=aparrRecordTbl_Bfr(IDX_AREA_CODE, vIdx)%>,'<%=aparrRecordTbl_Bfr(IDX_TENPO_MEI, vIdx)%>','<%=aparrRecordTbl_Bfr(IDX_AREA_MEI, vIdx)%>','<%=aparrRecordTbl_Bfr(IDX_KOKYAKU_KENSU, vIdx)%>')" />
        </td>
        <td class="cell_field cell_left"  rowspan="<% = xAreaMeiRowSpan %>">
            <label for="rdoAreaSelect_Bfr_<% = cfHtmlEncode(aparrRecordTbl_Bfr(IDX_AREA_CODE, vIdx)) %>" style="line-height:15px"><% = cfHtmlEncode(aparrRecordTbl_Bfr(IDX_AREA_MEI, vIdx)) %></label>
        </td>
        <td class="cell_field cell_right"  rowspan="<% = xAreaMeiRowSpan %>">
            <% = cfHtmlEncode(aparrRecordTbl_Bfr(IDX_KOKYAKU_KENSU, vIdx)) %>
        </td>
        <% End If %>
    <% Else %>
        <td class="cell_field cell_center">
            <input type="radio" id="rdoAreaSelect_Aft_<% = cfHtmlEncode(aparrRecordTbl_Aft(IDX_AREA_CODE, vIdx)) %>" name="rdoAreaSelect_Aft" <% = cfCompareToChecked(apintRdoAreaSelect, aparrRecordTbl_Aft(IDX_AREA_CODE, vIdx)) %>
            onClick="afClick_rdoAreaSelect(<%=P_CON_IKOUSAKI_DIV_SENNI%>,<%=aparrRecordTbl_Aft(IDX_AREA_CODE, vIdx)%>,'<%=aparrRecordTbl_Aft(IDX_TENPO_MEI, vIdx)%>','<%=aparrRecordTbl_Aft(IDX_AREA_MEI, vIdx)%>','<%=aparrRecordTbl_Aft(IDX_KOKYAKU_KENSU, vIdx)%>')" />
        </td>
        <td class="cell_field cell_left">
            <label for="rdoAreaSelect_Aft_<% = cfHtmlEncode(aparrRecordTbl_Aft(IDX_AREA_CODE, vIdx)) %>"><% = cfHtmlEncode(aparrRecordTbl_Aft(IDX_AREA_MEI, vIdx)) %></label>
        </td>
        <td class="cell_field cell_right">
            <% = cfHtmlEncode(aparrRecordTbl_Aft(IDX_KOKYAKU_KENSU, vIdx)) %>
        </td>
    <% End If %>
    <% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
	    <td class="cell_field cell_center" nowrap>
	        <% = cfHtmlEncode(aparrRecordTbl_Bfr(IDX_JISSHI_NICHIJI, vIdx)) %>
	    </td>
	    <td class="cell_field cell_left">
	        <% = cfHtmlEncode(aparrRecordTbl_Bfr(IDX_AREA_MEI_IKOUSAKI, vIdx)) %>
	    </td>
	    <td class="cell_field cell_center">
	        <% = cfHtmlEncode(cfIIF(CStr(aparrRecordTbl_Bfr(IDX_FLG_KOUNYU, vIdx)) = "1","○","")) %>
	    </td>
	    <td class="cell_field cell_center">
	        <% = cfHtmlEncode(cfIIF(CStr(aparrRecordTbl_Bfr(IDX_FLG_CLAIM, vIdx)) = "1","○","")) %>
	    </td>
	    <td class="cell_field cell_center">
	        <% = cfHtmlEncode(cfIIF(CStr(aparrRecordTbl_Bfr(IDX_FLG_BIKOU, vIdx)) = "1","○","")) %>
	    </td>
	    <td class="cell_field cell_center">
	        <% = cfHtmlEncode(cfIIF(CStr(aparrRecordTbl_Bfr(IDX_FLG_BIKOU2, vIdx)) = "1","○","")) %>
	    </td>
    <% End If %>
</tr>
<%
End Sub


Function afCalcRowspan(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub afCalcRowspan()
'*  機能概要    : 渡されたindex以降同じ地域CDの行のRowSpanを計算し、返す
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
	Const IDX_AREA_CODE          = 5
	Dim xIdx
	
	xIdx = vIdx
	afCalcRowspan = 1
	Do while( xIdx+1 < aplngRecordCnt_Bfr )
		If( CDbl(aparrRecordTbl_Bfr(IDX_AREA_CODE,xIdx)) <> CDbl(aparrRecordTbl_Bfr(IDX_AREA_CODE,xIdx+1)) )Then
			Exit Do
		End If
		afCalcRowspan = afCalcRowspan + 1
		xIdx = xIdx + 1
	Loop
End Function




Sub asCreateHtml_MeisaiSearch_Bottom(ByVal vShoriFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLの末尾部分を出力する（移行項目選択テーブルと更新ボタン）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
	<% If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then %>
		<table class="tbl_radius tbl_shadow" style="margin-top:20px">
			<tr>
				<td class="cell_header cell_center" colspan="2">移行項目選択</td>
			</tr>
			<tr>
				<td class="cell_field cell_left">
					<input type="checkbox" id="chkKounyuFlg" checked/><span style="vertical-align:middle;">　<label for="chkKounyuFlg">最新購入日、購入回数</label></span>
				</td>
			</tr>
			<tr>
				<td class="cell_field cell_left">
					<input type="checkbox" id="chkClaimFlg"  checked/><span style="vertical-align:middle;">　<label for="chkClaimFlg">最新クレーム日、クレーム回数</label></span>
				</td>
			</tr>
			<tr>
				<td class="cell_field cell_left">
					<input type="checkbox"  id="chkBikouFlg" checked/><span style="vertical-align:middle;">　<label for="chkBikouFlg">備考</label></span>
				</td>
			</tr>
			<tr>
				<td class="cell_field cell_left">
					<input type="checkbox" id="chkBikou2Flg" checked/><span style="vertical-align:middle;">　<label for="chkBikou2Flg">備考２</label></span>
				</td>
			</tr>
		</table>
	<% Else %>
		<div style="margin:16px 5px 0px 0px; ">
		<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgSubUpdate" name="imgSubUpdate" alt="更新" class="img_right img_button">
		</div>
	<% End If %>

<%
End Sub


Sub asCreateHtml_MeisaiSearch_Top(ByVal vShoriFlg)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Top()
'*  機能概要    : 検索処理結果HTMLの上部部分を出力する（移行元店舗名・移行先店舗名）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
Dim xTitle
Dim xName

	If( vShoriFlg <> P_CON_IKOUSAKI_DIV_SENNI )Then
		xTitle = "移行元店舗"
		xName  = aparrRecordTbl_Bfr(P_CON_COL_TENPO_MEI,0)
	Else
		xTitle = "移行先店舗"
		xName  = aparrRecordTbl_Aft(P_CON_COL_TENPO_MEI,0)
	End If 
%>
<table class="tbl_radius tbl_shadow">
	<tr>
		<td class="cell_header cell_center" width="220px"><% = xTitle %></td>
	</tr>
	<tr>
		<td class="cell_field cell_left">
			<% = xName %>
		</td>
	</tr>
</table>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%  
End Sub


Sub asCreateHtml_MeisaiSearch_PasswordUnMatched()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_PasswordUnMatched()
'*  機能概要    : ﾊﾟｽﾜｰﾄﾞ不一致時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintPasswordUnMatchedFlg %>" />
<%
End Sub
%>