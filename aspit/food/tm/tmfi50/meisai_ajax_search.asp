<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfi50/const.asp"-->
<!--#INCLUDE FILE="../tmfi50/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
    Dim apstrKitenDay           '基点日
    Dim apTenpoMeisho           '店舗名称
    Dim apKijunNissu            '基準日数
    Dim apKijunUriageKingaku    '基準売上金額
    Dim apTenpoCd               '店舗CD
	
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
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrKitenDay				= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apTenpoMeisho               = apRequestDataMap.GetStr("idTenpoMeisho")
	
	aplngSelTenpoCd			    = apRequestDataMap.GetLng("idTenpoSelector", 0)
	apstrSelHacchuBunrui		= apRequestDataMap.GetStr("idHacchuBunruiSelector")
	aplngSelDaiBunrui			= apRequestDataMap.GetLng("idDaiBunruiSelector", 0)

	
	apstrCodeFrom		        = apRequestDataMap.GetStr("strCodeFrom")
	apstrCodeTo		            = apRequestDataMap.GetStr("strCodeTo")
	apintCodeMethod	            = apRequestDataMap.GetInt("intShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrName			        = apRequestDataMap.GetStr("strShokuzaiMeisho")
	apintSettei	                = apRequestDataMap.GetInt("rdoSettei", G_CON_SHITEI_METHOD_VALUE)
	
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apstrShiiresakiCd			= apRequestDataMap.GetLng("idShiiresakiSelector", 0)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")

	apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
	
	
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
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_MeisaiSearch()
    Case Else
	    Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
    End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	
    If Cstr(Session("Wk_ComType")) = CON_HONBU Then
        '選択店舗表示順から店舗CDを取得する
        apTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngSelTenpoCd, apblnConst_DebugMode)
    Else
        'セッションの店舗CDを使用
        apTenpoCd = CInt(Session("Wk_BrcCd"))

        '店舗名称を取得
	    If Not afGetTenpoMeisho() Then
		    Exit Sub
	    End If
    End If
	
	If apstrSourceId = "" Then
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
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 画面指定に応じてワークテーブルの行番号を更新
	'--------------------------------------------------------
	If apstrSourceId = "" Then
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' M_発注支援基本設定を取得
	'--------------------------------------------------------
	If apstrSourceId = "" Then
	    If Not afGetM_HattyuShienKihonSettei() Then
		    Exit Sub
	    End If
	Else
        apKijunNissu = apRequestDataMap.GetStr("KijunNissu")
        apKijunUriageKingaku = apRequestDataMap.GetStr("KijunUriageKingaku")
	End If

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If

	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub

Function afGetTenpoMeisho()
'************************************************************************
'*  関数名      : Function afGetTenpoMeisho
'*  機能概要    : 店舗名称を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetTenpoMeisho = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_店舗.店舗名称  "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = ? "
    xSql = xSql & "    AND M_店舗.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		    '店舗CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetTenpoMeisho(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apTenpoMeisho = xarrRecordTbl(0, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetTenpoMeisho = True
	
End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WM_食材管理設定2014] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    '共通SQL関数用
    Dim xObjArgument
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_食材管理設定2014] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",[単価単位]"
	xSql = xSql & ",[発注入数]"
	xSql = xSql & ",[発注単位]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
    
    xSql = xSql & ",[WK_食材一覧].[企業CD]"
	xSql = xSql & ",[WK_食材一覧].[店舗CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材名称]"
	xSql = xSql & ",[WK_食材一覧].[規格]"
	
	xSql = xSql & ",ISNULL(M_食材管理設定.発注支援計算方法,9)"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量,0)"
  
	xSql = xSql & ",TEMP_単価単位.単位名称 AS 単価単位名称"
	xSql = xSql & ",[WK_食材一覧].[発注入数]"
	xSql = xSql & ",TEMP_発注単位.単位名称 AS 発注単位名称"
	
	xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_単価単位 "
    xSql = xSql & "        ON WK_食材一覧.単価単位 = TEMP_単価単位.単位CD "
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_発注単位 "
    xSql = xSql & "        ON WK_食材一覧.発注単位 = TEMP_発注単位.単位CD "
	xSql = xSql & "    LEFT JOIN M_食材管理設定"
	xSql = xSql & "        ON WK_食材一覧.企業CD = M_食材管理設定.企業CD"
	xSql = xSql & "        AND WK_食材一覧.店舗CD = M_食材管理設定.店舗CD"
	xSql = xSql & "        AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD"
	xSql = xSql & "        AND M_食材管理設定.業態CD = 0"

    '発注分類CD(業態CD4桁+店舗CD4桁+発注分類CD4桁)
    If apstrSelHacchuBunrui <> "0" Then
        Dim xIntSelHacchuBunruiGyotaiCode   '選択した発注分類の業態CD
        Dim xIntSelHacchuBunruiTenpoCode    '選択した発注分類の店舗CD
        Dim xIntSelHacchuBunruiCode         '選択した発注分類の発注分類CD
        xIntSelHacchuBunruiGyotaiCode = Cint(Left(apstrSelHacchuBunrui,4))
        xIntSelHacchuBunruiTenpoCode = Cint(Mid(apstrSelHacchuBunrui,5,4))
        xIntSelHacchuBunruiCode = Cint(Right(apstrSelHacchuBunrui,4))

        If xIntSelHacchuBunruiTenpoCode <> 0 Then
            '発注分類(店舗発注分類)
            xSql = xSql & "    INNER JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_食材一覧.企業CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = WK_食材一覧.店舗CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材一覧.企業食材CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
            Call xParameterList.AddNumeric(xIntSelHacchuBunruiCode, 4, 0)                      '発注分類CD
        ElseIf xIntSelHacchuBunruiGyotaiCode <> 0 Then
            '発注分類(業態発注分類)
            xSql = xSql & "    INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ  "
            xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_食材一覧.企業CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = (  "
            xSql = xSql & "            SELECT "
            xSql = xSql & "                  M_店舗.業態CD  "
            xSql = xSql & "            FROM "
            xSql = xSql & "                M_店舗  "
            xSql = xSql & "            WHERE "
            xSql = xSql & "                M_店舗.企業CD = WK_食材一覧.企業CD  "
            xSql = xSql & "                AND M_店舗.店舗CD = WK_食材一覧.店舗CD "
            xSql = xSql & "        )  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材一覧.企業食材CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
            Call xParameterList.AddNumeric(xIntSelHacchuBunruiCode, 4, 0)                      '発注分類CD
        End If
    End If

	xSql = xSql & "     WHERE [WK_食材一覧].[企業CD] = ? "
	xSql = xSql & "     AND   [WK_食材一覧].[店舗CD] = ? "
	xSql = xSql & "     AND   [WK_食材一覧].[開始日] <= CONVERT(VARCHAR,GETDATE(),111) "
	xSql = xSql & "     AND   [WK_食材一覧].[終了日] > CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "     AND   WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111) "
    xSql = xSql & "     AND   WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111) "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	            '企業CD
    Call xParameterList.AddNumeric(apTenpoCd, 4, 0)	                    '店舗CD

    '仕入先CD
    If apstrShiiresakiCd <> 0 Then
        xSql = xSql & "    AND WK_食材一覧.仕入先CD = ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCd, 8, 0)                                  '仕入先CD
    End If

    '大分類CD
    If aplngSelDaiBunrui <> 0 Then
        xSql = xSql & "    AND WK_食材一覧.大分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelDaiBunrui, 4, 0)                                  '大分類CD
    End If

    '企業食材CD
    Select Case CInt(apintCodeMethod)
    Case G_CON_SHITEI_METHOD_VALUE  '値指定
        If apstrCodeFrom <> "" Then
            xSql = xSql & "    AND WK_食材一覧.企業食材CD = ? "
            Call xParameterList.AddVarchar(apstrCodeFrom,13)                        '企業食材CD_From
        End If
    Case G_CON_SHITEI_METHOD_RANGE  '範囲指定
        If apstrCodeFrom <> "" And apstrCodeTo = "" Then
            'Fromのみ指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD >= ? "
            Call xParameterList.AddVarchar(apstrCodeFrom ,13)                       '企業食材CD_From
        ElseIf apstrCodeFrom = "" And apstrCodeTo <> "" Then
            'Toのみ指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD <= ? "
            Call xParameterList.AddVarchar(apstrCodeTo   ,13)                       '企業食材CD_To
        ElseIf apstrCodeFrom <> "" And apstrCodeTo <> "" Then
            'From,To指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD BETWEEN ? AND ? "
            Call xParameterList.AddVarchar(apstrCodeFrom ,13)                       '企業食材CD_From
            Call xParameterList.AddVarchar(apstrCodeTo   ,13)                       '企業食材CD_To
        End If
    End Select

    '食材名称
    If apstrName <> "" Then
        xSql = xSql & "    AND (WK_食材一覧.企業食材名称 LIKE ? OR WK_食材一覧.企業食材ｶﾅ名称 LIKE ? ) "
        Call xParameterList.AddVarchar("%" & apstrName & "%", 52)                     '企業食材名称
        Call xParameterList.AddVarchar("%" & cfConvertToHanKana(apstrName) & "%", 52) '企業食材名称(ひらがな・カタカナを半角カタカナに変換)
    End If

    '設定
    Select Case apintSettei
    Case 1 '設定済
	    xSql = xSql & " AND M_食材管理設定.発注支援計算方法 IN (1,2,5)"
    Case 2 '未設定
	    xSql = xSql & " AND (M_食材管理設定.発注支援計算方法 IS NULL OR M_食材管理設定.発注支援計算方法 IN (0,9))"
    Case 3 '全件
    End Select
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
    Set xObjArgument = Nothing
 	
	afInsertWork_MeisaiSearch = True
	
End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_ajax_search.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
    Dim xstrShokuzaiCd
	Dim xlngTeiryo
    Dim xintKubun

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False

	xstrShokuzaiCd  = apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xintKubun		= apRequestDataMap.GetInt("intShienKubun_" & vIdx, 0)
	xlngTeiryo		= apRequestDataMap.GetLng("lngTeiryo_" & vIdx, 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"

	xSql = xSql & "[発注支援計算方法] = ?"
	Call xParameterList.AddNumeric(xintKubun, 1, 0)	            '発注支援計算方法, numeric(1, 0)
	xSql = xSql & ",[発注定量] = ?"
	Call xParameterList.AddNumeric(xlngTeiryo, 7, 0)	        '発注定量, numeric(7, 0)

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		        '店舗CD, numeric(4, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)		    '企業食材CD, varchar(13)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [行番号] = 0"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WM_食材管理設定2014].[SESSIONID]"
	xSql = xSql & ",[WM_食材管理設定2014].[作成日時]"
	xSql = xSql & ",[WM_食材管理設定2014].[企業CD]"
	xSql = xSql & ",[WM_食材管理設定2014].[店舗CD]"
	xSql = xSql & ",[WM_食材管理設定2014].[企業食材CD]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " [WM_食材管理設定2014].[企業CD],[WM_食材管理設定2014].[店舗CD],[WM_食材管理設定2014].[企業食材CD]"
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WM_食材管理設定2014]"
	xSql = xSql & " WHERE [WM_食材管理設定2014].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_食材管理設定2014].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_食材管理設定2014].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WM_食材管理設定2014].[作成日時]"
	xSql = xSql & " AND TMP.[企業CD] = [WM_食材管理設定2014].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [WM_食材管理設定2014].[店舗CD]"
	xSql = xSql & " AND TMP.[企業食材CD] = [WM_食材管理設定2014].[企業食材CD]"
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function

Function afGetM_HattyuShienKihonSettei()
'************************************************************************
'*  関数名      : Function afGetM_HattyuShienKihonSettei
'*  機能概要    : M_発注支援基本設定を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetM_HattyuShienKihonSettei = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      TOP 1 *  "
    xSql = xSql & "FROM "
    xSql = xSql & "    (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "            , 0 AS 優先順位  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
	xSql = xSql & "            AND M_発注支援基本設定.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
	Call xParameterList.AddNumeric(apTenpoCd, 4, 0)		    '店舗CD
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "            , 1 AS 優先順位  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	xSql = xSql & "            AND M_発注支援基本設定.店舗CD = 0 "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              7 "
    xSql = xSql & "            , NULL "
    xSql = xSql & "            , 2 AS 優先順位 "
    xSql = xSql & "    ) AS TEMP  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    優先順位 "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_HattyuShienKihonSettei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apKijunNissu = xarrRecordTbl(0, 0)
        apKijunUriageKingaku = xarrRecordTbl(1, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetM_HattyuShienKihonSettei = True
	
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"			'0
	xSql = xSql & ",[企業食材名称]"			'1
	xSql = xSql & ",[規格]"			        '2
	xSql = xSql & ",[発注支援計算方法]"		'3
	xSql = xSql & ",[発注定量]"			    '4
	xSql = xSql & ",[単価単位]"	            '5
	xSql = xSql & ",[発注入数]"	            '6
	xSql = xSql & ",[発注単位]"	            '7
	xSql = xSql & ",[店舗CD]"	            '8
	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)	'行番号, numeric(4, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)		'行番号, numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function

Function afFormatDecimal(ByVal vcurRate, ByVal vintDec)
'************************************************************************
'*  関数名      : Function afFormatDecimal()
'*  機能概要    : 小数桁数指定のフォーマット処理
'*  引数        : ByVal vcurRate : 率
'*              : ByVal vintDec  : 小数部桁数
'*  戻り値      : 率のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
    If IsNull(vcurRate) or (vcurRate = "") Then
        afFormatDecimal = ""
    Else
        afFormatDecimal = FormatNumber(vcurRate, vintDec, -1, 0, 0)
    End If
	
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	
    Dim xJokenSettei                '設定
    Dim xShiiresakiMeisho           '仕入先名称
    Dim xHattyuBunruiMeisho         '発注分類名称
    Dim xDaiBunruiMeisho            '大分類名称
    Dim xJokenShokuzaiShiborikomi   '食材絞込み
    
    Select Case apintSettei
    Case 1
        xJokenSettei = "設定済"
    Case 2
        xJokenSettei = "未設定"
    Case 3
        xJokenSettei = "全件"
    End Select

    xShiiresakiMeisho = apRequestDataMap.GetStr("idShiiresakiMeisho")
    xHattyuBunruiMeisho = apRequestDataMap.GetStr("idHattyuBunruiMeisho")
    xDaiBunruiMeisho = apRequestDataMap.GetStr("idDaiBunruiMeisho")
    

    xJokenShokuzaiShiborikomi=""
    '仕入先
    If xShiiresakiMeisho <> "選択無し" Then
        xJokenShokuzaiShiborikomi = "<nobr>仕入先(" & xShiiresakiMeisho & ")</nobr><br>"
    End If
    '発注分類
    If xHattyuBunruiMeisho <> "選択無し" Then
        xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>発注分類(" & xHattyuBunruiMeisho & ")</nobr><br>"
    End If
    '大分類
    If xDaiBunruiMeisho <> "選択無し" Then
        xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>大分類(" & xDaiBunruiMeisho & ")</nobr><br>"
    End If
    '企業食材CD
    Select Case CInt(apintCodeMethod)
    Case G_CON_SHITEI_METHOD_VALUE  '値指定
        If apstrCodeFrom <> "" Then
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>食材CD(" & apstrCodeFrom & ")</nobr><br>"
        End If
    Case G_CON_SHITEI_METHOD_RANGE  '範囲指定
        If apstrCodeFrom <> "" And apstrCodeTo = "" Then
            'Fromのみ指定の場合
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>食材CD(" & apstrCodeFrom & "～)</nobr><br>"
        ElseIf apstrCodeFrom = "" And apstrCodeTo <> "" Then
            'Toのみ指定の場合
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>食材CD(～" & apstrCodeTo & ")</nobr><br>"
        ElseIf apstrCodeFrom <> "" And apstrCodeTo <> "" Then
            'From,To指定の場合
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>食材CD(" & apstrCodeFrom & "～" & apstrCodeTo & ")</nobr><br>"
        End If
    End Select
    '食材名称
    If apstrName <> "" Then
        xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>食材名称(" & apstrName & ")</nobr><br>"
    End If

	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td colspan="9">
			<div class="divKensakuJyoken" style="margin : 5px;">
				<table>
				<colgroup>
					<col width="150px">
					<col width="*">
					<col width="150px">
					<col width="80px">
					<col width="*">
					<col width="150px">
				</colgroup>
				<tr>
					<td>店舗名称</td>
					<td>：</td>
					<td><nobr><%=apTenpoMeisho%></nobr>
					</td>
					<% If (xJokenShokuzaiShiborikomi <> "") Then %>
					    <td rowspan=3 class="cell_right">食材絞込み</td>
					    <td rowspan=3>：</td>
					    <td rowspan=3 ><% = xJokenShokuzaiShiborikomi %></td>
					<% End If %>
				</tr>
				<tr>
					<td>設定</td>
					<td>：</td>
					<td><% = xJokenSettei %></td>
				</tr>
				<tr>
					<td>定量マスタ設定売上金額</td>
					<td>：</td>
					<td>
                        <input type="text" id="idKijunUriageKingaku" class="txtNum8" maxlength="8" value="<% = apKijunUriageKingaku %>" /> 円/
                            <span><%=apKijunNissu%></span>日
                    </td>
				</tr>				
				</table>
			</div>
		</td>
	</tr>
	<tr>
		<td width="90px">

		</td>
		<td width="90px">

		</td>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="idTenpoSelector"		value="<% = aplngSelTenpoCd %>" />

<%'検索条件表示用%>
<input type="hidden" id="idTenpoMeisho"         value="<% = apTenpoMeisho%>" />
<input type="hidden" id="rdoSettei"		        value="<% = apintSettei %>" />
<input type="hidden" id="idShiiresakiMeisho"    value="<% = xShiiresakiMeisho%>" />
<input type="hidden" id="idHattyuBunruiMeisho"  value="<% = xHattyuBunruiMeisho%>" />
<input type="hidden" id="idDaiBunruiMeisho"     value="<% = xDaiBunruiMeisho%>" />
<input type="hidden" id="intShiteiMethod"		value="<% = apintCodeMethod %>" />
<input type="hidden" id="strCodeFrom"		    value="<% = apstrCodeFrom %>" />
<input type="hidden" id="strCodeTo"		        value="<% = apstrCodeTo %>" />
<input type="hidden" id="strShokuzaiMeisho"		value="<% = apstrName %>" />

<%'更新用%>
<input type="hidden" id="idTenpoCd"		        value="<% = aparrRecordTbl(8, 0) %>" />
<input type="hidden" id="idKijunNissu"		    value="<% = apKijunNissu %>" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
<colgroup>
	<col width="100px"><%'食材コード%>
	<col width="310px"><%'食材名称%>
	<col width="140px"><%'規格%>
	<col width="130px"><%'発注支援方式%>
	<col width="110px"><%'○日あたりの定量数%>
	<col width="70px"><%'発注単位%>
	<col width="70px"><%'発注入数%>
	<col width="70px"><%'単価単位%>
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap>食材コード</td>
	<td class="cell_header cell_center" nowrap>食材名称</td>
	<td class="cell_header cell_center" nowrap>規格</td>
	<td class="cell_header cell_center" nowrap>発注支援方式</td>
	<td class="cell_header cell_center" nowrap><%=apKijunNissu%>日あたりの定量数</td>
	<td class="cell_header cell_center" nowrap>発注単位</td>
	<td class="cell_header cell_center" nowrap>発注入数</td>
	<td class="cell_header cell_center" nowrap>単価単位</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	Const IDX_SHOKUZAI_CODE			= 0
	Const IDX_SHOKUZAI_NAME			= 1
	Const IDX_KIKAKU			    = 2
	Const IDX_SHIEN_KUBUN			= 3
	Const IDX_TEIRYO			    = 4
	Const IDX_TANKATANI		        = 5
	Const IDX_HACCHU_IRISU			= 6
	Const IDX_HACCHU_TANI			= 7

	Dim xKubun  '発注支援方式
	xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, vIdx))

    Dim xTeiryoSuClass      '定量数クラス
    Dim xTeiryoSuDisabled   '定量数Disabled
    Dim xTeiryoSuValue      '定量数値
    Select Case xKubun
    Case 1,5 '定量(固定)、定量(売上連動)の場合
        xTeiryoSuClass = ""
        xTeiryoSuDisabled = ""
        xTeiryoSuValue = aparrRecordTbl(IDX_TEIRYO, vIdx)
    Case Else
        '定量以外は定量数は無効にする
        xTeiryoSuClass = "txtDisabled"
        xTeiryoSuDisabled = "disabled"
        xTeiryoSuValue = ""
    End Select
%>
<tr>
    <!-- 食材コード -->
	<td class="cell_field cell_left" nowrap>
		<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>
		<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
	</td>
	<!-- 食材名称 -->
	<td class="cell_field cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>
	</td>
	<!-- 規格 -->
	<td class="cell_field cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_KIKAKU, vIdx) %>
	</td>
	<!-- 発注支援方式 -->
	<td class="cell_field cell_center" nowrap>
		<select id="intShienKubun_<%=vIdx%>" class="clsShienKubun">
			<option value="9" <% If xKubun = 9 Then %> selected <% end if %>></option>
			<option value="0" <% If xKubun = 0 Then %> selected <% end if %>>対象外</option>
			<option value="5" <% If xKubun = 5 Then %> selected <% end if %>>定量(固定)</option>
			<option value="1" <% If xKubun = 1 Then %> selected <% end if %>>定量(売上連動)</option>
			<option value="2" <% If xKubun = 2 Then %> selected <% end if %>>使用量予測</option>
		</select>
	</td>
	<!-- ○日あたりの定量 -->
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="lngTeiryo_<% = vIdx %>" class="txtNum7 <%=xTeiryoSuClass%>" <%=xTeiryoSuDisabled%> maxlength="6"
		 value="<% = xTeiryoSuValue %>" />
	</td>
	<!-- 発注単位 -->
	<td class="cell_field cell_center" nowrap>
		<% = aparrRecordTbl(IDX_HACCHU_TANI, vIdx) %>
	</td>
	<!-- 発注入数 -->
	<td class="cell_field cell_right" nowrap>
		<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>
	</td>
	<!-- 単価単位 -->
	<td class="cell_field cell_center" nowrap>
	    <% = aparrRecordTbl(IDX_TANKATANI, vIdx) %>
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
