<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tbf000/configWarningDetailsSelect.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim objBASP
	Set objBASP 	= Server.CreateObject("BASP21")
	
	Dim apintFcMode
	Dim aplngLogonKigyoCd
	Dim apstrLogonUserId
	Dim apintTenpoKubun
	Dim apstrKitenDay
	Dim apstrLogonTenpoCd
	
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
	apintDisplayCount				= apRequestDataMap.GetInt("selSearch_DispMaxCnt", apRequestDataMap.GetInt("intMeisaiDisplayCount", 0))
	apstrGyotaiCd					= apRequestDataMap.GetStr("idGyotaiSelector")
	apstrKigyoCd					= apRequestDataMap.GetLng("idKigyoSelector", 0)
	apstrSearch_CodeFrom			= apRequestDataMap.GetStr("txtSearch_TenpoCodeFrom")
	apstrSearch_CodeTo				= apRequestDataMap.GetStr("txtSearch_TenpoCodeTo")
	apintSearch_CodeType			= apRequestDataMap.GetInt("rdoSearch_TenpoCodeType",0)
	apstrSearch_Name				= cfRequestToCStrWithBASP("txtSearch_TenpoName", objBASP)
	apstrSearch_NameType			= apRequestDataMap.GetInt("rdoSearch_TenpoNameType",G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)

	apstrWorkCreateDate				= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage				= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId					= apRequestDataMap.GetStr("strSourceId")
	
	apintFcMode						= apRequestDataMap.GetInt("idSelect_Common_Mode",0)
	aplngLogonKigyoCd				= apRequestDataMap.GetLng("idSelect_Common_LogonKigyoCd",0)
	apstrLogonUserId				= apRequestDataMap.GetStr("idSelect_Common_LogonUserId")
	apintTenpoKubun					= apRequestDataMap.GetInt("idSelect_Common_TenpoKubun",0)
	apstrKitenDay					= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apstrLogonTenpoCd				= apRequestDataMap.GetStr("idSelect_Common_LogonTenpoCd")
	
	apblnConst_DebugMode			= False
	
	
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
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_MeisaiSearch()
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	Set objBASP = Nothing
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************

	If( apintFcMode = 2 )Then  'ｻﾞｰ企業の場合は、本部ログインとする。
		apintFcMode = 0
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
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 警告詳細ﾊﾟﾀｰﾝﾘｽﾄを取得
	'--------------------------------------------------------
	If Not afGetKigyoHenkeiSyosaiPatternData(apWorkTimeWarningTbl,apWorkTimeWarningCnt) Then
		Exit Sub
	End If
	
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WM_企業変形詳細ﾊﾟﾀｰﾝ選択] "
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
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_企業変形詳細ﾊﾟﾀｰﾝ選択] "
	xSql = xSql & "(  SESSIONID "
	xSql = xSql & "   , 作成日時 "
	xSql = xSql & "   , ｻｰﾊﾞｰ名 "
	xSql = xSql & "   , 企業CD "
	xSql = xSql & "   , 業態CD "
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & "   , 表示名称 "
	xSql = xSql & "   , 設定企業CD "
	xSql = xSql & "   , 変形詳細ﾊﾟﾀｰﾝCD "
	xSql = xSql & "   , FC設定ﾌﾗｸﾞ "
	xSql = xSql & "   , FC変形詳細ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "   , 更新対象ﾌﾗｸﾞ "
	xSql = xSql & "   , 行番号  "
	xSql = xSql & ") "
	xSql = xSql & " SELECT "
	xSql = xSql & "   ? AS SESSIONID "
	xSql = xSql & "   , ? AS 作成日時 "
	xSql = xSql & "   , ? AS ｻｰﾊﾞｰ名 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)			'サーバ名, varchar(19)
	xSql = xSql & "   , 企業CD "
	xSql = xSql & "   , 業態CD "
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & "   , 表示名称 "
	xSql = xSql & "   , 設定企業CD "
	xSql = xSql & "   , 選択ﾊﾟﾀｰﾝCD  AS 変形詳細ﾊﾟﾀｰﾝCD "
	xSql = xSql & "   , FC設定ﾌﾗｸﾞ "
	xSql = xSql & "   , FC変形詳細ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "   , 0 AS 更新対象ﾌﾗｸﾞ "
	If( apstrLogName = "TBF001" )Then
		xSql = xSql & "   , ROW_NUMBER() OVER (ORDER BY (CASE WHEN 企業CD = ? THEN 0 ELSE 企業CD END), 業態CD, 店舗CD) AS 行番号  "
		Call xParameterList.AddNumeric(Trim(CStr(Session("WK_ComCD"))), 8,0)''	'企業CD, numeric(8,0)
	Else
		xSql = xSql & "   , ROW_NUMBER() OVER (ORDER BY 企業CD, 業態CD, 店舗CD) AS 行番号  "
	End If
	xSql = xSql & " FROM"
	
	'企業設定
	xSql = xSql & "   (  "
	xSql = xSql & "     SELECT "
	xSql = xSql & "       TBL_企業.企業CD "
	xSql = xSql & "       , TBL_企業.業態CD "
	xSql = xSql & "       , TBL_企業.店舗CD "
	xSql = xSql & "       , 表示名称 "
	xSql = xSql & "       , ISNULL(TBL_企業.企業CD, 0) AS 設定企業CD "
	xSql = xSql & "       , 0 AS FC設定ﾌﾗｸﾞ "
	xSql = xSql & "       , ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝCD, 0) AS 選択ﾊﾟﾀｰﾝCD "
	xSql = xSql & "       , ISNULL(変形詳細ﾊﾟﾀｰﾝ名称,'') AS FC変形詳細ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "     FROM"
	xSql = xSql & "       (  "
	xSql = xSql & "         SELECT "
	xSql = xSql & "           ? AS 企業CD "
	Call xParameterList.AddNumeric(Trim(CStr(Session("WK_ComCD"))), 8,0)''	'企業CD, numeric(8,0)
	xSql = xSql & "           , 0 AS 業態CD "
	xSql = xSql & "           , 0 AS 店舗CD "
	xSql = xSql & "           , '企業基本設定' AS 表示名称 "
	xSql = xSql & "         WHERE EXISTS (SELECT * FROM"
	xSql = xSql & "  ( " & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKubun, apstrKitenDay, apstrLogonTenpoCd, "0", xParameterList) & " ) AS WK_店舗存在"
	xSql = xSql & "         INNER JOIN M_店舗 ON M_店舗.企業CD = WK_店舗存在.企業CD AND M_店舗.店舗CD = WK_店舗存在.店舗CD "
	xSql = xSql & "         INNER JOIN M_業態 ON M_業態.企業CD = M_店舗.企業CD AND M_業態.業態CD = M_店舗.業態CD "
	If( apstrLogName = "TBF001" )Then
		xSql = xSql & "         INNER JOIN M_企業修正 ON FC店舗設定 = 1 AND M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD "
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = ? "
	Else
		xSql = xSql & " WHERE M_店舗.企業CD = ? "
	End If
	Call xParameterList.AddNumeric(Trim(CStr(Session("WK_ComCD"))), 8,0)''	'企業CD, numeric(8,0)
	Call asKensakuJyokenSql(xSql,xParameterList)
	xSql = xSql & "                      ) "
	xSql = xSql & "       ) AS TBL_企業  "
	xSql = xSql & "       LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ  "
	xSql = xSql & "         ON TBL_企業.企業CD = M_企業変形詳細ﾊﾟﾀｰﾝ.企業CD  "
	xSql = xSql & "         AND M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝCD = 0  "
	
	'業態設定
	If( apstrLogName <> "TBF001" )Then
		xSql = xSql & "     UNION ALL  "
		xSql = xSql & "     SELECT "
		xSql = xSql & "       TBL_企業.企業CD "
		xSql = xSql & "       , TBL_企業.業態CD "
		xSql = xSql & "       , TBL_企業.店舗CD "
		xSql = xSql & "       , 表示名称 "
		xSql = xSql & "       , ISNULL(設定企業CD,TBL_企業.企業CD) "
		xSql = xSql & "       , 0 AS FC設定ﾌﾗｸﾞ "
		xSql = xSql & "       , ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD, - 1) AS 選択ﾊﾟﾀｰﾝCD "
		xSql = xSql & "       , '' AS FC変形詳細ﾊﾟﾀｰﾝ名称  "
		xSql = xSql & "     FROM"
		xSql = xSql & "       (  "
		xSql = xSql & "         SELECT "
		xSql = xSql & "           M_業態.企業CD "
		xSql = xSql & "           , M_業態.業態CD "
		xSql = xSql & "           , 0 AS 店舗CD "
		xSql = xSql & "           , 業態名称 AS 表示名称  "
		xSql = xSql & "         FROM"
		xSql = xSql & "           M_業態  "
		xSql = xSql & "         WHERE "
		xSql = xSql & "           M_業態.企業CD = ? "
		Call xParameterList.AddNumeric(Trim(CStr(Session("WK_ComCD"))), 8,0)''	'企業CD, numeric(8,0)
		xSql = xSql & "         AND EXISTS "
		xSql = xSql & "         (SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKubun, apstrKitenDay, apstrLogonTenpoCd, "0", xParameterList) & ") AS WK_店舗 "
		xSql = xSql & "         INNER JOIN M_店舗 ON M_店舗.企業CD = WK_店舗.企業CD AND M_店舗.店舗CD = WK_店舗.店舗CD "
		xSql = xSql & "         WHERE  WK_店舗.企業CD=M_業態.企業CD "
		xSql = xSql & "         AND  M_店舗.業態CD=M_業態.業態CD "
		Call asKensakuJyokenSql(xSql,xParameterList)
		xSql = xSql & "         ) "
		xSql = xSql & "       ) AS TBL_企業  "
		xSql = xSql & "       LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ選択  "
		xSql = xSql & "         ON TBL_企業.企業CD = M_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD  "
		xSql = xSql & "         AND TBL_企業.業態CD = M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD  "
		xSql = xSql & "         AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD = 0  "
		xSql = xSql & "       LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ  "
		xSql = xSql & "         ON TBL_企業.企業CD = M_企業変形詳細ﾊﾟﾀｰﾝ.企業CD  "
		xSql = xSql & "         AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD = M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝCD  "
	End If
	
	'店舗設定
	xSql = xSql & "     UNION ALL  "
	xSql = xSql & "     SELECT "
	xSql = xSql & "       TBL_企業.企業CD "
	xSql = xSql & "       , TBL_企業.業態CD "
	xSql = xSql & "       , TBL_企業.店舗CD "
	xSql = xSql & "       , 表示名称 "
	xSql = xSql & "       , ISNULL(設定企業CD,TBL_企業.企業CD) "
	If( apstrLogName <> "TBF001" )Then
		xSql = xSql & "       , FC店舗設定 AS FC設定ﾌﾗｸﾞ "
		xSql = xSql & "       , ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD, ISNULL(FC企業設定.変形詳細ﾊﾟﾀｰﾝCD,-1)) AS 選択ﾊﾟﾀｰﾝCD "
		xSql = xSql & "       , CASE WHEN FC店舗設定 = 1 THEN ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝ名称,ISNULL(FC企業設定.変形詳細ﾊﾟﾀｰﾝ名称,'')) ELSE '' END AS FC変形詳細ﾊﾟﾀｰﾝ名称  "
	Else
		xSql = xSql & "       , FC店舗設定 AS FC設定ﾌﾗｸﾞ "
		xSql = xSql & "       , ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD,-1) AS 選択ﾊﾟﾀｰﾝCD "
		xSql = xSql & "       , CASE WHEN FC店舗設定 = 0 THEN ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝ名称,'') ELSE '' END AS FC変形詳細ﾊﾟﾀｰﾝ名称  "
	End If
	xSql = xSql & "     FROM"
	xSql = xSql & "       (  "
	xSql = xSql & "         SELECT "
	xSql = xSql & "           M_店舗.企業CD "
	xSql = xSql & "           , M_店舗.業態CD "
	xSql = xSql & "           , M_店舗.店舗CD "
	xSql = xSql & "           , M_店舗.店舗名称 AS 表示名称 "
	xSql = xSql & "           , ISNULL(FC店舗設定, 0) AS FC店舗設定 "
	xSql = xSql & "           , ISNULL(FCｵｰﾅｰ企業CD, 0) AS FCｵｰﾅｰ企業CD  "
	xSql = xSql & "         FROM"
	xSql = xSql & "           ( " & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKubun, apstrKitenDay, apstrLogonTenpoCd, "0", xParameterList) & " ) AS WK_店舗存在"
	xSql = xSql & "           INNER JOIN M_店舗 ON M_店舗.企業CD = WK_店舗存在.企業CD AND M_店舗.店舗CD = WK_店舗存在.店舗CD "
	xSql = xSql & "           INNER JOIN M_業態 ON M_業態.企業CD = M_店舗.企業CD AND M_業態.業態CD = M_店舗.業態CD "
	xSql = xSql & "           LEFT JOIN M_企業修正 FC判定用企業修正  "
	xSql = xSql & "             ON M_店舗.FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD  "
	If( apstrLogName <> "TBF001" )Then
		xSql = xSql & "             AND FC判定用企業修正.FC店舗設定 = 1  "
		xSql = xSql & "         WHERE "
		xSql = xSql & "           M_店舗.企業CD = ? "
	Else
		xSql = xSql & "         WHERE "
		xSql = xSql & "           M_店舗.企業CD=? "
		Call xParameterList.AddNumeric(apstrKigyoCd, 8,0)''	'画面選択企業CD, numeric(8,0)
		xSql = xSql & "           AND M_店舗.FCｵｰﾅｰ企業CD = ? "
	End If
	Call xParameterList.AddNumeric(Trim(CStr(Session("WK_ComCD"))), 8,0)''	'企業CD, numeric(8,0)
	
	Call asKensakuJyokenSql(xSql,xParameterList)
	xSql = xSql & "       ) AS TBL_企業  "
	xSql = xSql & "       LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ選択  "
	xSql = xSql & "         ON TBL_企業.企業CD = M_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD  "
	xSql = xSql & "         AND TBL_企業.店舗CD = M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD  "
	xSql = xSql & "         AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD = 0  "
	xSql = xSql & "         AND (  "
	xSql = xSql & "           CASE  "
	xSql = xSql & "             WHEN FC店舗設定 = 1  "
	xSql = xSql & "             THEN FCｵｰﾅｰ企業CD  "
	xSql = xSql & "             ELSE TBL_企業.企業CD  "
	xSql = xSql & "             END "
	xSql = xSql & "         ) = M_企業変形詳細ﾊﾟﾀｰﾝ選択.設定企業CD  "
	If( apstrLogName = "TBF001" )Then
		xSql = xSql & "       LEFT JOIN"
		xSql = xSql & "       (SELECT M_店舗.企業CD,M_店舗.業態CD,M_店舗.店舗CD,変形詳細ﾊﾟﾀｰﾝCD FROM M_企業変形詳細ﾊﾟﾀｰﾝ選択 "
		xSql = xSql & "       LEFT JOIN M_店舗 "
		xSql = xSql & "       ON M_企業変形詳細ﾊﾟﾀｰﾝ選択.企業CD = M_店舗.企業CD "
		xSql = xSql & "       AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.業態CD = M_店舗.業態CD "
		xSql = xSql & "       AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.店舗CD = 0 "
		xSql = xSql & "       ) AS 業態設定 "
		xSql = xSql & "       ON 業態設定.企業CD = TBL_企業.企業CD "
		xSql = xSql & "       AND 業態設定.店舗CD = TBL_企業.店舗CD "
		xSql = xSql & "       AND FC店舗設定 = 1 "
	End If
	xSql = xSql & "       LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ  "
	xSql = xSql & "         ON (  "
	xSql = xSql & "           CASE  "
	xSql = xSql & "             WHEN FC店舗設定 = 1  "
	xSql = xSql & "             THEN FCｵｰﾅｰ企業CD  "
	xSql = xSql & "             ELSE TBL_企業.企業CD  "
	xSql = xSql & "             END "
	xSql = xSql & "         ) = M_企業変形詳細ﾊﾟﾀｰﾝ.企業CD  "
	xSql = xSql & "         AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD = M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝCD "
	If( apstrLogName <> "TBF001" )Then
		xSql = xSql & "        AND ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD,0) = M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝCD "
		xSql = xSql & "        LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ FC企業設定 "
		xSql = xSql & "        ON FCｵｰﾅｰ企業CD = TBL_企業.企業CD "
		xSql = xSql & "        AND M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝCD = 0 "
	Else
		xSql = xSql & "        AND ISNULL(M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD,ISNULL(業態設定.変形詳細ﾊﾟﾀｰﾝCD,0)) = M_企業変形詳細ﾊﾟﾀｰﾝ.変形詳細ﾊﾟﾀｰﾝCD "
		xSql = xSql & "        LEFT JOIN M_企業変形詳細ﾊﾟﾀｰﾝ  AS FC業態設定 "
		xSql = xSql & "        ON TBL_企業.企業CD = FC業態設定.企業CD "
		xSql = xSql & "        AND M_企業変形詳細ﾊﾟﾀｰﾝ選択.変形詳細ﾊﾟﾀｰﾝCD = FC業態設定.変形詳細ﾊﾟﾀｰﾝCD "
	End If
	xSql = xSql & "   ) 取得データ "
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function

Sub asKensakuJyokenSql(ByRef xSql , ByRef xParameterList )
'************************************************************************
'*  関数名      : Function asKensakuJyokenSql
'*  機能概要    : 検索条件部の内容をSQLとして、追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	'検索条件指定（業態名）
	If( CDbl(apstrGyotaiCd) <> 0 )Then
		xSql = xSql & "         AND M_業態.企業CD =  ? "
		xSql = xSql & "         AND M_業態.業態CD =  ? "
		Call xParameterList.AddNumeric(CDbl(Left(apstrGyotaiCd,8)), 8,0)''	'業態CD(中4ｹﾀ), numeric(8,0)
		Call xParameterList.AddNumeric(CDbl(Right(apstrGyotaiCd,4)), 4,0)''	'業態CD(下4ｹﾀ), numeric(4,0)
	End If
	'検索条件指定（店舗CD-FROM）
	If(  cfNullToDefault(apstrSearch_CodeFrom,0) <> 0 )Then
		If( apintSearch_CodeType = G_CON_SHITEI_METHOD_VALUE )Then
			xSql = xSql & "         AND M_店舗.店舗CD =  ? "
			Call xParameterList.AddNumeric(apstrSearch_CodeFrom, 4,0)		'店舗CD FROM, numeric(4,0)
		Else
			xSql = xSql & "         AND M_店舗.店舗CD >=  ? "
			Call xParameterList.AddNumeric(apstrSearch_CodeFrom, 4,0)		'店舗CD FROM, numeric(4,0)
		End If
	End If
	'検索条件指定（店舗CD-TO）
	If(  cfNullToDefault(apstrSearch_CodeTo,0) <> 0 )Then
		If( apintSearch_CodeType = G_CON_SHITEI_METHOD_RANGE )Then
			xSql = xSql & "         AND M_店舗.店舗CD <=  ? "
			Call xParameterList.AddNumeric(apstrSearch_CodeTo, 4,0)		'店舗CD TO, numeric(4,0)
		End If
	End If
	'検索条件指定（店舗名称）
	If(  cfNullToDefault(apstrSearch_Name,"") <> "" )Then
		Select Case apstrSearch_NameType
		Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
			xSql = xSql & "         AND M_店舗.店舗名称 LIKE ? "
			Call xParameterList.AddVarchar("%" & apstrSearch_Name & "%", 50)	'店舗名称, verchar(50) (部分一致)
		Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
			xSql = xSql & "         AND M_店舗.店舗名称 = ? "
			Call xParameterList.AddVarchar(apstrSearch_Name, 50)				'店舗名称, verchar(50) (完全一致)
		Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
			xSql = xSql & "         AND M_店舗.店舗名称 LIKE ? "
			Call xParameterList.AddVarchar(apstrSearch_Name & "%", 50)			'店舗名称, verchar(50) (前方一致)
		Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
			xSql = xSql & "         AND M_店舗.店舗名称 LIKE ? "	
			Call xParameterList.AddVarchar("%" & apstrSearch_Name, 50)			'店舗名称, verchar(50) (後方一致)
		End Select
	End If
End Sub



Function afGetKigyoHenkeiSyosaiPatternData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKigyoHenkeiSyosaiPatternData
'*	機能概要		: 企業変形詳細ﾊﾟﾀｰﾝデータ取得処理
'*	引数			: ByRef rListTbl：企業変形詳細ﾊﾟﾀｰﾝデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev. 14.10.27 新規作成 by 藤本
'************************************************************************
Dim xStr
Dim xParameterList
	
	afGetKigyoHenkeiSyosaiPatternData = False

	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = ""
	xStr = xStr & " SELECT M_企業変形詳細ﾊﾟﾀｰﾝ.企業CD "
	xStr = xStr & "   , 変形詳細ﾊﾟﾀｰﾝCD "
	xStr = xStr & "   , 変形詳細ﾊﾟﾀｰﾝ名称 "
	xStr = xStr & " FROM"
	xStr = xStr & "    M_企業変形詳細ﾊﾟﾀｰﾝ  "
	xStr = xStr & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(Trim(CStr(Session("WK_ComCD"))), 8,0)	'企業CD, numeric(8,0)
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetKigyoHenkeiSyosaiPatternData(configWarningDetailsSelect_SearchAjax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = P_CON_RESULT_CODE_NO_PATTERN
		Erase rListTbl
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetKigyoHenkeiSyosaiPatternData = True
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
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
    xSql = xSql & " FROM [WM_企業変形詳細ﾊﾟﾀｰﾝ選択] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
	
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
    
	
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & "  SESSIONID "
	xSql = xSql & "   , 作成日時 "
	xSql = xSql & "   , ｻｰﾊﾞｰ名 "
	xSql = xSql & "   , 企業CD "
	xSql = xSql & "   , 業態CD "
	xSql = xSql & "   , 店舗CD "
	xSql = xSql & "   , 表示名称 "
	xSql = xSql & "   , 設定企業CD "
	xSql = xSql & "   , 変形詳細ﾊﾟﾀｰﾝCD "
	xSql = xSql & "   , FC設定ﾌﾗｸﾞ "
	xSql = xSql & "   , FC変形詳細ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & "   , 更新対象ﾌﾗｸﾞ "
	xSql = xSql & "   , 行番号  "
    xSql = xSql & " FROM [WM_企業変形詳細ﾊﾟﾀｰﾝ選択] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	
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
<% If( apstrLogName = "TBF001" )Then %>
	<div id="divKigyoTitle" style="margin:15px,10px">
		<table>
		<tr>
			<td id="idSelect_KigyoName" class="cell_header" style="padding-left:10px"  width="170px" nowrap><% = cfNullToDefault(cfRequestToCStrWithBASP("idSelect_KigyoName", objBASP),cfRequestToCStrWithBASP("hidSelect_KigyoName", objBASP)) %></td>
			<input type="hidden" id="hidSelect_KigyoName" name="hidSelect_KigyoName" value="<% = cfNullToDefault(cfRequestToCStrWithBASP("idSelect_KigyoName", objBASP),cfRequestToCStrWithBASP("hidSelect_KigyoName", objBASP)) %>"
		</tr>
		</table>
	</div>
<% End If %>
<div id="divPageButtons">
	<table>
	<tr>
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

<div id="idConfigWaningDetailsSelectMeisaiSearch_Result">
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

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
<colgroup>
	<col width="20px"><%'店舗CD%>
	<col width="220px"><%'店舗名称%>
	<col width="200px"><%'警告詳細パターン選択%>
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap>店舗CD</td>
	<td class="cell_header cell_center" nowrap>店舗名称</td>
	<% If( apstrLogName = "TBF001" )Then %>
		<td class="cell_header cell_center" nowrap>
		<span class="forlinktext" style="color:white" onClick="asPatternSelectTitleLblClick();">警告詳細パターン選択</span>
		</td>
	<% Else %>
		<td class="cell_header cell_center" nowrap>警告詳細パターン選択</td>
	<% End If %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	Const IDX_GYOTAI_CD					= 4
	Const IDX_TENPO_CD					= 5
	Const IDX_GYOTAI_TENPO_NAME			= 6
	Const IDX_SETTEI_KIGYO_CD			= 7
	Const IDX_PATTERN_CD				= 8
	Const IDX_FC_FLG					= 9
	Const IDX_PATTERN_NAME				= 10
	Dim xKubun
	xKubun = CDbl(aparrRecordTbl(IDX_TENPO_CD, vIdx))
%>
<% If( CDbl(aparrRecordTbl(IDX_GYOTAI_CD, vIdx)) = 0 AND CDbl(aparrRecordTbl(IDX_TENPO_CD, vIdx)) = 0 )Then %>
<%' 企業設定 %>
	<tr>
		<td class="cell_field cell_left sub_cell_header2" colspan="2" nowrap>
			<span style="width:10px"></span><% = cfHtmlEncode(aparrRecordTbl(IDX_GYOTAI_TENPO_NAME, vIdx)) %>
		</td>
		<td class="cell_field cell_left sub_cell_header2" nowrap>
			<% = aparrRecordTbl(IDX_PATTERN_NAME, vIdx) %>
		</td>
	</tr>
<% ElseIf( CDbl(aparrRecordTbl(IDX_GYOTAI_CD, vIdx)) <> 0 AND CDbl(aparrRecordTbl(IDX_TENPO_CD, vIdx)) = 0 )Then %>
<%' 業態設定 %>
	<tr>
		<td class="cell_field cell_left sub_cell_header3" colspan="2" nowrap>
			<span style="width:10px"></span><% = cfHtmlEncode(aparrRecordTbl(IDX_GYOTAI_TENPO_NAME, vIdx)) %>
		</td>
		<td class="cell_field cell_left sub_cell_header3" nowrap>
			<select id="selRodoJikanKeikokuKubun_<%=vIdx%>" name="selRodoJikanKeikokuKubun_<%=vIdx%>" style="width:100%;" onChange="$('#intSelectChangeFlg_<%=vIdx%>').val('1');">
				<option value="-1"></option>
				<% Call csMakeList(apWorkTimeWarningTbl, 1, 2, aparrRecordTbl(IDX_PATTERN_CD, vIdx), False, apWorkTimeWarningCnt) %>
			</select>
		</td>
		<input type="hidden" id="lngTenpoCd_<%=vIdx%>" name="lngTenpoCd_<%=vIdx%>" value="<%=CDbl(aparrRecordTbl(IDX_TENPO_CD, vIdx))%>">
		<input type="hidden" id="lngGyotaiCd_<%=vIdx%>" name="lngGyotaiCd_<%=vIdx%>" value="<%=CDbl(aparrRecordTbl(IDX_GYOTAI_CD, vIdx))%>">
		<input type="hidden" id="intSelectChangeFlg_<%=vIdx%>" name="intSelectChangeFlg_<%=vIdx%>" value="0">
		<input type="hidden" id="lngSetteiKigyoCd_<%=vIdx%>" name="lngSetteiKigyoCd_<%=vIdx%>" value="<%=CDbl(aparrRecordTbl(IDX_SETTEI_KIGYO_CD, vIdx))%>">
	</tr>
<% Else %>
<%' 店舗設定 %>
	<tr>
		<td class="cell_field cell_right" style="padding-right:10px" nowrap>
			<% = cfHtmlEncode(aparrRecordTbl(IDX_TENPO_CD, vIdx)) %>
			<input type="hidden" id="lngProtoTypeCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_GYOTAI_CD, vIdx) %>" />
		</td>
		<td class="cell_field cell_left" nowrap>
			<% = aparrRecordTbl(IDX_GYOTAI_TENPO_NAME, vIdx) %>
		</td>
		<td class="cell_field cell_left" nowrap>
		<% If( (aparrRecordTbl(IDX_FC_FLG, vIdx) = False AND apstrLogName <> "TBF001" ) OR (aparrRecordTbl(IDX_FC_FLG, vIdx) = True AND apstrLogName = "TBF001") )Then %>
			<select id="selRodoJikanKeikokuKubun_<%=vIdx%>" name="selRodoJikanKeikokuKubun_<%=vIdx%>" style="width:100%;" onChange="$('#intSelectChangeFlg_<%=vIdx%>').val('1');">
				<option value="-1"></option>
				<% Call csMakeList(apWorkTimeWarningTbl, 1, 2, aparrRecordTbl(IDX_PATTERN_CD, vIdx), False, apWorkTimeWarningCnt) %>
			</select>
		<% Else %>
			<span class="forlinktext " id="LinkRodoJikanKeikokuKubun_<%=vIdx%>" onclick="asDetailsDispLinKClick(this);"><% = aparrRecordTbl(IDX_PATTERN_NAME, vIdx) %></span>
			<input type="hidden" id="lngSetteiKigyoCd_<%=vIdx%>" name="lngSetteiKigyoCd_<%=vIdx%>" value="<%=CDbl(aparrRecordTbl(IDX_SETTEI_KIGYO_CD, vIdx))%>">
			<input type="hidden" id="lngPatternCd_<%=vIdx%>" name="lngPatternCd_<%=vIdx%>" value="<%=CDbl(aparrRecordTbl(IDX_PATTERN_CD, vIdx))%>">
		<% End If %>
		</td>
		<input type="hidden" id="lngTenpoCd_<%=vIdx%>" name="lngTenpoCd_<%=vIdx%>" value="<%=CDbl(aparrRecordTbl(IDX_TENPO_CD, vIdx))%>">
		<input type="hidden" id="lngGyotaiCd_<%=vIdx%>" name="lngGyotaiCd_<%=vIdx%>" value="<%=CDbl(aparrRecordTbl(IDX_GYOTAI_CD, vIdx))%>">
		<input type="hidden" id="intSelectChangeFlg_<%=vIdx%>" name="intSelectChangeFlg_<%=vIdx%>" value="0">
	</tr>
<% End If %>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
