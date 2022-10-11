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
<!--#INCLUDE FILE="../tmfb80/const.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiInsert_layer_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	'■変数宣言
	Dim apstrInsertDate             'データ登録日時(システム日付)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日
	Dim apRequestDataMap
	Dim xstrSessionID
	
	Dim xintSetteiKbn
    Dim xstrShiteibi
    Dim xintHaisoBumonCD
    Dim xintHaisoPatternCD
    Dim xintUpdHyojKbn
	
	Dim xHacchubi
	Dim xHacchubi_Y
	Dim xHacchubi_M
	Dim xHacchubi_D
	
	Dim xRetShimejikan
    Dim xRetKihonShimejikan
	
	Dim xShimejikanCnt
    Dim xKIhonShimejikanCnt
	Dim xShimejikanList()
    Dim xKihonShimejikanList()
	
	Dim xArrSearchTaisho
    'xArrSearchTaisho(0)   地区CD
    'xArrSearchTaisho(1)   店舗CD
    'xArrSearchTaisho(2)   配送ﾊﾟﾀｰﾝCD
    'xArrSearchTaisho(3)   配送部門CD
    'xArrSearchTaisho(4)   地区店舗区分(0:全地区 1:地区 2:店舗)
    'xArrSearchTaisho(5)   休日区分(0:休日設定 1:追加配送 9:締時間)
    'xArrSearchTaisho(6)   設定区分(0:設定解除処理 1:設定処理)
	
	Const P_CON_CHIKU_CD        = 0
	Const P_CON_TENPO_CD        = 1
	Const P_CON_HAISO_PT_CD     = 2
	Const P_CON_HAISO_BUMON_CD  = 3
	Const P_CON_CHIKU_TENPO_KBN = 4
	Const P_CON_KYUJITU_KBN     = 5
	Const P_CON_SETTEI_KBN      = 6
	
	Const P_CON_COL_UPD_CHIKU_CD        = 0
	Const P_CON_COL_UPD_TENPO_CD        = 1
	Const P_CON_COL_UPD_KYUJITU_KBN     = 2
	Const P_CON_COL_UPD_HACCHUBI        = 3
	Const P_CON_COL_UPD_SHIMEJIKAN      = 4
	Const P_CON_COL_UPD_KYUJITU_KIKAN   = 5
	Const P_CON_COL_UPD_MEISAI_FLG      = 6
	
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
	apstrLogName		= apRequestDataMap.GetStr("strLogName")
	xHacchubi_Y			= apRequestDataMap.GetStr("dateHacchubi_Y")
	xHacchubi_M			= apRequestDataMap.GetStr("dateHacchubi_M")
	xHacchubi_D			= apRequestDataMap.GetStr("dateHacchubi_D")
	xArrSearchTaisho    = Split(apRequestDataMap.GetStr("idKensakuHacchuDate-TempID"), "_")
	'発注日(YYYY/MM/DD)
	xHacchubi = xHacchubi_Y & "/" & xHacchubi_M & "/" & xHacchubi_D

	xstrSessionID		= Session.SessionID
    'WM_配送ｶﾚﾝﾀﾞの作成日時
    apstrInsertDate     = cfSetDatetime()
	apstrWorkCreateDate	= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", "0")
	xintSetteiKbn       = apRequestDataMap.GetInt("hidLayerSettei", P_CON_SETTEI_HAISO)
    xstrShiteibi		= apRequestDataMap.GetStr("hidLayerShiteibi")
    xintHaisoBumonCD    = apRequestDataMap.GetInt("hidLayerHaisoBumonCD", 0)
    xintHaisoPatternCD  = apRequestDataMap.GetLng("hidLayerHaisoPatternCD", 0)
    xintUpdHyojKbn      = apRequestDataMap.GetInt("hidLayerHyojiKbn", 0)
    
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

    Call asGet_KihonShimejikan()
	
	If apstrWorkCreateDate = "0" Then
	    '--------------------------------------------------
	    ' 締時間取得処理
	    '--------------------------------------------------
	    Call asGet_Shimejikan()
    Else
	    '--------------------------------------------------
	    ' 更新処理
	    '--------------------------------------------------
    	Call asMain_MeisaiUpdate()
    End If
    
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apstrWorkCreateDate = "0" Then
	    Response.Clear()
	    Response.Write(apintResultCode & "," & xRetShimejikan & "," & xRetKihonShimejikan)
        Response.End
    Else
    	Call asCreateHTML_UpdateMessage()
    End If

Sub asGet_Shimejikan()
'************************************************************************
'*  関数名      : Sub asGet_Shimejikan()
'*  機能概要    : 発注締時間取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	
    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx

	Set xParameterList = New ParameterList

	xSql = ""
    xSql = xSql & "SELECT TOP 1 TOP_締時間.* FROM "
    xSql = xSql & "("

	'臨時締時間
	xSql = xSql & "SELECT "
	xSql = xSql & "      0 AS 表示用ﾌﾗｸﾞ "
	xSql = xSql & "     ,発注締時間 "
	xSql = xSql & "FROM M_発注締時間配送 "	
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND 配送部門CD = ? "
	xSql = xSql & "  AND 配送ﾊﾟﾀｰﾝCD = ? "
	xSql = xSql & "  AND 発注日 = ? "
	xSql = xSql & "  AND 発注曜日 = 0 "
	xSql = xSql & "  AND 当日納品区分 = 0 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
	Call xParameterList.AddVarchar(xHacchubi, 10)                                   '発注日
	
	If xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 0 Then
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = 0 "
	ElseIf xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 1 Then
	    xSql = xSql & "  AND 地区CD = ? "
	    xSql = xSql & "  AND 店舗CD = 0 "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_CHIKU_CD), 4, 0)	    '地区CD:Numeric(8, 0)
	Else
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_TENPO_CD), 4, 0)	    '店舗CD:Numeric(8, 0)
	End If

	'基本締時間
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "      1 AS 表示用ﾌﾗｸﾞ "
	xSql = xSql & "     ,発注締時間 "
	xSql = xSql & "FROM M_発注締時間配送 "	
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND 配送部門CD = ? "
	xSql = xSql & "  AND 配送ﾊﾟﾀｰﾝCD = ? "
	xSql = xSql & "  AND 発注日 = '9999/99/99' "
	xSql = xSql & "  AND 発注曜日 = ? "
	xSql = xSql & "  AND 当日納品区分 = 0 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
	
	If xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 0 Then
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = 0 "
	ElseIf xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 1 Then
	    xSql = xSql & "  AND 地区CD = ? "
	    xSql = xSql & "  AND 店舗CD = 0 "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_CHIKU_CD), 4, 0)	    '地区CD:Numeric(8, 0)
	Else
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_TENPO_CD), 4, 0)	    '店舗CD:Numeric(8, 0)
	End If

    xSql = xSql & ") TOP_締時間 "
    
    xSql = xSql & "ORDER BY "
    xSql = xSql & "TOP_締時間.表示用フラグ"

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xShimejikanCnt, xShimejikanList, "asGet_Shimejikan(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
        xRetShimejikan = "99:99"
        
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
        xRetShimejikan = "99:99"

	Case Else
		'SQL_SUCCESS
        xRetShimejikan = Cstr(xShimejikanList(1, 0))
    End Select
    
	Set xParameterList = Nothing

End Sub

Sub asGet_KihonShimejikan()
'************************************************************************
'*  関数名      : Sub asGet_KihonShimejikan
'*  機能概要    : 発注締時間取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 22.9.29 新規作成 by 村山
'************************************************************************
	
    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx

	Set xParameterList = New ParameterList

	xSql = ""
    
    xSql = xSql & " SELECT "

    '店舗設定
    If (xArrSearchTaisho(P_CON_TENPO_CD) <> 0) Then
        xSql = xSql & " CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
        xSql = xSql & " 	THEN [店舗設定].[発注締時間] "
        xSql = xSql & " 	ELSE CASE WHEN [地区設定].[企業CD] IS NOT NULL "
        xSql = xSql & " 	THEN [地区設定].[発注締時間] "
        xSql = xSql & " 		ELSE [基本設定].[発注締時間] "
        xSql = xSql & " 	END "
        xSql = xSql & " END AS [発注締時間] "

    '地区設定
    ElseIf (xArrSearchTaisho(P_CON_CHIKU_CD) <> 0) Then
        xSql = xSql & " CASE WHEN [地区設定].[企業CD] IS NOT NULL "
        xSql = xSql & " 	THEN [地区設定].[発注締時間] "
        xSql = xSql & " 	ELSE [基本設定].[発注締時間] "
        xSql = xSql & " END AS [発注締時間] "

    '基本設定
    Else
        xSql = xSql & " [基本設定].[発注締時間] "

    End If

    xSql = xSql & " FROM [M_企業]"

    
    If (xArrSearchTaisho(P_CON_TENPO_CD) <> 0) Then
        '店舗設定
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & " SELECT [発注締時間],[企業CD] "
        xSql = xSql & " FROM [M_発注締時間配送] WITH(NOLOCK) "
        xSql = xSql & " WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [地区CD] = 0 "
        xSql = xSql & " AND [店舗CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_TENPO_CD), 4, 0)	    '店舗CD:Numeric(8, 0)
        xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        xSql = xSql & " AND [発注日] = '9999/99/99' "
        xSql = xSql & " AND [配送部門CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
        xSql = xSql & " AND [発注曜日] = ? "
        Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
        xSql = xSql & " ) AS [店舗設定] "
        xSql = xSql & " ON [M_企業].[企業CD] = [店舗設定].[企業CD] "

        '地区設定
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & " SELECT [発注締時間],[企業CD] "
        xSql = xSql & " FROM [M_発注締時間配送] WITH(NOLOCK) "
        xSql = xSql & " WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [地区CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_CHIKU_CD), 4, 0)	    '地区CD:Numeric(8, 0)
        xSql = xSql & " AND [店舗CD] = 0 "
        xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        xSql = xSql & " AND [発注日] = '9999/99/99' "
        xSql = xSql & " AND [配送部門CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
        xSql = xSql & " AND [発注曜日] = ? "
        Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
        xSql = xSql & " ) AS [地区設定] "
        xSql = xSql & " ON [M_企業].[企業CD] = [地区設定].[企業CD] "

        '基本設定
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & " SELECT [発注締時間],[企業CD] "
        xSql = xSql & " FROM [M_発注締時間配送] WITH(NOLOCK) "
        xSql = xSql & " WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
        xSql = xSql & " AND 地区CD = 0 "
        xSql = xSql & " AND 店舗CD = 0 "
        xSql = xSql & " AND [発注曜日] = ? "
        Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
        xSql = xSql & " AND [発注日] = '9999/99/99' "
        xSql = xSql & " AND [配送部門CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
        xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        xSql = xSql & " ) AS [基本設定] "
        xSql = xSql & " ON [M_企業].[企業CD] = [基本設定].[企業CD] "
    
    ElseIf (xArrSearchTaisho(P_CON_CHIKU_CD) <> 0) Then
        '地区設定
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & " SELECT [発注締時間],[企業CD] "
        xSql = xSql & " FROM [M_発注締時間配送] WITH(NOLOCK) "
        xSql = xSql & " WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [地区CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_CHIKU_CD), 4, 0)	    '地区CD:Numeric(8, 0)
        xSql = xSql & " AND [店舗CD] = 0 "
        xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        xSql = xSql & " AND [発注日] = '9999/99/99' "
        xSql = xSql & " AND [配送部門CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
        xSql = xSql & " AND [発注曜日] = ? "
        Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
        xSql = xSql & " ) AS [地区設定] "
        xSql = xSql & " ON [M_企業].[企業CD] = [地区設定].[企業CD] "

        '基本設定
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & " SELECT [発注締時間],[企業CD] "
        xSql = xSql & " FROM [M_発注締時間配送] WITH(NOLOCK) "
        xSql = xSql & " WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
        xSql = xSql & " AND 地区CD = 0 "
        xSql = xSql & " AND 店舗CD = 0 "
        xSql = xSql & " AND [発注曜日] = ? "
        Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
        xSql = xSql & " AND [発注日] = '9999/99/99' "
        xSql = xSql & " AND [配送部門CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
        xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        xSql = xSql & " ) AS [基本設定] "
        xSql = xSql & " ON [M_企業].[企業CD] = [基本設定].[企業CD] "

    Else
        '基本設定
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & " SELECT [発注締時間],[企業CD] "
        xSql = xSql & " FROM [M_発注締時間配送] WITH(NOLOCK) "
        xSql = xSql & " WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
        xSql = xSql & " AND 地区CD = 0 "
        xSql = xSql & " AND 店舗CD = 0 "
        xSql = xSql & " AND [発注曜日] = ? "
        Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
        xSql = xSql & " AND [発注日] = '9999/99/99' "
        xSql = xSql & " AND [配送部門CD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
        xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        xSql = xSql & " ) AS [基本設定] "
        xSql = xSql & " ON [M_企業].[企業CD] = [基本設定].[企業CD] "
    End If

    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xKihonShimejikanCnt, xKihonShimejikanList, "asGet_KihonShimejikan(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
        xRetKihonShimejikan = "99:99"
        
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
        xRetKihonShimejikan = "99:99"

	Case Else
		'SQL_SUCCESS
        xRetKihonShimejikan = Cstr(xKihonShimejikanList(0, 0))
    End Select
    
	Set xParameterList = Nothing

End Sub
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xWM_TblCnt
	Dim xWM_TblList()
	Dim xWM_DelTblCnt
	Dim xWM_DelTblList()
	Dim xDelInsCnt
	Dim xIdx
	Dim xIdxKikan
	Dim xstrShiteibi_Wk     '休日期間ループ用指定日WK

	Set xParameterList = New ParameterList
	
	'--------------------------------------------------------
	' データ削除用ワークテーブル取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT "	
	xSql = xSql & "      0 AS 地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,全地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,全地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,全地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,全地区_休日期間 AS 休日期間 "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD = 0 "	
	xSql = xSql & "   AND 店舗CD = 0 "	
	xSql = xSql & "   AND 全地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)

	xSql = xSql & " UNION "	
	xSql = xSql & " SELECT "	
	xSql = xSql & "      地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,地区_休日期間 AS 休日期間 "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD <> 0 "	
	xSql = xSql & "   AND 店舗CD <> 0 "	
	xSql = xSql & "   AND 地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	xSql = xSql & " GROUP BY 地区CD, 地区_休日区分, 地区_発注日, 地区_休日期間, 地区_締時間 "	

    If xintUpdHyojKbn = P_CON_HYOJI_ALL Then
        '表示区分が全ての場合のみ追加
	    xSql = xSql & " UNION "	
	    xSql = xSql & " SELECT "	
	    xSql = xSql & "      0 AS 地区CD "	
	    xSql = xSql & "     ,店舗CD "	
	    xSql = xSql & "     ,店舗_休日区分 AS 休日区分 "	
	    xSql = xSql & "     ,店舗_発注日 AS 発注日 "	
	    xSql = xSql & "     ,店舗_締時間 AS 締時間 "	
	    xSql = xSql & "     ,店舗_休日期間 AS 休日期間 "
	    xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	    xSql = xSql & " WHERE SESSIONID = ? "	
	    xSql = xSql & "   AND 作成日時 = ? "	
	    xSql = xSql & "   AND 企業CD = ? "	
	    xSql = xSql & "   AND 地区CD <> 0 "	
	    xSql = xSql & "   AND 店舗CD <> 0 "	
    	xSql = xSql & "   AND 店舗_更新ﾌﾗｸﾞ = 1 "	
	    Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	    xSql = xSql & " GROUP BY 店舗CD, 店舗_休日区分, 店舗_発注日, 店舗_休日期間, 店舗_締時間 "	
    End If
    
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xWM_DelTblCnt, xWM_DelTblList, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    	Set xParameterList = Nothing
    	Exit Sub

	Case Else
		'SQL_SUCCESS
        xParameterList.Clear()
	End Select

	objConn.BeginTrans
	
	'データ削除
	If xWM_DelTblCnt > 0 Then
	    For xIdx = 0 To UBound(xWM_DelTblList, 2)
            If xintSetteiKbn = P_CON_SETTEI_HAISO Then
                '配送設定
                '配送設定削除
        	        
    	        If ISNULL(xWM_DelTblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) = false Then
	                xstrShiteibi_Wk = xstrShiteibi
	                '休日期間分ループ(追加配送は常に1度のみ)
	                For xIdxKikan = 0 To CInt(xWM_DelTblList(P_CON_COL_UPD_KYUJITU_KIKAN, xIdx))
                        xSql = ""	
                        xSql = xSql & " DELETE FROM M_配送ｶﾚﾝﾀﾞ "	
                        xSql = xSql & " WHERE 企業CD = ? "	
                        xSql = xSql & "   AND 配送部門CD = ? "	
                        xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = ? "	
                        xSql = xSql & "   AND 納品日 = ? "	
                        xSql = xSql & "   AND 地区CD = ? "	
                        xSql = xSql & "   AND 店舗CD = ? "	
                        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                        Call xParameterList.AddNumeric(xintHaisoBumonCD, 8, 0)	    '配送部門CD:Numeric(8, 0)
                        Call xParameterList.AddNumeric(xintHaisoPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    	                Call xParameterList.AddVarchar(xstrShiteibi_Wk, 10)         '指定日
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)

                        'DELETE実行
                        If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
	                        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        	                objConn.RollbackTrans
                            Set xParameterList = Nothing
                            Exit Sub
                        Else
        	                call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                            xParameterList.Clear()
                        End If

                        '指定日を+1日
                        xstrShiteibi_Wk = DateAdd("d", 1, xstrShiteibi_Wk)
                        
                    Next

                        
	                '締時間設定削除
	                If CInt(xWM_DelTblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) = 1 and IsNull(xWM_DelTblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx)) = False Then
	                    '追加配送設定時のみ削除を行う
                        xSql = ""	
                        xSql = xSql & " DELETE FROM M_発注締時間配送 "	
                        xSql = xSql & " WHERE 企業CD = ? "	
                        xSql = xSql & "   AND 配送部門CD = ? "	
                        xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = ? "	
                        xSql = xSql & "   AND 発注日 = ? "	
                        xSql = xSql & "   AND 地区CD = ? "	
                        xSql = xSql & "   AND 店舗CD = ? "	
                        xSql = xSql & "   AND 発注曜日 = 0 "	
                        xSql = xSql & "   AND 当日納品区分 = 0 "	
                        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                        Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
        	            Call xParameterList.AddVarchar(xWM_DelTblList(P_CON_COL_UPD_HACCHUBI, xIdx), 10)            '指定日
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)

                        'DELETE実行
                        If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            	            objConn.RollbackTrans
	                        Set xParameterList = Nothing
                            Exit Sub
                        Else
            	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                            xParameterList.Clear()
                        End If
                    End If
	            End If
            Else
                '締時間設定
                xSql = ""	
                xSql = xSql & " DELETE FROM M_発注締時間配送 "	
                xSql = xSql & " WHERE 企業CD = ? "	
                xSql = xSql & "   AND 配送部門CD = ? "	
                xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = ? "	
                xSql = xSql & "   AND 発注日 = ? "	
                xSql = xSql & "   AND 地区CD = ? "	
                xSql = xSql & "   AND 店舗CD = ? "	
                xSql = xSql & "   AND 発注曜日 = 0 "	
                xSql = xSql & "   AND 当日納品区分 = 0 "	
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    	        Call xParameterList.AddVarchar(xstrShiteibi, 10)            '指定日
                Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)

                'DELETE実行
                If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
	                apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        	        objConn.RollbackTrans
                    Set xParameterList = Nothing
                    Exit Sub
                Else
                    xParameterList.Clear()
                End If
            End If
	    Next
    End If
    	
	'--------------------------------------------------------
	' データ更新用ワークテーブル取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT "	
	xSql = xSql & "      0 AS 地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,全地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,全地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,全地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,全地区_休日期間 AS 休日期間 "	
	xSql = xSql & "     ,明細ﾌﾗｸﾞ "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD = 0 "	
	xSql = xSql & "   AND 店舗CD = 0 "	
	xSql = xSql & "   AND 明細ﾌﾗｸﾞ = 0 "
	xSql = xSql & "   AND 全地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	xSql = xSql & " GROUP BY 全地区_休日区分, 全地区_発注日, 全地区_休日期間, 全地区_締時間, 明細ﾌﾗｸﾞ "	

	xSql = xSql & " UNION "	
	xSql = xSql & " SELECT "	
	xSql = xSql & "      地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,地区_休日期間 AS 休日期間 "	
	xSql = xSql & "     ,明細ﾌﾗｸﾞ "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD <> 0 "	
	xSql = xSql & "   AND 店舗CD <> 0 "	
	xSql = xSql & "   AND 明細ﾌﾗｸﾞ = 1 "	
	xSql = xSql & "   AND 地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	xSql = xSql & " GROUP BY 地区CD, 地区_休日区分, 地区_発注日, 地区_休日期間, 地区_締時間, 明細ﾌﾗｸﾞ "	

    If xintUpdHyojKbn = P_CON_HYOJI_ALL Then
        '表示区分が全ての場合のみ追加
	    xSql = xSql & " UNION "	
	    xSql = xSql & " SELECT "	
	    xSql = xSql & "      0 AS 地区CD "	
	    xSql = xSql & "     ,店舗CD "	
	    xSql = xSql & "     ,店舗_休日区分 AS 休日区分 "	
	    xSql = xSql & "     ,店舗_発注日 AS 発注日 "	
	    xSql = xSql & "     ,店舗_締時間 AS 締時間 "	
	    xSql = xSql & "     ,店舗_休日期間 AS 休日期間 "	
	    xSql = xSql & "     ,明細ﾌﾗｸﾞ "	
	    xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	    xSql = xSql & " WHERE SESSIONID = ? "	
	    xSql = xSql & "   AND 作成日時 = ? "	
	    xSql = xSql & "   AND 企業CD = ? "
	    xSql = xSql & "   AND 地区CD <> 0 "	
	    xSql = xSql & "   AND 店舗CD <> 0 "	
	    xSql = xSql & "   AND 明細ﾌﾗｸﾞ = 2 "	
    	xSql = xSql & "   AND 店舗_更新ﾌﾗｸﾞ = 1 "	
	    Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	    xSql = xSql & " GROUP BY 店舗CD, 店舗_休日区分, 店舗_発注日, 店舗_休日期間, 店舗_締時間, 明細ﾌﾗｸﾞ "	
    End If

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xWM_TblCnt, xWM_TblList, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
	    objConn.RollbackTrans
    	Set xParameterList = Nothing
    	Exit Sub

	Case SQL_DATA_NONE
	    '登録対象なしの場合は処理終了
	    Set xParameterList = Nothing
	    objConn.CommitTrans
    	Exit Sub

	Case Else
		'SQL_SUCCESS
        xParameterList.Clear()
	End Select

	'データ登録
	If xWM_TblCnt > 0 Then
	    For xIdx = 0 To UBound(xWM_TblList, 2)
            If xintSetteiKbn = P_CON_SETTEI_HAISO Then
                '配送設定
                If ISNULL(xWM_TblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) = False Then
                    If CInt(xWM_TblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) <> 9 Then
    	                xstrShiteibi_Wk = xstrShiteibi

                        For  xIdxKikan = 0 To CInt(xWM_TblList(P_CON_COL_UPD_KYUJITU_KIKAN, xIdx))
                            xSql = ""	
                            xSql = xSql & " INSERT INTO M_配送ｶﾚﾝﾀﾞ ("	
                            xSql = xSql & "      企業CD "	
                            xSql = xSql & "     ,配送部門CD "	
                            xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
                            xSql = xSql & "     ,納品日 "	
                            xSql = xSql & "     ,地区CD "	
                            xSql = xSql & "     ,店舗CD "	
                            xSql = xSql & "     ,発注日 "	
                            xSql = xSql & "     ,ﾕｰｻﾞID "	
                            xSql = xSql & "     ,更新日付 "	
                            xSql = xSql & " ) VALUES ( "
                            xSql = xSql & "      ? "	
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                            Call xParameterList.AddNumeric(xintHaisoBumonCD, 8, 0)	    '配送部門CD:Numeric(8, 0)
                            Call xParameterList.AddNumeric(xintHaisoPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        	                Call xParameterList.AddVarchar(xstrShiteibi_Wk, 10)         '納品日
	                        Select Case CInt(xWM_TblList(P_CON_COL_UPD_MEISAI_FLG, xIdx))
	                        Case 0  '全地区
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,0 "	
	                        Case 1  '地区
                                xSql = xSql & "     ,? "	
                                xSql = xSql & "     ,0 "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
	                        Case 2  '店舗
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,? "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)
	                        End Select
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            xSql = xSql & " ) "
        	                Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_HACCHUBI, xIdx), 10)       '発注日
        	                Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID
        	                Call xParameterList.AddVarchar(apstrInsertDate, 19)         'システム日付
                            
                            'INSERT実行
                            If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            	                objConn.RollbackTrans
	                            Set xParameterList = Nothing
                                Exit Sub
                            Else
                	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                                xParameterList.Clear()
                            End If
                            
                            '指定日を+1日
                            xstrShiteibi_Wk = DateAdd("d", 1, xstrShiteibi_Wk)
        	            Next

                        '締時間設定
                        If ISNULL(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx)) = False Then
                            xSql = ""	
                            xSql = xSql & " INSERT INTO M_発注締時間配送 ("	
                            xSql = xSql & "      企業CD "	
                            xSql = xSql & "     ,配送部門CD "	
                            xSql = xSql & "     ,地区CD "	
                            xSql = xSql & "     ,店舗CD "	
                            xSql = xSql & "     ,発注曜日 "	
                            xSql = xSql & "     ,発注日 "	
                            xSql = xSql & "     ,当日納品区分 "	
                            xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
                            xSql = xSql & "     ,発注締時間 "	
                            xSql = xSql & "     ,ﾕｰｻﾞID "	
                            xSql = xSql & "     ,更新日付 "	
                            xSql = xSql & " ) VALUES ( "	
                            xSql = xSql & "      ? "	
                            xSql = xSql & "     ,? "
                            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                            Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
	                        Select Case CInt(xWM_TblList(P_CON_COL_UPD_MEISAI_FLG, xIdx))
	                        Case 0  '全地区
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,0 "	
	                        Case 1  '地区
                                xSql = xSql & "     ,? "	
                                xSql = xSql & "     ,0 "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
	                        Case 2  '店舗
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,? "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)
	                        End Select
                            xSql = xSql & "     ,0 "    '発注曜日：0固定	
                            xSql = xSql & "     ,? "	
        	                Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_HACCHUBI, xIdx), 10)            '指定日
                            xSql = xSql & "     ,0 "	'当日納品区分：0固定
                            xSql = xSql & "     ,? "	
                            xSql = xSql & "     ,? "	
                            xSql = xSql & "     ,? "	
                            xSql = xSql & "     ,? "
                            xSql = xSql & " ) "
                            Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
        	                Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx), 5)      '締時間
        	                Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID
        	                Call xParameterList.AddVarchar(apstrInsertDate, 19)         'システム日付
                            
                            'INSERT実行
                            If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            	                objConn.RollbackTrans
	                            Set xParameterList = Nothing
                                Exit Sub
                            Else
                	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                                xParameterList.Clear()
                            End If
    	                End If
	                End If
                End If
            Else
                '締時間設定
                If ISNULL(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx)) = False Then
                    xSql = ""	
                    xSql = xSql & " INSERT INTO M_発注締時間配送 ("	
                    xSql = xSql & "      企業CD "	
                    xSql = xSql & "     ,配送部門CD "	
                    xSql = xSql & "     ,地区CD "	
                    xSql = xSql & "     ,店舗CD "	
                    xSql = xSql & "     ,発注曜日 "	
                    xSql = xSql & "     ,発注日 "	
                    xSql = xSql & "     ,当日納品区分 "	
                    xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
                    xSql = xSql & "     ,発注締時間 "	
                    xSql = xSql & "     ,ﾕｰｻﾞID "	
                    xSql = xSql & "     ,更新日付 "	
                    xSql = xSql & " ) VALUES ( "	
                    xSql = xSql & "      ? "	
                    xSql = xSql & "     ,? "
                    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
                    Select Case CInt(xWM_TblList(P_CON_COL_UPD_MEISAI_FLG, xIdx))
                    Case 0  '全地区
                        xSql = xSql & "     ,0 "	
                        xSql = xSql & "     ,0 "	
                    Case 1  '地区
                        xSql = xSql & "     ,? "	
                        xSql = xSql & "     ,0 "	
                        Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                    Case 2  '店舗
                        xSql = xSql & "     ,0 "	
                        xSql = xSql & "     ,? "	
                        Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)
                    End Select
                    xSql = xSql & "     ,0 "    '発注曜日：0固定	
                    xSql = xSql & "     ,? "	
    	            Call xParameterList.AddVarchar(xstrShiteibi, 10)        '発注日
                    xSql = xSql & "     ,0 "	'当日納品区分：0固定
                    xSql = xSql & "     ,? "	
                    xSql = xSql & "     ,? "	
                    xSql = xSql & "     ,? "	
                    xSql = xSql & "     ,? "
                    xSql = xSql & " ) "
                    Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    	            Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx), 5)      '締時間
    	            Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID
    	            Call xParameterList.AddVarchar(apstrInsertDate, 19)         'システム日付
                    
                    'INSERT実行
                    If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
	                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        	            objConn.RollbackTrans
                        Set xParameterList = Nothing
                        Exit Sub
                    Else
        	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                        xParameterList.Clear()
                    End If
                End If
            End If
        Next
    End If
    
	Set xParameterList = Nothing
	objConn.CommitTrans
	
End Sub

Sub asCreateHTML_UpdateMessage()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_ErrorLayer()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************

Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
    <div id="idUpdateMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	    <div class="forMessage" id="spanJyokenMessageUpdate" style="width:900px; text-align:center;"></div>
    </div>

    <input type="hidden" id="hidUpdateSearchResult" value="<% = apintDefault_ErrCd %>" />
<%	
End Sub

%>
