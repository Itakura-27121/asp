<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiftPatternData_ajax.asp
'*  機能概要        : シフトパターンマスタのデータを取得する
'*  備考            : 
'*  更新履歴        : Rev 14.10.27 新規作成 No.14_003 勤怠シフト３次 by tamura
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xintSelTenpo			'選択旧店舗(選択無し時0)
	Dim xintSelNewTenpo			'選択新店舗(選択無し時0)
	Dim xintDisplaySetting 		'表示制御設定
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintSelTenpo                = cfRequestToCInt("intSelTenpo", 0)
	xintSelNewTenpo             = cfRequestToCInt("intSelNewTenpo", 0)
	xintDisplaySetting          = cfRequestToCInt("intDisplaySetting", 0)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	If xlngSelKigyoCd = 0 Then
	    xlngSelKigyoCd = xlngLogonKigyoCd
	End If
	'--------------------------------------------------------
	' 表示シフトパターンリスト取得
	'--------------------------------------------------------
	If xintSelTenpo <> 0 Then
	    'DB接続
	    If Not(cfConnectDatabase) Then
		    Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiftPatternData_ajax.asp):" & err.Description, "Error", "selectbox_param")
		    Response.End()
	    End If
    	
	    Set xParameterList = New ParameterList
	    '■■旧所属店舗設定■■
	    xSql = "SELECT"
	    xSql = xSql & " 優先順位"
	    xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
	    xSql = xSql & ",[表示順]"
	    xSql = xSql & ",[新旧店舗設定]"
	    xSql = xSql & ",[開始時刻]"
	    xSql = xSql & ",[終了時刻]"
	    xSql = xSql & ",[休憩開始時刻1]"
	    xSql = xSql & ",[休憩終了時刻1]"
	    xSql = xSql & ",[休憩開始時刻2]"
	    xSql = xSql & ",[休憩終了時刻2]"
	    xSql = xSql & ",[休憩開始時刻3]"
	    xSql = xSql & ",[休憩終了時刻3]"
	    xSql = xSql & " FROM (SELECT"
	    xSql = xSql & " DENSE_RANK() OVER(ORDER BY ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ) AS 優先順位"
	    xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
	    xSql = xSql & ",[企業CD]"
	    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
	    xSql = xSql & ",[表示順]"
	    xSql = xSql & ",[新旧店舗設定]"
	    xSql = xSql & ",[開始時刻]"
	    xSql = xSql & ",[終了時刻]"
	    xSql = xSql & ",[休憩開始時刻1]"
	    xSql = xSql & ",[休憩終了時刻1]"
	    xSql = xSql & ",[休憩開始時刻2]"
	    xSql = xSql & ",[休憩終了時刻2]"
	    xSql = xSql & ",[休憩開始時刻3]"
	    xSql = xSql & ",[休憩終了時刻3]"
	    xSql = xSql & " FROM ("
	    
	    '◆店舗設定
	    xSql = xSql & " SELECT"
	    xSql = xSql & " 1 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
	    xSql = xSql & ",1 AS 新旧店舗設定"
	    xSql = xSql & ",[開始時刻]"
	    xSql = xSql & ",[終了時刻]"
	    xSql = xSql & ",[休憩開始時刻1]"
	    xSql = xSql & ",[休憩終了時刻1]"
	    xSql = xSql & ",[休憩開始時刻2]"
	    xSql = xSql & ",[休憩終了時刻2]"
	    xSql = xSql & ",[休憩開始時刻3]"
	    xSql = xSql & ",[休憩終了時刻3]"
	    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
	    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
	    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = ?"
	    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = 0"
	    If xintDisplaySetting = 1 Then
	        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
	    End If
	    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	    Call xParameterList.AddNumeric(xintSelTenpo, 4, 0)		'店舗CD…Numeric(4, 0)
	    
	    '◆業態設定
		xSql = xSql & " UNION ALL"
	    xSql = xSql & " SELECT"
	    xSql = xSql & " 3 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
	    xSql = xSql & ",1 AS 新旧店舗設定"
	    xSql = xSql & ",[開始時刻]"
	    xSql = xSql & ",[終了時刻]"
	    xSql = xSql & ",[休憩開始時刻1]"
	    xSql = xSql & ",[休憩終了時刻1]"
	    xSql = xSql & ",[休憩開始時刻2]"
	    xSql = xSql & ",[休憩終了時刻2]"
	    xSql = xSql & ",[休憩開始時刻3]"
	    xSql = xSql & ",[休憩終了時刻3]"
	    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
	    xSql = xSql & " LEFT JOIN [M_店舗]"
	    xSql = xSql & " ON  [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = [M_店舗].[企業CD]"
	    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = [M_店舗].[業態CD]"
	    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
	    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
	    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = 0"
	    If xintDisplaySetting = 1 Then
	        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
	    End If
	    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	    Call xParameterList.AddNumeric(xintSelTenpo, 4, 0)		'店舗CD…Numeric(4, 0)
	    
	    '◆企業設定
		xSql = xSql & " UNION ALL"
	    xSql = xSql & " SELECT"
	    xSql = xSql & " 4 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
	    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
	    xSql = xSql & ",1 AS 新旧店舗設定"
	    xSql = xSql & ",[開始時刻]"
	    xSql = xSql & ",[終了時刻]"
	    xSql = xSql & ",[休憩開始時刻1]"
	    xSql = xSql & ",[休憩終了時刻1]"
	    xSql = xSql & ",[休憩開始時刻2]"
	    xSql = xSql & ",[休憩終了時刻2]"
	    xSql = xSql & ",[休憩開始時刻3]"
	    xSql = xSql & ",[休憩終了時刻3]"
	    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
	    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
	    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = 0"
	    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = 0"
	    If xintDisplaySetting = 1 Then
	        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
	    End If
	    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	    
	    xSql = xSql & ") AS ｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ "
	    xSql = xSql & ") AS 優先順位付きｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ_旧所属店舗 "
	    xSql = xSql & " WHERE 優先順位 = 1 "
	    
	    '■■新所属店舗設定■■
	    If xintSelNewTenpo <> 0 Then
		    xSql = xSql & " UNION ALL"
		    xSql = xSql & " SELECT"
		    xSql = xSql & " 優先順位"
		    xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[企業CD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[表示順]"
		    xSql = xSql & ",[新旧店舗設定]"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM (SELECT"
		    xSql = xSql & " DENSE_RANK() OVER(ORDER BY ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ) AS 優先順位"
		    xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[企業CD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[表示順]"
		    xSql = xSql & ",[新旧店舗設定]"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM ("
		    
		    '◆店舗設定
		    xSql = xSql & " SELECT"
		    xSql = xSql & " 1 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
		    xSql = xSql & ",2 AS 新旧店舗設定"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
		    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = 0"
		    If xintDisplaySetting = 1 Then
		        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
		    End If
		    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		    Call xParameterList.AddNumeric(xintSelNewTenpo, 4, 0)	'店舗CD…Numeric(4, 0)
		    
		    '◆業態設定
			xSql = xSql & " UNION ALL"
		    xSql = xSql & " SELECT"
		    xSql = xSql & " 3 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
		    xSql = xSql & ",2 AS 新旧店舗設定"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
		    xSql = xSql & " LEFT JOIN [M_店舗]"
		    xSql = xSql & " ON  [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = [M_店舗].[企業CD]"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = [M_店舗].[業態CD]"
		    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
		    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = 0"
		    If xintDisplaySetting = 1 Then
		        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
		    End If
		    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		    Call xParameterList.AddNumeric(xintSelNewTenpo, 4, 0)	'店舗CD…Numeric(4, 0)
		    
		    '◆企業設定
			xSql = xSql & " UNION ALL"
		    xSql = xSql & " SELECT"
		    xSql = xSql & " 4 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
		    xSql = xSql & ",2 AS 新旧店舗設定"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
		    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = 0"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = 0"
		    If xintDisplaySetting = 1 Then
		        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
		    End If
		    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		    
		    xSql = xSql & ") AS ｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ "
		    xSql = xSql & ") AS 優先順位付きｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ_新所属店舗 "
		    xSql = xSql & " WHERE 優先順位 = 1 "
		    xSql = xSql & "   AND NOT EXISTS ("
		    
		    '旧店舗設定と同じシフトパターンの場合は、省く。
			'実際は、企業設定、業態設定、FCジー準拠設定が考えられる
		    xSql = xSql & "SELECT"
		    xSql = xSql & " 優先順位"
		    xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[企業CD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[表示順]"
		    xSql = xSql & ",[新旧店舗設定]"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM (SELECT"
		    xSql = xSql & " DENSE_RANK() OVER(ORDER BY ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ) AS 優先順位"
		    xSql = xSql & ",ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[企業CD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[表示順]"
		    xSql = xSql & ",[新旧店舗設定]"
		    xSql = xSql & " FROM ("
		    
		    '◆店舗設定
		    xSql = xSql & " SELECT"
		    xSql = xSql & " 1 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
		    xSql = xSql & ",1 AS 新旧店舗設定"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
		    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = 0"
		    If xintDisplaySetting = 1 Then
		        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
		    End If
		    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		    Call xParameterList.AddNumeric(xintSelTenpo, 4, 0)		'店舗CD…Numeric(4, 0)
		    
		    '◆業態設定
			xSql = xSql & " UNION ALL"
		    xSql = xSql & " SELECT"
		    xSql = xSql & " 3 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
		    xSql = xSql & ",1 AS 新旧店舗設定"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
		    xSql = xSql & " LEFT JOIN [M_店舗]"
		    xSql = xSql & " ON  [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = [M_店舗].[企業CD]"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = [M_店舗].[業態CD]"
		    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
		    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = 0"
		    If xintDisplaySetting = 1 Then
		        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
		    End If
		    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		    Call xParameterList.AddNumeric(xintSelTenpo, 4, 0)		'店舗CD…Numeric(4, 0)
		    
		    '◆企業設定
			xSql = xSql & " UNION ALL"
		    xSql = xSql & " SELECT"
		    xSql = xSql & " 4 AS ｼﾌﾄﾊﾟﾀｰﾝｸﾞﾙｰﾌﾟ"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ略称]"
		    xSql = xSql & ",[M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示順]"
		    xSql = xSql & ",1 AS 新旧店舗設定"
		    xSql = xSql & ",[開始時刻]"
		    xSql = xSql & ",[終了時刻]"
		    xSql = xSql & ",[休憩開始時刻1]"
		    xSql = xSql & ",[休憩終了時刻1]"
		    xSql = xSql & ",[休憩開始時刻2]"
		    xSql = xSql & ",[休憩終了時刻2]"
		    xSql = xSql & ",[休憩開始時刻3]"
		    xSql = xSql & ",[休憩終了時刻3]"
		    xSql = xSql & " FROM [M_ｼﾌﾄﾊﾟﾀｰﾝ]"
		    xSql = xSql & " WHERE [M_ｼﾌﾄﾊﾟﾀｰﾝ].[企業CD] = ?"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[店舗CD] = 0"
		    xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[業態CD] = 0"
		    If xintDisplaySetting = 1 Then
		        xSql = xSql & " AND [M_ｼﾌﾄﾊﾟﾀｰﾝ].[表示制御区分] = 0"    
		    End If
		    Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		    
		    xSql = xSql & ") AS ｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ "
		    xSql = xSql & ") AS 優先順位付きｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ_旧所属店舗 "
		    xSql = xSql & " WHERE 優先順位 = 1 "
			
			xSql = xSql & " AND 優先順位付きｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ_新所属店舗.企業CD  = 優先順位付きｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ_旧所属店舗.企業CD "
			xSql = xSql & " AND 優先順位付きｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ_新所属店舗.ﾊﾟﾀｰﾝCD = 優先順位付きｼﾌﾄﾊﾟﾀｰﾝﾃﾞｰﾀ_旧所属店舗.ﾊﾟﾀｰﾝCD "
			xSql = xSql & " )"
	    End If
	    xSql = xSql & " ORDER BY"
	    xSql = xSql & " 新旧店舗設定"
	    xSql = xSql & ",[表示順]"
	    xSql = xSql & ",[開始時刻]"
	    xSql = xSql & ",[終了時刻]"
	    xSql = xSql & ",[ﾊﾟﾀｰﾝCD]"
	    'SQL実行
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShiftPatternData_ajax.asp)", "selectbox_param", xblnDebugMode)
		Case SQL_NG
		    Set xParameterList = Nothing
		    Call cfCloseDatabase
		    Response.End()
	    Case SQL_DATA_NONE
		    Set xParameterList = Nothing
		    Call cfCloseDatabase
			Response.Clear()
			Response.ContentType = "text/html"
			Response.Charset = "Shift_JIS"
		    Response.Write "{" & afWrapStr("xResultCount")     & ":0}"
		    Response.End()
	    End Select
	    Set xParameterList = Nothing
	    'DB接続解除
	    Call cfCloseDatabase
	End If
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Response.Write "{" & afWrapStr("xResultCount")     & ":" & xDataListCnt
	Response.Write "," & afWrapStr("shiftPatternData") & ":"
	
    Response.Write "["
    If xDataListCnt > 0 Then
        For xIdx = 0 To xDataListCnt - 1
            If xIdx > 0 Then
                Response.Write ","
            End If
            Response.Write "{" & afWrapStr("shiftPatternCode")     & ":" & afWrapVal(xDataListTbl(3, xIdx))
            Response.Write "," & afWrapStr("shiftPatternMeisho") & ":" & afWrapStr(xDataListTbl(4, xIdx))
            Response.Write "," & afWrapStr("shiftPatternRyakusho") & ":" & afWrapStr(xDataListTbl(5, xIdx))
            Response.Write "," & afWrapStr("shiftStartTime") & ":" & afWrapStr(xDataListTbl(8, xIdx))
            Response.Write "," & afWrapStr("shiftEndTime") & ":" & afWrapStr(xDataListTbl(9, xIdx))
            Response.Write "," & afWrapStr("restStartTime1") & ":" & afWrapStr(xDataListTbl(10, xIdx))
            Response.Write "," & afWrapStr("restEndTime1") & ":" & afWrapStr(xDataListTbl(11, xIdx))
            Response.Write "," & afWrapStr("restStartTime2") & ":" & afWrapStr(xDataListTbl(12, xIdx))
            Response.Write "," & afWrapStr("restEndTime2") & ":" & afWrapStr(xDataListTbl(13, xIdx))
            Response.Write "," & afWrapStr("restStartTime3") & ":" & afWrapStr(xDataListTbl(14, xIdx))
            Response.Write "," & afWrapStr("restEndTime3") & ":" & afWrapStr(xDataListTbl(15, xIdx))
            Response.Write "}" & vbCrLf
        Next
    End If
    Response.Write "]"
    Response.Write "}" & vbCrLf

Function afWrapStr(ByVal vStr)
    afWrapStr = """" & vStr & """"
End Function
Function afWrapVal(ByVal vStr)
    afWrapVal = vStr
End Function
%>
