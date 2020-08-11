<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="sql_controler.asp"-->
<!--#INCLUDE FILE="jyoken/include.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名  : ajax_execute_search_display.asp
'*  機能概要    : 検索実行のajax処理(表示用)
'*  備考        :
'*  更新履歴    : Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 13.9.26  パラメータ化クエリ導入 by 吉村
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSqlControler
	Dim xSql
	Dim xParameterList
	Dim xSqlCommon
	Dim xTempCnt
	Dim xTempTbl()
	Dim xCount
	Dim xNoDataCount
	Dim xOrder
	Dim xShiteiCodeKbn
	Dim xMakeSqlFlg
	Dim xGroupCd
	'POST値保持用変数
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xstrKaikeiTanni
	Dim xintMeisaiKubun
	Dim xstrSearchTarget
	Dim xstrOrderKubun
	Dim xstrOrderTarget
	Dim xintJyokenId
	Dim xblnWorkDeleteFlag
	Dim xblnWorkInitFlag
	'パフォーマンス調査用変数
	Dim xTimer
	
On Error Resume Next
	
	'POSTされた値を取得
	xstrSessionId      = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime   = Trim(CStr(Request("hidWorkDateTime")))
	xstrKaikeiTanni    = Trim(CStr(Request("hidKaikeiTanni")))
	xintMeisaiKubun    = CInt(Trim(CStr(Request("hidMeisaiKubun"))))
	xstrSearchTarget   = Trim(CStr(Request("hidSearchTarget")))
	xstrOrderKubun     = Trim(CStr(Request("hidOrderKubun")))
	xstrOrderTarget    = Trim(CStr(Request("hidOrderTarget")))
	xintJyokenId       = CInt(Trim(CStr(Request("hidJyokenId"))))
	xblnWorkDeleteFlag = (Trim(CStr(Request("hidWorkDeleteFlag"))) = "1")
	xblnWorkInitFlag   = (Trim(CStr(Request("hidWorkInitFlag"))) = "1")
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Response.End
	End If
	
	
	'----------------------------------------------
	' 入力された検索条件の登録処理を行う
	'   ※検索IDが0以上の場合のみ登録処理を行う
	'----------------------------------------------
	If xintJyokenId > 0 Then
		If Not afRegistWorkJyoken(xstrSessionId, xstrWorkDateTime, xintJyokenId)  Then
			Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):検索条件登録失敗", "Error", SESSION("PROCID"))	
			Call asReturn(-99)
		End If
	End If
	
	
	'----------------------------------------------
	' グループコードを取得する
	'----------------------------------------------
	xGroupCd = ""
	If xintJyokenId > 0 Then
		'ワーク登録時に取得したグループコードを変数に保持
		xGroupCd = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GROUP_CD, 0)
	Else
		'ワーク未登録時はマスタから直接取得
		xGroupCd = afGetGroupCd(xstrKaikeiTanni)
	End If
	
	
	'----------------------------------------------
	' ワークデータ初期化
	'----------------------------------------------
	xSql = ""
	If xblnWorkDeleteFlag Then
		'ワーク削除フラグがたっている場合、ワークデータを削除する
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM WM_DFS検索結果"
		xSql = xSql & " WHERE SESSIONID = ?"
		xSql = xSql & "   AND 作成日時 = ?"
	ElseIf xblnWorkInitFlag Then
		'ワークデータの表示順を初期化する
		xSql = xSql & "UPDATE WM_DFS検索結果"
		xSql = xSql & "   SET 表示順   = 0"
		xSql = xSql & "  FROM WM_DFS検索結果"
		xSql = xSql & " WHERE SESSIONID = ?"
		xSql = xSql & "   AND 作成日時 = ?"
	End If
	'SQL実行
	If xSql <> "" Then
		Set xParameterList = New ParameterList
		Call xParameterList.AddVarchar(xstrSessionId, 20)		'SESSIONID:Varchar(20)
		Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時:Varchar(19)
		xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
		If Not cfExecSql_Param(xSql, xParameterList, xCount, "ワークデータ初期化(ajax_execute_search_display.asp)", SESSION("PROCID"), apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Call asReturn(-99)
		End If
		Set xParameterList = Nothing
	End If
	
    Set xSqlControler = New SqlControler

	xCount = 0
    xNoDataCount = 0
    If CLng(xstrOrderTarget) = P_CON_HYOJIJUN_SHITEI_CODE Then
        'JAN,KK,JI,メーカー商品でそれぞれ絞込んだデータをINSERTするため、ループ
        For xShiteiCodeKbn = 1 To 4
            If Not afChkMakeSqlFlg(xShiteiCodeKbn) Then
                Call asReturn(-99)
            End If

            If xMakeSqlFlg Then
                If Not afInsertWorkData() Then
                    Call asReturn(-99)
                End If
            End If
        Next

        If xintMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
	        '----------------------------------------------
	        ' 該当無し行のワーク登録
	        '----------------------------------------------    
            If xblnWorkDeleteFlag Then
                If Not InsertWorkNothingData() Then
                    Call asReturn(-99)
                End If
            End If
        End If
    
    Else
        xShiteiCodeKbn = 0
        If Not afInsertWorkData() Then
            Call asReturn(-99)
        End If
    End If

	'--------------------------------------------------
	' 表示可能明細数オーバーチェック(再チェック)
	'--------------------------------------------------
	If xCount + xNoDataCount > P_CON_MAX_MEISAI_COUNT Then
        If CLng(xstrOrderTarget) <> P_CON_HYOJIJUN_SHITEI_CODE Then
		    '明細表示限度数をオーバーしている場合、正確な件数を取得
		    xSql = xSqlControler.Sql_SelectCount_ForDisplay()
		    Set xParameterList = xSqlControler.ParameterList_SelectCount_ForDisplay()
		    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
		    xTimer = Timer()
		    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "件数取得(ajax_execute_search_display.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			    Case SQL_NG
				    Set xSqlControler = Nothing
				    Call asReturn(-99)
		    End Select
		    Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]件数取得　　 - " & ((Timer() - xTimer) * 1000) & "[ミリ秒]", SESSION("PROCID"), "S", Session("wk_ComCD"))
		    xCount = CLng(xTempTbl(0, 0))
		    Set xSqlControler = Nothing
        End If
		'検索結果件数を返却
		Call asReturn(xCount + xNoDataCount)
	End If
	
	
	'----------------------------------------------
	' 表示対象データのみ表示順を更新
	'----------------------------------------------
	'SQL実行
	xSql = xSqlControler.Sql_UpdateOrder_ForDisplay()
	Set xParameterList = xSqlControler.ParameterList_UpdateOrder_ForDisplay()
	xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	xTimer = Timer()
	If Not cfExecSql_Param(xSql, xParameterList, xCount, "ワーク更新(ajax_execute_search_display.asp)", SESSION("PROCID"), apblnConst_DebugMode) Then
		Set xSqlControler = Nothing
		Call asReturn(-99)
	End If
	Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]ワーク更新　 - " & ((Timer() - xTimer) * 1000) & "[ミリ秒] (" & xCount & "件)", SESSION("PROCID"), "S", Session("wk_ComCD"))
	
	
	'--------------------------------------------------
	' 表示対象データの存在チェック
	'--------------------------------------------------
	' ★表示対象データなしの場合★
	'　　⇒ 検索条件の再入力画面に遷移する
	If xCount = 0 Then
		Set xSqlControler = Nothing
		Call asReturn(-10)
	End If
	
	
	'--------------------------------------------------
	' 表示可能明細数オーバーチェック(再チェック)
	'--------------------------------------------------
	If xCount > P_CON_MAX_MEISAI_COUNT Then
		'明細表示限度数をオーバーしている場合、正確な件数を取得
		xSql = xSqlControler.Sql_SelectCount_ForDisplay()
		Set xParameterList = xSqlControler.ParameterList_SelectCount_ForDisplay()
		xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
		xTimer = Timer()
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "件数取得(ajax_execute_search_display.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xSqlControler = Nothing
				Call asReturn(-99)
		End Select
		Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]件数取得　　 - " & ((Timer() - xTimer) * 1000) & "[ミリ秒]", SESSION("PROCID"), "S", Session("wk_ComCD"))
		
		xCount = CLng(xTempTbl(0, 0))
	End If
	Set xSqlControler = Nothing
	
	
	'検索結果件数を返却
	Call asReturn(xCount)
	
%>

<%
Function afInsertWorkData()
'************************************************************************
'*  関数名      : Function afInsertWorkData() 
'*  機能概要    : 商品データのワーク登録処理
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************

    afInsertWorkData = False

	Call xSqlControler.SetEnable_ForDisplay()
	Call xSqlControler.MakeSql(xintMeisaiKubun, xstrOrderTarget, xstrOrderKubun, xstrSearchTarget, xstrSessionId, xstrWorkDateTime, Session("wk_ComCd"), xstrKaikeiTanni, xGroupCd, xShiteiCodeKbn)
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):MakeSqlエラー：" & err.Description, "Error", SESSION("PROCID"))	
		Set xSqlControler = Nothing
		Exit Function
	End If
	'----------------------------------------------
	' ワークデータ登録
	'----------------------------------------------
    If xCount <= P_CON_MAX_MEISAI_COUNT Then
	    'SQL実行
	    xSql = xSqlControler.Sql_InsertWork_ForDisplay()
	    Set xParameterList = xSqlControler.ParameterList_InsertWork_ForDisplay()
	    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	    xTimer = Timer()
	    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "ワーク登録(ajax_execute_search_display.asp)", SESSION("PROCID"), apblnConst_DebugMode) Then
		    Set xSqlControler = Nothing
		    Exit Function
	    End If
        xCount = xCount + xTempCnt
	    Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]ワーク登録　 - " & ((Timer() - xTimer) * 1000) & "[ミリ秒] (" & xCount & "件)", SESSION("PROCID"), "S", Session("wk_ComCD"))
    End If
    afInsertWorkData = True

End Function

Function InsertWorkNothingData()
'************************************************************************
'*  関数名      : Function InsertWorkNothingData() 
'*  機能概要    : 該当無しデータのワーク登録処理
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************

    InsertWorkNothingData = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " INSERT INTO WM_DFS検索結果"
    xSql = xSql & " ( SESSIONID"
    xSql = xSql & " , 作成日時"
    xSql = xSql & " , JIコード"
    xSql = xSql & " , JANコード"
    xSql = xSql & " , 自社商品コード"
    xSql = xSql & " , メーカー商品コード"
    xSql = xSql & " , JANメーカーコード"
    xSql = xSql & " , メーカーコード"
    xSql = xSql & " , カテゴリーコード_大"
    xSql = xSql & " , カテゴリーコード_中"
    xSql = xSql & " , カテゴリーコード_小"
    xSql = xSql & " , 検索条件_コード指定"  
    xSql = xSql & " , 空行ﾌﾗｸﾞ"
    xSql = xSql & " )"

    xSql = xSql & " SELECT "
    xSql = xSql & "   WM_DFS検索条件_JANコード.SESSIONID AS SESSIONID"
    xSql = xSql & " , WM_DFS検索条件_JANコード.作成日時  AS 作成日時"
    xSql = xSql & " , '' AS JIコード"
    xSql = xSql & " , WM_DFS検索条件_JANコード.JANコード AS JANコード"
    xSql = xSql & " , '' AS 自社商品コード"
    xSql = xSql & " , '' AS メーカー商品コード"
    xSql = xSql & " , '' AS JANメーカーコード"
    xSql = xSql & " , '' AS メーカーコード"
    xSql = xSql & " , '' AS カテゴリーコード_大"
    xSql = xSql & " , '' AS カテゴリーコード_中"
    xSql = xSql & " , '' AS カテゴリーコード_小"
    xSql = xSql & " , 1  AS 検索条件_コード指定"
    xSql = xSql & " , 1  AS 空行ﾌﾗｸﾞ"
    xSql = xSql & " FROM WM_DFS検索条件_JANコード WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN WM_DFS検索結果 WITH(NOLOCK)"
    xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_JANコード.SESSIONID"
    xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_JANコード.作成日時"
    xSql = xSql & " AND WM_DFS検索結果.JANコード = WM_DFS検索条件_JANコード.JANコード"
    xSql = xSql & " AND WM_DFS検索結果.検索条件_コード指定 = 1"
    xSql = xSql & " WHERE WM_DFS検索条件_JANコード.SESSIONID = ?"
    xSql = xSql & " AND WM_DFS検索条件_JANコード.作成日時 = ?"
    xSql = xSql & " AND WM_DFS検索結果.JANコード IS NULL"
	Call xParameterList.AddVarchar(xstrSessionId, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時:Varchar(19)
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT "
    xSql = xSql & "   WM_DFS検索条件_自社商品コード.SESSIONID  AS SESSIONID"
    xSql = xSql & " , WM_DFS検索条件_自社商品コード.作成日時  AS 作成日時"
    xSql = xSql & " , '' AS JIコード"
    xSql = xSql & " , '' AS JANコード"
    xSql = xSql & " , WM_DFS検索条件_自社商品コード.自社商品コード AS 自社商品コード"
    xSql = xSql & " , '' AS メーカー商品コード"
    xSql = xSql & " , '' AS JANメーカーコード"
    xSql = xSql & " , '' AS メーカーコード"
    xSql = xSql & " , '' AS カテゴリーコード_大"
    xSql = xSql & " , '' AS カテゴリーコード_中"
    xSql = xSql & " , '' AS カテゴリーコード_小"
    xSql = xSql & " , 2  AS 検索条件_コード指定"
    xSql = xSql & " , 1  AS 空行ﾌﾗｸﾞ"
    xSql = xSql & " FROM WM_DFS検索条件_自社商品コード WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN WM_DFS検索結果 WITH(NOLOCK)"
    xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_自社商品コード.SESSIONID"
    xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_自社商品コード.作成日時"
    xSql = xSql & " AND WM_DFS検索結果.自社商品コード = WM_DFS検索条件_自社商品コード.自社商品コード"
    xSql = xSql & " AND WM_DFS検索結果.検索条件_コード指定 = 2"
    xSql = xSql & " WHERE WM_DFS検索条件_自社商品コード.SESSIONID = ?"
    xSql = xSql & " AND WM_DFS検索条件_自社商品コード.作成日時 = ?"
    xSql = xSql & " AND WM_DFS検索結果.自社商品コード IS NULL"
	Call xParameterList.AddVarchar(xstrSessionId, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時:Varchar(19)
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT "
    xSql = xSql & "   WM_DFS検索条件_JIコード.SESSIONID AS SESSIONID"
    xSql = xSql & " , WM_DFS検索条件_JIコード.作成日時 AS 作成日時"
    xSql = xSql & " , WM_DFS検索条件_JIコード.JIコード AS JIコード"
    xSql = xSql & " , '' AS JANコード"
    xSql = xSql & " , '' AS 自社商品コード"
    xSql = xSql & " , '' AS メーカー商品コード"
    xSql = xSql & " , '' AS JANメーカーコード"
    xSql = xSql & " , '' AS メーカーコード"
    xSql = xSql & " , '' AS カテゴリーコード_大"
    xSql = xSql & " , '' AS カテゴリーコード_中"
    xSql = xSql & " , '' AS カテゴリーコード_小"
    xSql = xSql & " , 3  AS 検索条件_コード指定"
    xSql = xSql & " , 1  AS 空行ﾌﾗｸﾞ"
    xSql = xSql & " FROM WM_DFS検索条件_JIコード"
    xSql = xSql & " LEFT JOIN WM_DFS検索結果 WITH(NOLOCK)"
    xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_JIコード.SESSIONID"
    xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_JIコード.作成日時"
    xSql = xSql & " AND WM_DFS検索結果.JIコード = WM_DFS検索条件_JIコード.JIコード"
    xSql = xSql & " AND WM_DFS検索結果.検索条件_コード指定 = 3"
    xSql = xSql & " WHERE WM_DFS検索条件_JIコード.SESSIONID = ?"
    xSql = xSql & " AND WM_DFS検索条件_JIコード.作成日時 = ?"
    xSql = xSql & " AND WM_DFS検索結果.JIコード IS NULL"
	Call xParameterList.AddVarchar(xstrSessionId, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時:Varchar(19)
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT "
    xSql = xSql & "   WM_DFS検索条件_メーカープライベートコード.SESSIONID AS SESSIONID"
    xSql = xSql & " , WM_DFS検索条件_メーカープライベートコード.作成日時 AS 作成日時"
    xSql = xSql & " , '' AS JIコード"
    xSql = xSql & " , '' AS JANコード"
    xSql = xSql & " , '' AS 自社商品コード"
    xSql = xSql & " , WM_DFS検索条件_メーカープライベートコード.メーカープライベートコード AS メーカー商品コード"
    xSql = xSql & " , '' AS JANメーカーコード"
    xSql = xSql & " , '' AS メーカーコード"
    xSql = xSql & " , '' AS カテゴリーコード_大"
    xSql = xSql & " , '' AS カテゴリーコード_中"
    xSql = xSql & " , '' AS カテゴリーコード_小"
    xSql = xSql & " , 4  AS 検索条件_コード指定"
    xSql = xSql & " , 1  AS 空行ﾌﾗｸﾞ"
    xSql = xSql & " FROM WM_DFS検索条件_メーカープライベートコード"
    xSql = xSql & " LEFT JOIN WM_DFS検索結果 WITH(NOLOCK)"
    xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_メーカープライベートコード.SESSIONID"
    xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_メーカープライベートコード.作成日時"
    xSql = xSql & " AND WM_DFS検索結果.メーカー商品コード = WM_DFS検索条件_メーカープライベートコード.メーカープライベートコード"
    xSql = xSql & " AND WM_DFS検索結果.検索条件_コード指定 = 4"
    xSql = xSql & " WHERE WM_DFS検索条件_メーカープライベートコード.SESSIONID = ?"
    xSql = xSql & " AND WM_DFS検索条件_メーカープライベートコード.作成日時 = ?"
    xSql = xSql & " AND WM_DFS検索結果.メーカー商品コード IS NULL"
	Call xParameterList.AddVarchar(xstrSessionId, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時:Varchar(19)
	xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	If Not cfExecSql_Param(xSql, xParameterList, xNoDataCount, "該当無しデータ登録(ajax_execute_search_display.asp)", SESSION("PROCID"), apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Call asReturn(-99)
	End If
	Set xParameterList = Nothing
    InsertWorkNothingData = True

End Function


Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名      : Function asReturn() 
'*  機能概要    : 呼び出し元にコードを返却する
'*  引数        : xReturnCode：返却コード
'*  備考        : 
'*  更新履歴    : Rev 11.7.24 新規作成 by 鈴木
'************************************************************************
	'DB接続解除
	Call cfCloseDatabase
	'HTMLレスポンスの生成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Response.Write(xReturnCode)
	Response.End()
End Sub
%>