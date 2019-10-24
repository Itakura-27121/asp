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
<!--#INCLUDE FILE="jyoken/include.asp"-->
<!--#INCLUDE FILE="common_sql.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_execute_search_display.asp
'*  機能概要	: 検索実行のajax処理(表示用)
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
'*          : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim xSql
	Dim xSqlFrom
	Dim xSqlCommon
	Dim xTempCnt
	Dim xTempTbl()
	Dim xCount
	'POST値保持用変数
	Dim xstrSessionId		'SESSIONID
	Dim xstrWorkDateTime	'ワーク作成日時
	Dim xintMeisaiKubun		'出力区分[見積一覧/商品一覧]
	Dim xstrSearchTarget	'検索対象
	Dim xstrOutputTanni		'出力単位[なし/担当者別/得意先別/業態別]
	Dim xstrOutputOrder		'出力順[提出日/納価/限界利益]
	Dim xstrOrderKubun		'出力順[昇順/降順]
	Dim xintJyokenId
	Dim xblnWorkDeleteFlag
	Dim xblnWorkInitFlag
	'パフォーマンス調査用変数
	Dim xTimer
	
On Error Resume Next
	
	'POSTされた値を取得
	xstrSessionId      = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime   = Trim(CStr(Request("hidWorkDateTime")))
	xintMeisaiKubun    = CInt(Trim(CStr(Request("hidMeisaiKubun"))))
	xstrSearchTarget   = Trim(CStr(Request("hidSearchTarget")))
	xstrOutputTanni    = CInt(Trim(CStr(Request("hidOutputTanni"))))
	xstrOutputOrder    = CInt(Trim(CStr(Request("hidOutputOrder"))))
	xstrOrderKubun     = CStr(Trim(CStr(Request("hidOrderKubun"))))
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
		xTimer = Timer()
		If Not afRegistWorkJyoken(xstrSessionId, xstrWorkDateTime, xintJyokenId)  Then
			Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):検索条件登録失敗", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
		Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]検索条件登録 - " & (Timer() - xTimer) & "[秒]", SESSION("PROCID"), "S", Session("wk_ComCD"))
	End If
	
	
	'----------------------------------------------
	' ワークデータ初期化
	'----------------------------------------------
	xSql = ""
	If xblnWorkDeleteFlag Then
		'ワーク削除フラグがたっている場合、ワークデータを削除する
		xSql = xSql & "DELETE "
		xSql = xSql & "  FROM WUR_K_見積検索結果"
		xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
		xSql = xSql & "   AND 作成日時 = '" & xstrWorkDateTime & "'"
	ElseIf xblnWorkInitFlag Then
		'ワークデータの選択フラグを初期化する
		xSql = xSql & "UPDATE WUR_K_見積検索結果"
		xSql = xSql & "   SET 選択フラグ = 0"
		xSql = xSql & "  FROM WUR_K_見積検索結果"
		xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
		xSql = xSql & "   AND 作成日時  = '" & xstrWorkDateTime & "'"
	End If
	'SQL実行
	If xSql <> "" Then
		objConn.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
		objConn.execute xSql, xCount
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Call asReturn(-99)
		End If
	End If
	
	'----------------------------------------------
	' ワークデータ登録
	'----------------------------------------------
	xSql       = ""
	xSqlFrom   = ""
	xSqlCommon = ""
	If Not afCreateSql_InsertWorkTable(xstrSessionId, xstrWorkDateTime, xintMeisaiKubun, xstrSearchTarget, P_CON_MAX_MEISAI_COUNT, _
	                                   xSql, xSqlFrom, xSqlCommon, 0) Then
		Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):検索条件作成時エラー(" & err.Description & ")", "Error", SESSION("PROCID"))	
		Call asReturn(-99)
	End If
	'SQL実行
	xTimer = Timer()
	objConn.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	objConn.execute xSql, xCount
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Call asReturn(-99)
	End If
	Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]ワーク登録 - " & (Timer() - xTimer) & "[秒] (" & xCount & "件)", SESSION("PROCID"), "S", Session("wk_ComCD"))
	
	
	'--------------------------------------------------
	' 表示可能明細数オーバーチェック(再チェック)
	'--------------------------------------------------
	If xCount > P_CON_MAX_MEISAI_COUNT Then
		'明細表示限度数をオーバーしている場合、正確な件数を取得
		xSql = "SELECT COUNT(*) FROM (SELECT COUNT(*) AS 件数 " & xSqlFrom & " WHERE 1 = 1 " & xSqlCommon & ") WK_TBL"
		xTimer = Timer()
		Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afExecuteSearch(search.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
				Call asReturn(-99)
		End Select
		Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]件数取得 - " & (Timer() - xTimer) & "[秒]", SESSION("PROCID"), "S", Session("wk_ComCD"))
		xCount = CLng(xTempTbl(0, 0))
		'検索結果件数を返却
		Call asReturn(xCount)
	End If
	
	
	'----------------------------------------------
	' 表示対象データのみ表示順を更新
	'----------------------------------------------
	xSql = afCreateSql_UpdateWorkTable(xstrSessionId, xstrWorkDateTime, xintMeisaiKubun, xstrOrderKubun, xstrOutputOrder, xstrOutputTanni)
	'SQL実行
	xTimer = Timer()
	objConn.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	objConn.execute xSql, xCount
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(ajax_execute_search_display.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Call asReturn(-99)
	End If
	Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]ワーク更新 - " & (Timer() - xTimer) & "[秒] (" & xCount & "件)", SESSION("PROCID"), "S", Session("wk_ComCD"))
	
	
	'--------------------------------------------------
	' 表示対象データの存在チェック
	'--------------------------------------------------
	' ★表示対象データなしの場合★
	'　　⇒ 検索条件の再入力画面に遷移する
	If xCount = 0 And xblnWorkDeleteFlag Then
		Call asReturn(-10)
	End If
	
	
	'--------------------------------------------------
	' 表示可能明細数オーバーチェック(再チェック)
	'--------------------------------------------------
	If xCount > P_CON_MAX_MEISAI_COUNT Then
		'明細表示限度数をオーバーしている場合、正確な件数を取得
		xSql = "SELECT COUNT(*) FROM (SELECT COUNT(*) AS 件数 " & xSqlFrom & " WHERE 1 = 1 " & xSqlCommon & ") WK_TBL"
		xTimer = Timer()
		Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afExecuteSearch(search.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
				Call asReturn(-99)
		End Select
		Call csPutActionLog("debug_action_asp", "時間計測", "[" & Session.SessionID & "]件数取得 - " & (Timer() - xTimer) & "[秒]", SESSION("PROCID"), "S", Session("wk_ComCD"))
		
		xCount = CLng(xTempTbl(0, 0))
	End If
	
	
	'検索結果件数を返却
	Call asReturn(xCount)
	
%>

<%
Sub asReturn(xReturnCode)
'************************************************************************
'*  関数名　　: Function asReturn() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev12.11.6 新規作成 by 神田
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