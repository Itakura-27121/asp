<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf460/const.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'*              : Rev 16.5.23 営業所CD=0のデータが登録されないよう修正 by 森川
'************************************************************************
	'■変数宣言		
	
	Dim aplngShiireCd       '選択仕入先コード
	Dim apintUpdate		    '検索処理結果	
	Dim apstrDateTime       '作成日時	
	'Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx
		
	'POSTされた値を取得
	'※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'※無い場合、BASP21は不要です
On Error Resume Next
	'Set objBASP = Server.CreateObject("BASP21")
	aplngShiireCd   = cfRequestToCLng("lngShiire", 0)
	apstrLogName	= cfRequestToCStr("strLogName")
	apstrDateTime   = cfRequestToCStr("strTime")
	'Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' 値取得
	'--------------------------------------------------------	
	apstrSessionID = session.SessionID	
	apintUpdate = P_CON_MEISAI_UPDATE_SUCCESS
		
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
		
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If Not cfConnectDatabase Then
		Response.End
	End If	
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------	
	Call asMeisai_Update_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintUpdate
	Case P_CON_MEISAI_UPDATE_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_UPDATE_SUCCESS	'検索成功
		Response.Write("success")
	End Select


'************************************************************************
'*  関数名　　: Sub asMeisai_Update_ajaxMain()
'*  版数　　　: 001
'*  機能概要　: 明細情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'************************************************************************
Sub asMeisai_Update_ajaxMain()
    
    '▼▼トランザクションの開始▼▼
    objConn.begintrans
    
    '--------------------------------------------------------
	' マスタ更新（DELETE)
	'--------------------------------------------------------
    If Not afDelete_Masta() Then
        objConn.RollbackTrans
		Exit Sub
	End If
    
    '--------------------------------------------------------
	' マスタ更新（INSERT)
	'--------------------------------------------------------
	If Not afInsert_Masta() Then
	    objConn.RollbackTrans
		Exit Sub
	End If
	
	objConn.committrans
	'▲▲トランザクションの開始▲▲
	
End Sub

'************************************************************************
'*  関数名　　: Function afDelete_Masta()
'*  版数　　　: 001
'*  機能概要　: マスタ削除
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　: 更新区分:3 かつ 更新後営業所CD:0のデータは削除しない
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'*            : Rev 16.5.23 営業所CD=0のデータが登録されないよう修正 by 森川
'************************************************************************
Function afDelete_Masta()
    afDelete_Masta = false
    Set xParameterList = New ParameterList
    
    '【DELETE】
    xSql = "DELETE FROM [M_仕入先営業所設定] "
    
	'【WHERE】
	xSql = xSql & " WHERE "
	xSql = xSql & " EXISTS( "
	xSql = xSql & "     SELECT *"
	xSql = xSql & "     FROM [WM_店舗営業所設定] "
	xSql = xSql & "     WHERE [WM_店舗営業所設定].[SESSIONID] = ? "
	    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & "      AND  [WM_店舗営業所設定].[作成日時] = ? "
	    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & "      AND  ([WM_店舗営業所設定].[更新区分] = 2 OR [WM_店舗営業所設定].[更新区分] = 3) "
    xSql = xSql & "      AND NOT([WM_店舗営業所設定].[更新区分] = 3 AND [WM_店舗営業所設定].[更新後営業所CD] = 0) "
	xSql = xSql & "      AND  [WM_店舗営業所設定].[企業CD] = [M_仕入先営業所設定].[企業CD] "
	xSql = xSql & "      AND  [WM_店舗営業所設定].[店舗CD] = [M_仕入先営業所設定].[店舗CD] "	
	xSql = xSql & " ) "
	xSql = xSql & " AND  [M_仕入先営業所設定].[仕入先CD] = ? "
	Call xParameterList.AddNumeric(aplngShiireCd,8,0)	        '選択仕入先CD…Numeric(8,0)
	
	'----------------------------------------------
	' DELETE実行
	'----------------------------------------------
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afDelete_Masta(h_meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		apintUpdate = P_CON_MEISAI_UPDATE_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afDelete_Masta = True
End Function


'************************************************************************
'*  関数名　　: Function afInsert_Masta()
'*  版数　　　: 001
'*  機能概要　: マスタに追加
'*  引数　　　: 無し
'*  戻り値　　: true/false 成功/失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.3.13 新規作成 by 原田
'*            : Rev 16.5.23 営業所CD=0のデータが登録されないよう修正 by 森川
'************************************************************************
Function afInsert_Masta()
    afInsert_Masta = false
    Set xParameterList = New ParameterList
    
    '【INSERT】
    xSql = " INSERT INTO [M_仕入先営業所設定] ( "
    xSql = xSql & " 企業CD, "
    xSql = xSql & " 仕入先CD, "
    xSql = xSql & " 店舗CD, "
    xSql = xSql & " 営業所CD, "
    xSql = xSql & " ﾕｰｻﾞID, "
    xSql = xSql & " 更新日付 "
    xSql = xSql & " )"
    
	'【SELECT】
	xSql = xSql & " SELECT "
	xSql = xSql & " [WM_店舗営業所設定].[企業CD], "
	xSql = xSql & " ?, "
	    Call xParameterList.AddNumeric(aplngShiireCd,8,0)	        '選択仕入先CD…Numeric(8,0)
	xSql = xSql & " [WM_店舗営業所設定].[店舗CD], "
	xSql = xSql & " [WM_店舗営業所設定].[更新後営業所CD], "
	xSql = xSql & " ?, "
	    Call xParameterList.AddVarchar(apstrLogonUserId,8)          'ﾕｰｻﾞID：Varchar(8)
	xSql = xSql & " ? "
	    Call xParameterList.AddVarchar(cfSetDatetime(),19)          '作成日時(現在時刻)…Varchar(19)
	  
	'【FROM】
	xSql = xSql & " FROM [WM_店舗営業所設定] "
		
	'【WHERE】
	xSql = xSql & " WHERE [WM_店舗営業所設定].[SESSIONID] = ? "
	    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONID：Varchar(20)
	xSql = xSql & "  AND  [WM_店舗営業所設定].[作成日時] = ? "
	    Call xParameterList.AddVarchar(apstrDateTime,19)            '作成日時…Varchar(19)
	xSql = xSql & "  AND  ([WM_店舗営業所設定].[更新区分] = 1 OR [WM_店舗営業所設定].[更新区分] = 3) "	
    xSql = xSql & "  AND  [WM_店舗営業所設定].[更新後営業所CD] <> 0 "
	
	'----------------------------------------------
	' INSERT実行
	'----------------------------------------------
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afInsert_Masta(h_meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		apintUpdate = P_CON_MEISAI_UPDATE_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afInsert_Masta = True
End Function
%>
