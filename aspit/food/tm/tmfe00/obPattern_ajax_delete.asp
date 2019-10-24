<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmfe00/const.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/obPattern_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: obPattern_ajax_delete.asp
'*  機能概要	: ＯＢ登録パターン明細画面の削除ajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim xblnResult
	
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	apstrLogName							= cfRequestToCStr("strLogName")
	apintObPatternDetail_Idx				= cfRequestToCInt("intIdx", 0)
	apstrObPatternDetail_PatternId			= cfRequestToCStr("strPatternId")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	xblnResult = afObPatternDetail_ajax_deleteMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
%>
<input type="hidden" id="hidObPatternDetail_ajax_delete_Result"	value="<% = cfIIf(xblnResult, "Success", "") %>" />
<input type="hidden" id="hidObPatternDetail_ajax_delete_Idx"	value="<% = apintObPatternDetail_Idx %>" />
<%
	If xblnResult Then
		Response.Write("err")
	Else
		Response.Write(apintObPatternDetail_Idx)
	End If
	
Function afObPatternDetail_ajax_deleteMain()
	
	afObPatternDetail_ajax_deleteMain = False
	
	objConn.BeginTrans
	
	'パターンの更新
	If Not afDeletePattern_ObMeisai(apstrObPatternDetail_PatternId) Then
		objConn.RollbackTrans
		Exit Function
	End If
	'リストの削除
	If Not afDeleteJyokenList_ObMeisai(apstrObPatternDetail_PatternId) Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	objConn.CommitTrans
	
	afObPatternDetail_ajax_deleteMain = True
	
End Function
%>
