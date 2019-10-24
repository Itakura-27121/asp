<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->	        <% 'vbScript汎用関数（任意追加機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->

<!--#INCLUDE FILE="../tff000/portal_include.asp"-->
<%
'************************************************************************
'*  ファイル名	: portal.asp
'*  機能概要	: ポータル画面を表示する
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
%>
<!-- portal.asp -->
<%

	Dim apintPortal_ErrorCd			'エラーコード

	Dim apintPortal_FcMode			'FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
	Dim apstrPortal_SessionID		'-- ｾｯｼｮﾝID
	Dim apstrPortal_UserID			'-- ﾕｰｻﾞID
	Dim apstrPortal_LogonKigyoCD	'-- ﾛｸﾞｵﾝ企業CD
	
	'-----------------------------------------------
	' セッション値の設定・チェック
	'-----------------------------------------------
	Call cfSessionSet
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
		
	'-----------------------------------------------
	' 画面表示前処理を実行
	'-----------------------------------------------
	Call asExecuteInitialProcess()
	
	'-----------------------------------------------
	' HTML出力を実行
	'-----------------------------------------------
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		Call asPortalHtml_ForSmartPhone()
	Else
		Call asPortalHtml()
	End If
	
%>

<%
Sub asExecuteInitialProcess()
'************************************************************************
'*  関数名		: Sub asExecuteInitialProcess() 
'*  機能概要	: 初期処理を実行
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
	Dim xTemp
	
	'初期化処理実行
	apintPortal_ErrorCd = 0
	apintPortal_FcMode  = CInt(Right(Session("PROCID"),1))
	
	'ﾌﾟﾛｸﾞﾗﾑIDを再セット
	SESSION("PROCID")		= "TFF00" & apintPortal_FcMode
	apstrPortal_SessionID	= SESSION("PROCID")
	
	apstrPortal_UserID			= Trim(CStr(Session("LogonId")))
	apstrPortal_LogonKigyoCD	= Trim(CStr(Session("wk_ComCd")))

	'DB接続
	If cfConnectDatabase = False Then
		apintPortal_ErrorCd = 99
		Exit Sub
	End If
	
	'小口現金基本マスタ情報を取得
	If Not afGetKoguchiSetting() Then
		Call cfCloseDatabase
		Exit Sub
	End If
				
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), False) Then
		Call cfCloseDatabase
		apintPortal_ErrorCd = 2
		Exit Sub
	End If

	'セレクトボックス存在チェック用の基点日を取得
	Call csGetGetudoDate(apstrMeisai_DefGetsudo, apintMeisai_ShimeDay, apintMeisai_GatsudoFlag, apstrMeisai_KitenDay, xTemp)

	'企業リスト存在チェック
	If Not cfIsExsistKigyoList(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), 9, apstrMeisai_KitenDay, False) Then
		Call cfCloseDatabase
		apintPortal_ErrorCd = 2
		Exit Sub
	End If

	'店舗リスト存在チェック
	If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then
		If Not afTenpoLogonCheck() Then
			Call cfCloseDatabase
			Exit Sub
		End If		
	Else
		If Not cfIsExsistTenpoList(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), 9, apstrMeisai_KitenDay, False) Then
			Call cfCloseDatabase
			apintPortal_ErrorCd = 2
			Exit Sub
		End If
	End If
	
	'DB接続解除
	Call cfCloseDatabase
		
End Sub

Function afTenpoLogonCheck()
'************************************************************************
'*  関数名		: Sub afTenpoLogonCheck() 
'*  機能概要	: 店舗ログイン時のログイン店舗存在チェック
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	
	afTenpoLogonCheck = False
	
	xSql = ""
	xSql = xSql & "SELECT 表示順"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(apintPortal_FcMode) & " WK_TBL"
	xSql = xSql & " WHERE WK_TBL.ﾛｸﾞｵﾝ企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "   AND WK_TBL.表示企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & "   AND WK_TBL.表示店舗CD = " & Trim(CStr(Session("wk_BrcCd")))

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afTenpoLogonCheck(portal.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_SUCCESS
			afTenpoLogonCheck = True
			Exit Function
	End Select

	apintPortal_ErrorCd = 2

End Function
%>

