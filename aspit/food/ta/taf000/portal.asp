<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			            <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->			        <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	        <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->	        <% 'vbScript汎用関数（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->		            <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		            <% 'javascript標準関数ファイル(スクリプト作成) %>

<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo_portal/TenpoPortalSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo_portal/TenpoPortalSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo_portal/TenpoPortalSearch_js.asp"-->

<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../taf000/portal_html.asp"-->
<!--#INCLUDE FILE="../taf000/meisai.asp"-->
<!--#INCLUDE FILE="../taf000/meisai_js.asp"-->
<!--#INCLUDE FILE="../taf000/meisai_html.asp"-->
<!--#INCLUDE FILE="../taf000/config.asp"-->
<!--#INCLUDE FILE="../taf000/config_js.asp"-->
<!--#INCLUDE FILE="../taf000/config_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: portal.asp
'*  機能概要	: ポータル画面を表示する
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*				: Rev 14.10.15 includeの見直し　by 江崎
'*              : Rev 25.9.2   V2A9-1257 売上ポータルエラー (help-14140) by 堺
'************************************************************************
	'調査ログ出力対象企業CD (help-14140)
	Const STR_LOG_KIGYO_CODE_H14140_1 = "21517803"
	Const STR_LOG_KIGYO_CODE_H14140_2 = "26510783"

	Dim apintPortal_ErrorCd			'エラーコード
	Dim apintPortal_DispMode		'表示モード(0:データ表示 1:設定画面表示 2:設定登録)
	Dim apintPortal_FcMode			'FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
	'ドリルダウン配列
	Dim apstrPortal_BackFlag
	Dim apstrPortal_DDown
	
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
'*  関数名　　: Sub asExecuteInitialProcess() 
'*  機能概要　: 初期処理を実行
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.5.6 新規作成 by 鈴木
'*            : Rev 25.9.2 V2A9-1257 売上ポータルエラー (help-14140) by 堺
'************************************************************************
	'調査ログ 
	If Trim(CStr(Session("wk_ComCd"))) = STR_LOG_KIGYO_CODE_H14140_1 Or Trim(CStr(Session("wk_ComCd"))) = STR_LOG_KIGYO_CODE_H14140_2 Then
		Call csOutputLogTxt(err.number,"調査用ログ:(portal.asp):Session('PROCID')=" & Session("PROCID"), "Debug","taf000")
	End IF

	'初期化処理実行
	apintPortal_ErrorCd = 0
	apintPortal_FcMode  = CInt(Right(Session("PROCID"),1))
	If Trim(CStr(Request("hidDispMode"))) = "" Then
		apintPortal_DispMode = 0
	Else
		apintPortal_DispMode = CInt(Trim(CStr(Request("hidDispMode"))))
	End If
	
	'ﾌﾟﾛｸﾞﾗﾑIDを再セット
	SESSION("PROCID") = "TAF00" & apintPortal_FcMode
	
	'ドリルダウン値を取得
	apstrPortal_BackFlag = Trim(CStr(Request("hidBackflg")))
	Call cfGetCookieDdown(0, 0, 0, apstrPortal_DDown)
	
	'DB接続
	If cfConnectDatabase = False Then
		apintPortal_ErrorCd = 99
		Exit Sub
	End If
	
	'表示モード別処理
	Select Case apintPortal_DispMode
		Case 0	'★ データ表示の場合
			
			'企業設定を取得
			If Not afGetKigyoSetting() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'セレクトボックスマスタデータをチェック
			If Not cfCheckSelectBoxMaster(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), False) Then
				Call cfCloseDatabase
				apintPortal_ErrorCd = 99
				Exit Sub
			End If
			
			'店舗存在チェック
			If Not cfIsExsistTenpoList(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), 0, apstrMeisai_KitenDay, False) Then
				Call cfCloseDatabase
				apintPortal_ErrorCd = 2
				Exit Sub
			End If
	
		Case 1	'★ 設定表示の場合
			
			'環境設定の値を取得
			If Not afGetSettingData() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
		Case 2	'★ 設定登録の場合
			
			'環境設定の値を登録
			If Not afRegistSettingData() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'企業設定を取得
			If Not afGetKigyoSetting() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>
