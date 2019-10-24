<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'<!--#INCLUDE FILE="../../common/multidevice.asp"-->
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->			        <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common/format.asp"-->			            <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	        <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->	        <% 'vbScript汎用関数（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->		            <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		            <% 'javascript標準関数ファイル(スクリプト作成) %>

<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kanrikubun/KanriKubunSelect_js.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo_portal/TenpoPortalSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo_portal/TenpoPortalSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo_portal/TenpoPortalSearch_js.asp"-->

<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->

<!--#INCLUDE FILE="../tbf000/portal_include.asp"-->
<!--#INCLUDE FILE="../tbf000/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tbf000/default_const.asp"-->
<%
'************************************************************************
'*  ファイル名	: portal.asp
'*  機能概要	: ポータル画面を表示する
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新勤怠管理対応4次　by 高木
'*				: Rev 14.10.14 includeの見直し　by 江崎
'*          	: Rev 14.10.27 勤怠シフト４次対応　by 藤本、安田
'*              : Rev 18.07.05 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
%>
<!-- portal.asp -->
<%

	Dim apintPortal_ErrorCd			'エラーコード
	Dim apintPortal_DispMode		'表示モード(0:データ表示 1:基本設定画面表示 2:基本設定登録
									'--			3:セキュリティ設定画面表示 4:セキュリティ設定登録
									'--			5:警告設定画面表示 6:警告設定登録
									'--			7:警告詳細設定画面表示 8:警告詳細設定登録
									'--			9:設定店舗検索画面表示)
	Dim apintPortal_SearchMode		'店舗検索モード(3:セキュリティ設定、5:警告条件設定）

	Dim apintPortal_FcMode			'FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
	Dim apstrPortal_SessionID		'-- ｾｯｼｮﾝID
	Dim apstrPortal_UserID			'-- ﾕｰｻﾞID
	Dim apstrPortal_LogonKigyoCD	'-- ﾛｸﾞｵﾝ企業CD
	
    Dim aplngKintaiUseKubun         '勤怠使用区分

	'戻る遷移
	Dim apstrPortal_BackFlag
	Dim apstrPortal_BackArray
	
	'-----------------------------------------------
	' セッション値の設定・チェック
	'-----------------------------------------------
	Call cfSessionSet
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	
	'-----------------------------------------------
	' DB接続
	'-----------------------------------------------
	If cfConnectDatabase = False Then
		apintPortal_ErrorCd = 99
	End If
	'-----------------------------------------------
	' 画面表示前処理を実行
	'-----------------------------------------------
	Call asExecuteInitialProcess()
	
	'-----------------------------------------------
	' DB接続解除
	'-----------------------------------------------
	Call cfCloseDatabase
	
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
'*				: Rev 12.9.4 新勤怠管理対応4次　by 高木
'*          	: Rev 14.10.27 勤怠シフト４次対応　by 藤本、安田
'*          	: Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
	Dim xResult
	
	'初期化処理実行
	apintPortal_ErrorCd = 0
	apintPortal_FcMode  = CInt(Right(Session("PROCID"),1))
	If Trim(CStr(Request("hidDispMode"))) = "" Then
		apintPortal_DispMode = 0
	Else
		apintPortal_DispMode = CInt(Trim(CStr(Request("hidDispMode"))))
	End If
	If Trim(CStr(Request("hidSearchMode"))) = "" Then
		apintPortal_SearchMode = 0
	Else
		apintPortal_SearchMode = CInt(Trim(CStr(Request("hidSearchMode"))))
	End If
	
	'ﾌﾟﾛｸﾞﾗﾑIDを再セット
	SESSION("PROCID")		= "TBF00" & apintPortal_FcMode
	apstrPortal_SessionID	= SESSION("PROCID")
	
	apstrPortal_UserID			= Trim(CStr(Session("LogonId")))
	apstrPortal_LogonKigyoCD	= Trim(CStr(Session("wk_ComCd")))
	If Trim(CStr(Request("hidKitenDay"))) = "" Then
		apstrMeisai_KitenDay	= ""
	Else
		apstrMeisai_KitenDay	= Trim(CStr(Request("hidKitenDay")))
	End If
	If Trim(CStr(Request("hidNendoStartDay"))) = "" Then
		apstrNendoStartDay		= ""
	Else
		apstrNendoStartDay		= Trim(CStr(Request("hidNendoStartDay")))
	End If

	apstrPortal_BackFlag = 0
	'-- 戻り遷移値を取得
	if Trim(CStr(Request("hidPageMove"))) = "2" then
		apstrPortal_BackFlag = 1
		apstrPortal_BackArray = split(Trim(CStr(Request("hidBackInfo"))), ",")
	end if
	
	Select Case apintPortal_DispMode
	Case 10
	'企業変形詳細ﾊﾟﾀｰﾝ存在チェック
		If Not(afExistWarningDetailsData(xResult)) Then
			apintPortal_ErrorCd = 22
			Exit Sub
		End If

		If xResult = 0 Then
			'存在しない
			apintPortal_DispMode = 7
		End If
	End Select
	
	'表示モード別処理
	Select Case apintPortal_DispMode
		Case 0	'★ データ表示の場合
			
			'企業設定を取得
			If Not afGetKigyoSetting() Then
				Exit Sub
			End If
			
			'セレクトボックスマスタデータをチェック
			If Not cfCheckSelectBoxMaster(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), False) Then
				apintPortal_ErrorCd = 99
				Exit Sub
			End If
			
			'店舗存在チェック
			If Not cfIsExsistTenpoList(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), 9, apstrMeisai_KitenDay, False) Then
				apintPortal_ErrorCd = 2
				Exit Sub
			End If
			
			'企業ﾘｽﾄの存在ﾁｪｯｸ
			If Not cfIsExsistKigyoList(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("LogonId"))), 9, apstrMeisai_KitenDay, False) Then
				apintPortal_ErrorCd = 1
				Exit Sub
			End If
	
		Case 1	'★ 基本設定表示の場合
			
			'環境設定の値を取得
			If Not afGetSettingData() Then
				Exit Sub
			End If
			
		Case 2	'★ 設定登録の場合
			
			'環境設定の値を登録
			If Not afRegistSettingData() Then
				Exit Sub
			End If
			
			'企業設定を取得
			If Not afGetKigyoSetting() Then
				Exit Sub
			End If
			
		Case 3	'★ セキュリティ設定表示の場合
			
			'セキュリティ設定の値を取得
			If Not afGetSecuritySettingData() Then
				Exit Sub
			End If

		Case 4	'★ セキュリティ設定登録の場合
			
			'セキュリティ設定の値を登録
			If Not afRegistSettingSecurityData() Then
				Exit Sub
			End If

			'企業設定を取得
			If Not afGetKigyoSetting() Then
				Exit Sub
			End If

		Case 5	'★ 警告設定表示の場合
			
			'警告設定の値を取得
			If Not afGetWarningSettingData() Then
				Exit Sub
			End If

		Case 6	'★ 警告設定登録の場合
			
			'警告設定の値を登録
			If Not afRegistSettingWarningData() Then
				Exit Sub
			End If

			'企業設定を取得
			If Not afGetKigyoSetting() Then
				Exit Sub
			End If

		Case 7	'★ 警告詳細設定表示の場合
			'警告詳細設定の値を取得
			If Not afGetWarningDetailsSettingData() Then
				Exit Sub
			End If

		Case 8	'★ 警告詳細設定登録の場合
			
			'警告詳細設定の値を取得
			If Not afRegistSettingWarningDetailsData() Then
				Exit Sub
			End If

			'企業設定を取得
			If Not afGetKigyoSetting() Then
				Exit Sub
			End If
	End Select

    '勤怠使用区分取得
    If Not afGetKintaiUseKubun(apstrPortal_LogonKigyoCD, aplngKintaiUseKubun) Then
        Exit Sub
    End If
End Sub
%>

<%
Function afExistWarningDetailsData(ByRef rResult)
'************************************************************************
'*  関数名　　: Function afExistWarningDetailsData() 
'*  機能概要　: 警告詳細設定存在チェック
'*  引数　　　: rResult:0:存在しない、1:存在する
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xSql
Dim xKigyoCD
DIm xTempTbl()
Dim xTempCnt

'On Error Resume Next
	
	afExistWarningDetailsData = False

	'-----------------------------------
	' 『M_企業変形詳細』の登録
	'-----------------------------------
	xSql = ""
	xSql = xSql & "SELECT * "
	xSql = xSql & "  FROM M_企業変形詳細ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE"
	xSql = xSql & "			企業CD = " & Trim(CStr(Session("wk_ComCd")))

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
	Case SQL_NG
	    Call csOutputLogTxt(err.number, "afExistWarningDetailsData(config.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		Exit Function
	Case SQL_DATA_NONE
		rResult = 0
	Case SQL_SUCCESS
		rResult = 1
	End Select
	'正常終了
	afExistWarningDetailsData = True
	
End Function
%>
