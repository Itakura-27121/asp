<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../tmfe00/const.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/search_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisai_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: hacchuBunruiMeisai_ajax_redisplay.asp
'*  機能概要	: 発注分類明細画面のajax再表示処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim xintPageHoukou
	Dim xstrCheckDataList
	Dim xstrMethod
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	apstrLogName							= cfRequestToCStr("strLogName")
	apintSearch_HacchuBunruiTani			= cfRequestToCInt("intHacchuBunruiTani", P_CON_HACCHU_BUNRUI_TANI_GYOTAI)
	apintSearch_SupportTani					= cfRequestToCInt("intSupportTani", P_CON_SUPPORT_TANI_INDIVIDUAL)
	apintSearch_GyotaiTenpoCd				= cfRequestToCInt("intGyotaiTenpoCd", 0)
	apintSearch_HacchuBunruiCd				= cfRequestToCInt("intHacchuBunruiCd", 0)
	apintSearch_SupportPattern				= cfRequestToCInt("intSupportPattern", P_CON_SUPPORT_PATTERN_NYUSHUKKO)
	apintSearch_DisplayPattern				= P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST
	apintSearch_MeisaiDisplayTani			= P_CON_MEISAI_DISPLAY_TANI_MENU
	apstrHacchuBunruiMeisai_ShoriId			= cfNullToDefault(cfRequestToCStr("strShoriId"), "0")
	apstrHacchuBunruiMeisai_CreateDate		= cfRequestToCStr("strCreateDate")
	apintHacchuBunruiMeisai_ExecuteSupport	= cfRequestToCInt("intExecuteSupport", P_CON_EXECUTE_SUPPORT_NONE)
	xintPageHoukou							= cfRequestToCInt("intPageHoukou", 0)
	apintHacchuBunruiMeisai_MaxCount		= cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngHacchuBunruiMeisai_RcdNumber		= cfRequestToCLng("lngRcdNumber", 0)
	xstrCheckDataList						= cfRequestToCStr("strCheckDataList")
	xstrMethod								= cfRequestToCStr("strMethod")
	'Call csOutputLogDebug("(hacchuBunruiMeisai_ajax_redisplay.asp)", "【xstrCheckDataList】" & xstrCheckDataList, apblnConst_DebugMode)
	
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
	Call asHacchuBunruiMeisai_ajax_redisplayMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If (xstrMethod = "asOnClickBackToMenuMeisai" Or _
		xstrMethod = "asOnClickCmdSupport_HacchuBunruiMeisai" Or _
		xstrMethod = "asOnClickCmdObRegist_HacchuBunruiMeisai" Or _
		xstrMethod = "asOnClickCmdCsvDownload_HacchuBunruiMeisai" _
	   ) And apintHacchuBunruiMeisai_SearchResult = SQL_SUCCESS Then
		Response.Write("ok")
	Else
		Call asCreateHtml_HacchuBunruiMeisai_Meisai(apintHacchuBunruiMeisai_MaxCount, aplngHacchuBunruiMeisai_RcdNumber, apintHacchuBunruiMeisai_RcdCount, apstrHacchuBunruiMeisai_ListTbl, apintHacchuBunruiMeisai_SearchResult)
	End If
	
Sub asHacchuBunruiMeisai_ajax_redisplayMain()
	
	If xstrCheckDataList <> "" Then
		'--------------------------------------------------
		' 選択フラグの更新
		'--------------------------------------------------
		If Not(afUpdateSelectFlg_HacchuBunruiMeisai(apstrHacchuBunruiMeisai_ShoriId, apstrHacchuBunruiMeisai_CreateDate, xstrCheckDataList, apstrLogName)) Then
			apintHacchuBunruiMeisai_SearchResult = SQL_NG
			Select Case xstrMethod
			Case "onChange_HacchuBunruiMeisai_DisplayCount"
				apintHacchuBunruiMeisai_ErrorMessage = "表示件数変更処理でエラーが発生しました。"
			Case "asPageMove_HacchuBunruiMeisai"
				apintHacchuBunruiMeisai_ErrorMessage = "ページ移動処理でエラーが発生しました。"
			Case Else
				apintHacchuBunruiMeisai_ErrorMessage = MSG_ERR001
			End Select
			Exit Sub
		End If
	End If
	If (xstrMethod = "asOnClickBackToMenuMeisai" Or _
		xstrMethod = "asOnClickCmdSupport_HacchuBunruiMeisai" Or _
		xstrMethod = "asOnClickCmdObRegist_HacchuBunruiMeisai" Or _
		xstrMethod = "asOnClickCmdCsvDownload_HacchuBunruiMeisai" _
	   ) Then
		apintHacchuBunruiMeisai_SearchResult = SQL_SUCCESS
		Exit Sub
	End If
	
	'--------------------------------------------------
	' 発注分類明細画面表示用データを取得
	'--------------------------------------------------
	apintHacchuBunruiMeisai_SearchResult = afSelectList_HacchuBunruiMeisai(apstrHacchuBunruiMeisai_ShoriId, _
																		   apstrHacchuBunruiMeisai_CreateDate, _
																		   xintPageHoukou, _
																		   apintHacchuBunruiMeisai_MaxCount, _
																		   aplngHacchuBunruiMeisai_RcdNumber, _
																		   apintHacchuBunruiMeisai_RcdCount, _
																		   apstrHacchuBunruiMeisai_ListTbl, _
																		   apstrLogName)
	Select Case apintHacchuBunruiMeisai_SearchResult
	Case SQL_DATA_NONE, SQL_DATA_DEL, SQL_NG
		Exit Sub
	Case Else
		'--------------------------------------------------
		' 選択状態件数の取得
		'--------------------------------------------------
		If Not afSelectCountSelected_HacchuBunruiMeisai(apstrHacchuBunruiMeisai_ShoriId, apstrHacchuBunruiMeisai_CreateDate, apintHacchuBunruiMeisai_CountSelected, apstrLogName) Then
			Exit Sub
		End If
	End Select
	
End Sub
%>
