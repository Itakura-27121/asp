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
<!--#INCLUDE FILE="../tmfe00/menuMeisai_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/menuMeisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: menuMeisai_ajax_redisplay.asp
'*  機能概要	: メニュー別明細画面の再表示ajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim xintPageHoukou
	Dim xstrCheckDataList
	Dim xstrMethod
	Dim xblnRecipeUpdateDateFlg
	Dim xblnMenuKikanFlg
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	apstrLogName						= cfRequestToCStr("strLogName")
	apintSearch_HacchuBunruiTani		= cfRequestToCInt("intHacchuBunruiTani", P_CON_HACCHU_BUNRUI_TANI_GYOTAI)
	apintSearch_SupportTani				= cfRequestToCInt("intSupportTani", P_CON_SUPPORT_TANI_INDIVIDUAL)
	apintSearch_GyotaiTenpoCd			= cfRequestToCInt("intGyotaiTenpoCd", 0)
	apintSearch_HacchuBunruiCd			= cfRequestToCInt("intHacchuBunruiCd", 0)
	apintSearch_SupportPattern			= cfRequestToCInt("intSupportPattern", P_CON_SUPPORT_PATTERN_NYUSHUKKO)
	apintSearch_RegistMethod			= cfRequestToCInt("intRegistMethod", P_CON_REGIST_METHOD_ADD)
	apintSearch_DisplayPattern			= P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST
	apintSearch_MeisaiDisplayTani		= P_CON_MEISAI_DISPLAY_TANI_MENU
	apstrMenuMeisai_CreateDate			= cfRequestToCStr("strCreateDate")
	xblnRecipeUpdateDateFlg				= (cfRequestToCStr("blnRecipeUpdateDateFlg") = "1")
	xblnMenuKikanFlg					= (cfRequestToCStr("blnMenuKikanFlg") = "1")
	apstrMenuMeisai_RecipeUpdateDate	= cfRequestToCStr("strRecipeUpdateDate")
	apstrMenuMeisai_MenuKikanF			= cfRequestToCStr("strMenuKikanF")
	apstrMenuMeisai_MenuKikanT			= cfRequestToCStr("strMenuKikanT")
	xintPageHoukou						= cfRequestToCInt("intPageHoukou", 0)
	apintMenuMeisai_MaxCount			= cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngMenuMeisai_RcdNumber			= cfRequestToCLng("lngRcdNumber", 0)
	xstrCheckDataList					= cfRequestToCStr("strCheckDataList")
	xstrMethod							= cfRequestToCStr("strMethod")
	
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
	Call asMenuMeisai_ajax_redisplayMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If xstrMethod = "asOnClickMoveMenuMeisaiToHacchuBunruiLink" And apintMenuMeisai_SearchResult = SQL_SUCCESS Then
		Response.Write("ok")
	Else
		Call asCreateHtml_MenuMeisai_Meisai(apintMenuMeisai_MaxCount, aplngMenuMeisai_RcdNumber, apintMenuMeisai_RcdCount, apstrMenuMeisai_ListTbl, apintMenuMeisai_SearchResult)
	End If

Sub asMenuMeisai_ajax_redisplayMain()
	
	If apstrMenuMeisai_CreateDate = "" Then
		apstrMenuMeisai_CreateDate = cfSetDatetime()
		'--------------------------------------------------
		' パターン利用登録時の処理
		'--------------------------------------------------
		apintMenuMeisai_SearchResult = afSearchLogic_PatternRegist(apstrMenuMeisai_CreateDate, _
																   xblnRecipeUpdateDateFlg, _
																   xblnMenuKikanFlg, _
																   apstrMenuMeisai_RecipeUpdateDate, _
																   apstrMenuMeisai_MenuKikanF, _
																   apstrMenuMeisai_MenuKikanT)
		Select Case apintMenuMeisai_SearchResult
		Case SQL_NG
			'エラー
			Exit Sub
		Case SQL_DATA_NONE
			'パターンなし
			apintMenuMeisai_ErrorMessage = "指定された条件のオーダーブック登録パターンは存在しませんでした。"
			Exit Sub
		Case Else
			'SQL_SUCCESS
		End Select
	Else
		If xstrCheckDataList <> "" Then
			'--------------------------------------------------
			' 選択フラグの更新
			'--------------------------------------------------
			If Not(afUpdateSelectFlg_MenuMeisai(apstrMenuMeisai_CreateDate, xstrCheckDataList, apstrLogName)) Then
				apintMenuMeisai_SearchResult = SQL_NG
				Select Case xstrMethod
				Case "onChange_MenuMeisai_DisplayCount"
					apintMenuMeisai_ErrorMessage = "表示件数変更処理でエラーが発生しました。"
				Case "asPageMove_MenuMeisai"
					apintMenuMeisai_ErrorMessage = "ページ移動処理でエラーが発生しました。"
				Case "asOnClickMoveMenuMeisaiToHacchuBunruiLink"
					apintMenuMeisai_ErrorMessage = "選択状態保存処理でエラーが発生しました。"
				End Select
				Exit Sub
			End If
			If xstrMethod = "asOnClickMoveMenuMeisaiToHacchuBunruiLink" Then
				apintMenuMeisai_SearchResult = SQL_SUCCESS
				Exit Sub
			End If
		End If
	End If
	
	'--------------------------------------------------
	' メニュー別明細画面表示用データを取得
	'--------------------------------------------------
	apintMenuMeisai_SearchResult = afSelectList_MenuMeisai(apstrMenuMeisai_CreateDate, _
														   xintPageHoukou, _
														   apintMenuMeisai_MaxCount, _
														   aplngMenuMeisai_RcdNumber, _
														   apintMenuMeisai_RcdCount, _
														   apstrMenuMeisai_ListTbl, _
														   apstrLogName)
	Select Case apintMenuMeisai_SearchResult
	Case SQL_DATA_NONE, SQL_DATA_DEL, SQL_NG
		Exit Sub
	Case Else
		'--------------------------------------------------
		' 選択状態件数の取得
		'--------------------------------------------------
		If Not afSelectCountSelected_MenuMeisai(apstrMenuMeisai_CreateDate, apintMenuMeisai_CountSelected, apstrLogName) Then
			Exit Sub
		End If
	End Select
	
End Sub
%>
