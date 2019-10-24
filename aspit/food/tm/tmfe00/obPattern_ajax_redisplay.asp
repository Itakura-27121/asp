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
<!--#INCLUDE FILE="../tmfe00/obPattern_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/obPattern_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: obPattern_ajax_redisplay.asp
'*  機能概要	: ＯＢ登録パターン明細画面の再表示ajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim xintPageHoukou
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	apstrLogName					= cfRequestToCStr("strLogName")
	apintSearch_HacchuBunruiTani	= cfRequestToCInt("intHacchuBunruiTani", P_CON_HACCHU_BUNRUI_TANI_GYOTAI)
	apintSearch_SupportTani			= cfRequestToCInt("intSupportTani", P_CON_SUPPORT_TANI_INDIVIDUAL)
	apintSearch_GyotaiTenpoCd		= cfRequestToCInt("intGyotaiTenpoCd", 0)
	apintSearch_HacchuBunruiCd		= cfRequestToCInt("intHacchuBunruiCd", 0)
	apintSearch_SupportPattern		= cfRequestToCInt("intSupportPattern", P_CON_SUPPORT_PATTERN_NYUSHUKKO)
	xintPageHoukou					= cfRequestToCInt("intPageHoukou", 0)
	apintObMeisai_MaxCount			= cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngObMeisai_RcdNumber			= cfRequestToCLng("lngRcdNumber", 0)
	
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
	Call asObMeisai_ajax_redisplayMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateHtml_ObMeisai_Meisai(apintObMeisai_MaxCount, aplngObMeisai_RcdNumber, apintObMeisai_RcdCount, apstrObMeisai_ListTbl, apintObMeisai_SearchResult)

Sub asObMeisai_ajax_redisplayMain()
	
	'--------------------------------------------------
	' メニュー別明細画面表示用データを取得
	'--------------------------------------------------
	apintObMeisai_SearchResult = afSelectList_ObMeisai(apintSearch_HacchuBunruiTani, _
													   apintSearch_SupportTani, _
													   apintSearch_GyotaiTenpoCd, _
													   apintSearch_HacchuBunruiCd, _
													   xintPageHoukou, _
													   apintObMeisai_MaxCount, _
													   aplngObMeisai_RcdNumber, _
													   apintObMeisai_RcdCount, _
													   apstrObMeisai_ListTbl, _
													   apstrLogName)
	
End Sub
%>
