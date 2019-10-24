<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/const.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/pattern_html.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/pattern_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : pattern_ajax_redisplay.asp
'*  機能概要    : パターン設定画面の再表示ajax処理
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	'■変数宣言
	Dim xintPageHoukou
	Dim xstrCheckDataList
	Dim xstrMethod
	
	'POSTされた値を取得
	apstrLogName			= cfRequestToCStr("strLogName")
	apintMstReferType				= cfRequestToCInt("intFcMode", G_CON_FC_MODE_NORMAL)
	xintPageHoukou			= cfRequestToCInt("intPageHoukou", 0)
	apintPattern_MaxCount	= cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngPattern_RcdNumber	= cfRequestToCLng("lngRcdNumber", 0)
	xstrMethod				= cfRequestToCStr("strMethod")
	xstrCheckDataList		= cfRequestToCStr("strCheckDataList")
	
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
	Call asPattern_ajax_redisplayMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateHtml_Pattern_Meisai()

Sub asPattern_ajax_redisplayMain()
	
	'--------------------------------------------------
	' 選択フラグの更新 ... は今回ダミーなので実装なし
	'--------------------------------------------------
	
	'--------------------------------------------------
	' メニュー別明細画面表示用データを取得
	'--------------------------------------------------
	apintPattern_SearchResult = afSelectList_Pattern(xintPageHoukou, _
													 apintPattern_MaxCount, _
													 aplngPattern_RcdNumber, _
													 apintPattern_RcdCount, _
													 apstrPattern_ListTbl, _
													 apstrLogName)
End Sub
%>
