<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->


<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf430/const.asp"-->
<!--#INCLUDE FILE="../tmf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf430/function_html.asp"-->
<!--#INCLUDE FILE="../tmf430/function_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: useTab_Meisai_ajax_redisplay.asp
'*  機能概要	: 発注分類明細画面のajax再表示処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim xintPageHoukou
	Dim xstrCheckDataList
	Dim xblnIsSearch
	Dim objBASP

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName					= cfRequestToCStr("strLogName")
	aplngRcdNumber					= cfRequestToCLng("lngRcdNumber", 0)
	xintPageHoukou					= cfRequestToCInt("intPageHoukou", 0)
	apintMaxCount					= cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	apstrWorkCreateDate				= cfRequestToCStr("strCreateDate")
	apintShiyouShokuzaiSetteiKubun	= cfRequestToCInt("intShiyouShokuzaiSetteiKubun", P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI)
	apintReadOnly					= cfRequestToCInt("intReadOnly", 0)
	apintUseTab_ShokuzaiUseSelect	= cfRequestToCInt("intShokuzaiUseSelect", P_CON_SHOKUZAI_USE_SELECT_ALL)
	apintUseTab_CodeFrom			= cfRequestToCInt("intCodeFrom", 0)
	apintUseTab_CodeTo				= cfRequestToCInt("intCodeTo", 9999)
	apstrUseTab_Name				= cfRequestToCStrWithBASP("strName", objBASP)
	apintUseTab_Method				= cfRequestToCInt("intMethod", P_CON_NAME_METHOD_FUZZY_SEARCH)
	xstrCheckDataList				= cfRequestToCStr("strCheckDataList")
	xblnIsSearch					= (cfRequestToCInt("blnIsSearch", 0) = 1)
    apintSearchResult               = G_CON_RESULT_CODE_SUCCESSFUL
	Call csOutputLogDebug("(useTab_Meisai_ajax_redisplay.asp)", "【xstrCheckDataList】" & xstrCheckDataList, apblnConst_DebugMode)
	Set objBASP = Nothing
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
    Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateHtml_UseTab_MeisaiList(apintMaxCount, aplngRcdNumber, apintShokuzaiUseCnt, aparrShokuzaiUseTbl, apintSearchResult)
	
Sub asMain()
'************************************************************************
'*  関数名      : Function asMain()
'*  機能概要    : Main処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xResultCode
	If apintReadOnly = 0 And xstrCheckDataList <> "" Then
		'--------------------------------------------------
		' 選択フラグの更新
		'--------------------------------------------------
		If Not(afUpdateWork(apstrWorkCreateDate, xstrCheckDataList, apintSearchResult)) Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------
	' 明細画面表示用データを取得
	'--------------------------------------------------
	If xblnIsSearch Then
		If Not afUpdateForCreateWork(apstrWorkCreateDate, _
									 apintShiyouShokuzaiSetteiKubun, _
									 apintUseTab_ShokuzaiUseSelect, _
									 apintUseTab_CodeFrom, _
									 apintUseTab_CodeTo, _
									 apstrUseTab_Name, _
									 apintUseTab_Method, _
                                     apintSearchResult) Then
			Exit Sub
		End If
	End If
	
	apintSearchResult = afGetWorkDataList(aparrShokuzaiUseTbl, apintShokuzaiUseCnt, aplngRcdNumber, _
											xintPageHoukou, _
											apintMaxCount, _
											apstrWorkCreateDate)

End Sub

%>
