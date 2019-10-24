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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf430/const.asp"-->
<!--#INCLUDE FILE="../tmf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf430/function_html.asp"-->
<!--#INCLUDE FILE="../tmf430/function_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: ruleInfomation_ajax.asp
'*  機能概要	: 仕入先変更時のルール情報など取得処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim xintPageHoukou
	Dim xstrCheckDataList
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
	apstrLogName					= cfRequestToCStr("strLogName")
	aplngShokuzaiId					= cfRequestToCLng("lngShokuzaiId", 0)
	aplngShiiresakiCd				= cfRequestToCLng("lngShiiresakiCd", 0)
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' データの取得
	'--------------------------------------------------
	'食材登録ルールマスタデータを取得
	If Not(afGetRegistRule(apRegistRule)) Then
		Call cfCloseDatabase
        Response.Clear
        Response.Write(apintDefault_ErrCd)
		Response.End
	End If
	
	'規格編集可否フラグを取得
	If apRegistRule.IsKigyoKikakuInin() Then
		apblnEnableKikaku = True
	Else
		If aplngShiiresakiCd = 0 Then
			apblnEnableKikaku = False
		Else
			If Not(afGetShiiresakiMasterData(apintShiiresakiHacchuKubun)) Then
				Call cfCloseDatabase
                Response.Clear
                Response.Write(apintDefault_ErrCd)
				Response.End
			End If
			If apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
				apblnEnableKikaku = True
			Else
				If Not(afSelectExistKigyoKikakuInin(apblnEnableKikaku)) Then
					Call cfCloseDatabase
                    Response.Clear
                    Response.Write(apintDefault_ErrCd)
					Response.End
				End If
			End If
		End If
	End If
	If aplngShiiresakiCd = 0 Then
		apblnUseNKaKubun = False
		apintForceReflectTenpoTankaKubun = False
	Else
		'N価使用区分を取得
		If Not(afGetTorihikisetteiData(apblnUseNKaKubun)) Then
			Call cfCloseDatabase
            Response.Clear
            Response.Write(apintDefault_ErrCd)
			Response.End
		End If
		'店舗単価強制自動反映区分を取得
		If Not(afGetKigyoShiiresakiData(apintForceReflectTenpoTankaKubun)) Then
			Call cfCloseDatabase
            Response.Clear
            Response.Write(apintDefault_ErrCd)
			Response.End
		End If
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateHtml_RuleInfomation()
	
%>
