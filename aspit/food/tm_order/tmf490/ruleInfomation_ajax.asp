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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf490/const.asp"-->
<!--#INCLUDE FILE="../tmf490/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_vbs.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_html.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_function_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: ruleInfomation_ajax.asp
'*  機能概要	: 企業変更時のルール情報など取得処理
'*  備考		: 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14. 6.03  企業略称を食材ルールに表示 by 佐藤
'************************************************************************
	'■変数宣言
	'Dim xintPageHoukou
	'Dim xstrCheckDataList
	Dim xTmpFlg     '企業仕入先マスタ存在ﾌﾗｸﾞ受取り用
	
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))

	
	'POSTされた値を取得
	apstrLogName					= cfRequestToCStr("strLogName")
	aplngKigyoCd				= cfRequestToCLng("lngKigyoCd", 0)
	 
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
	' データの取得
	'--------------------------------------------------
	'◆[M_発注ｺﾝﾄﾛｰﾙ]存在フラグを取得
	If Not(afIsExistHacchuControl(apblnExistHacchuControl)) Then
		Call cfCloseDatabase
		Response.End
	End If
	
	'◆食材登録ルールマスタデータを取得
	If Not(afGetRegistRule(apRegistRule)) Then
		Call cfCloseDatabase
		Response.End
	End If
	
	'◆N価使用区分を取得
	If Not(afGetTorihikisetteiData(apblnUseNKaKubun)) Then
		Call cfCloseDatabase
		Response.End
	End If
	
	'◆企業仕入先マスタのデータ（業者委任ﾌﾗｸﾞ,店舗単価強制自動反映区分）を取得
	If Not(afGetKigyoShiiresakiData(apintGyoshaIninFlg, apintForceReflectTenpoTankaKubun)) Then
		Call cfCloseDatabase
		Response.End
	End If
	
	'◆自動承認区分の取得
	If Not afGetAutoApproveKubun(apintAutoApproveKubun, "0", xTmpFlg) Then
	    Call cfCloseDatabase
		Response.End
	End If
	
	'◆企業略称の取得
	If Not(afGetKigyoName(aplngKigyoCd, apstrKigyoName_rule)) Then
	    Call cfCloseDatabase
		Response.End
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
