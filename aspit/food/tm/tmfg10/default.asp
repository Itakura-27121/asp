<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.24 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!-- #INCLUDE FILE="../../common_t/include.asp" -->
<!-- #INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp" -->
<!-- #INCLUDE FILE="../tmfg10/command.asp" -->
<!-- #INCLUDE FILE="../tmfg10/common.asp" -->
<!-- #INCLUDE FILE="../tmfg10/common_js.asp" -->
<!-- #INCLUDE FILE="../tmfg10/kensaku.asp" -->
<!-- #INCLUDE FILE="../tmfg10/meisai.asp" -->
<!-- #INCLUDE FILE="../tmfg10/title.asp" -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 開始画面
'*  備考        :
'*  更新履歴    : Rev11.6.9 新規作成 by oisi
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<%

	SESSION("PROCID") = "TMFG10"
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'共通初期処理を実行
	Call asMain_Init()
	
	'HTMLを作成
	Call asMain_Html()

%>