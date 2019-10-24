<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 19.2.8 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.10.5 新規作成 by 高木
'*          　　　: Rev 12.4.2  価格登録時の初期予約日修正対応 by 土井
'*          　　　: Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*                : Rev 19.2.8   No.19_003 店舗価格マスタ一覧表示の不具合対応(s-912) by tamura
'************************************************************************
	'SESSIONIDを設定
	SESSION("PROCID") = "TMFG20"

	'セッションの値設定
	Call cfSessionSet
		
	Call asMakeMain
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'メイン処理呼出
	Call asMainInit()
	
	'画面表示
	Call asCreateHTML()
%>