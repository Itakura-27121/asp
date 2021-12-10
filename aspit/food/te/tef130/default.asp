<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		        <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->		        <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		        <% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.6.7 新規作成 by 小川
'*              : Rev 14.11.18 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TEF130"

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'初期処理呼出
	Call asMainInit()
	
	'HTML作成
	Call asCreateHTML()
%>
