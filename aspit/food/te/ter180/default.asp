<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 14.11.19 -->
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
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->											<%' 企業 %>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->											<%' 企業(JavaScript) %>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->											<%' 店舗 %>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->											<%' 店舗(JavaScript) %>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->					<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/chiku/ChikuSelect.asp"-->											<%' 地区 %>
<!--#INCLUDE FILE="../../common_t/selectbox/chiku/ChikuSelect_js.asp"-->											<%' 地区(JavaScript) %>
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect.asp"-->											<%' 業態 %>
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect_js.asp"-->										<%' 業態(JavaScript) %>
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->


<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.5.14 新規作成 by 小川
'*  　　　　　　  : Rev 14.11.19 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TER180"

	'セッションの値設定
	Call cfSessionSet
		
	Call asMakeMain
	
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

