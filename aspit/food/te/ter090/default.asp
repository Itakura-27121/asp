<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 25.3.31 -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		                        <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	                    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->			<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->		<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->			<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->		<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->			<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->		<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->		                        <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		                        <% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.4.10 新規作成 by 佐藤
'*  更新履歴　　　: Rev 12.7.4  勤怠4次ﾌｪｰｽﾞ仕様追加 by 神田
'*  　　　　　　  : Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
'*  　　　　　　  : Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*  　　　　　    : Rev 16.6.2  60進不具合対応 by 佐藤
'*                : Rev 18.2.9  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by  by 鷺山
'*                : Rev 25.3.31 V2A9-1213 【IO遅延】SQLのチューニングについて(help-13203 ) by 吉田
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TER090"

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

