<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.7.2 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect_js.asp"-->

<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->


<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.7.9   新規作成 by 佐藤
'*              : Rev 14.10.23 従業員名称取得不具合対応・includeの見直し by 安田
'*              : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*              : Rev 15.10.13 №15_035 スマホ版従業員検索レイヤ位置調整 by 西野
'*              : Rev 16.1.13  tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 17.9.29  No.17_055 シフト休憩対応 by 松尾
'*              : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'*              : Rev 24.7.2   V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TER160"
		
	
	if (Request("hidShiftMode") = "") then
	'通常起動
		'セッションの値設定
		Call cfSessionSet

		'セッションチェック
		If Not cfSessionCheck_t() Then
			Response.End()
		End If

		'使用可能ユーザであるかどうかチェック
		Call csCheckUseFunction(SESSION("PROCID"))	
	else
	'URL起動
		Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
		'HELPファイルを取得するのに（必要ないけど共通処理で通るので）ダミーでセット
		Session("wk_ComType") = 3
		Session("ComType") = 3
	end if

	
	'初期処理呼出
	Call asMainInit()
	
	'HTML作成
	Call asCreateHTML()
%>

