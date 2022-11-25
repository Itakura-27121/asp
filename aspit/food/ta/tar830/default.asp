<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.11.25 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common.asp"-->


<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->

<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->

<%
'************************************************************************
'*	ファイル名: default.asp
'*  機能概要　: 初期画面表示
'*  備考　　　:
'*  更新履歴　: Rev.11.7.13 新規作成 by 田坂
'*			  : Rev 12.1.26 NEC/日幸商事(No337)対応 by 高木
'*            : Rev 14.10.21 includeファイルの変更  by 末永
'*            : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*            : Rev 21.6.10  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*            : Rev 21.8.5   No.208 NEC集信売上区分取込処理拡張の件（s-1087) 値引/支払明細1が存在せず、値引/支払明細2だけ存在する場合に正しく表示されるよう対応 by 西野
'*            : Rev 21.9.8   No.283 値割引明細・支払内訳で設定のない売上区分が表示される(help-7039) by tamura
'*            : Rev 22.11.25 V2A9-405 レスポンス向上対応 第1フェーズ by 白水
'************************************************************************

	SESSION("PROCID") = P_CON_PROGRAM_ID_HONBU
	
	'メイン
	Call asMain

%>