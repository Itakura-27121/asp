<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.1.13 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common.asp"-->


<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->

<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->

<%
'************************************************************************
'*	ファイル名: default.asp
'*  機能概要　: 初期画面表示
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*          　: Rev.11.10.7 画面遷移時の検索実行は戻ってきた時のみに変更 by 田坂
'*            : Rev 12.5.14 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*            : Rev 14.10.21 includeファイルの変更  by 末永
'*            : Rev 15.5.8 店舗の判断のバグ修正 by 佐藤
'*	       	  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'*            : Rev 22.11.25 V2A9-405 レスポンス向上対応 第1フェーズ by 白水
'*            : Rev 23.1.13 V2A9-345 売上比較分析機能の表示内容改修（s-1136）by メーダーヴィ
'************************************************************************

	SESSION("PROCID") = P_CON_PROGRAM_ID_HONBU
	
	'メイン
	Call asMain

%>