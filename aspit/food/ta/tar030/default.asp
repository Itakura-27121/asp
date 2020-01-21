<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 20.1.20 -->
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
<!--#INCLUDE FILE="../../ta/common/include.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->

<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->

<%
'************************************************************************
'*	ファイル名: default.asp
'*  機能概要　: 初期画面表示
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'*            : Rev 14.10.21 includeファイルの変更  by 末永
'*	          : Rev 15.6.5 平均客数算出方法変更 by 田中
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************

	SESSION("PROCID") = P_CON_PROGRAM_ID_HONBU
	
	'メイン
' Upd -S- Rev 13.2.27
'	Call asMain
	Call asMain(P_CON_TORA_CORP_OFF)
' Upd -E- Rev 13.2.27

%>