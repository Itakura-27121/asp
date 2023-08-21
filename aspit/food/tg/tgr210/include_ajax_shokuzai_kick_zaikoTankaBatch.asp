<%@ Language=VBScript %>
<% Option Explicit %>
<!-- include_ajax_shokuzai_kick_zaikoTankaBatch.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_ajax_shokuzai_kick_zaikoTankaBatch.asp
'*  機能概要    : 旧食材中間マスタを利用時にインクルードするファイル(在庫単価計算共通バッチ実行時)
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

%>
<!--#INCLUDE FILE="../tgr210/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../tgr210/kensakuAjax_kick_zaikoTankaBatch.asp"-->

