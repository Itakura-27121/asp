<%@ Language=VBScript %>
<% Option Explicit %>
<!-- include_ajax_tenposhokuzai_preview.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_ajax_tenposhokuzai_preview.asp
'*  機能概要    : 新食材中間マスタを利用時インクルードするファイル(プレビュー時)
'*  備考        : 
'*  更新履歴    : Rev 18.2.22 新規作成 by 矢俣
'************************************************************************

%>
<!--#INCLUDE FILE="../tgr210/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="../tgr210/kensakuAjax_preview.asp"-->

