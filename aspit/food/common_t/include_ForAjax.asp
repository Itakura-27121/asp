<%
'************************************************************************
'*  モジュール名: INCLUDE一括呼び出しファイル（Ajax用）
'*  機能概要    : includeされるファイルを一括で呼び出す
'*  備考        : 2014.7.9廃止
'*  更新履歴    : Rev 14.7.2   新規作成 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="include_core.asp"-->
<%'旧common%>
<!--#INCLUDE FILE="../common/format.asp"-->		<% 'format関数ファイル(スクリプト作成) %>
<%'新common%>
<!--#INCLUDE FILE="vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="vbs_vbscript_print.asp"-->	<% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="vbs_sql.asp"-->				<% '共通SQL定義ファイル %>
