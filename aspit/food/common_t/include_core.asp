<%
'************************************************************************
'*  モジュール名: INCLUDE一括呼び出しファイル（コア機能のみ）
'*  機能概要    : includeされるファイルを一括で呼び出す
'*  備考        : 
'*  更新履歴    : Rev 14.7.9   新規作成 by 吉村
'************************************************************************
%>
<%'旧common%>
<!--#INCLUDE virtual="/config/config.asp"-->	<% 'サーバ別設定定義ファイル %>
<!--#INCLUDE FILE="../common/const.asp"-->		<% '定数定義ファイル %>
<!--#INCLUDE FILE="../common/vbscript.asp"-->	<% 'VBScript標準関数ファイル %>
<!--#INCLUDE FILE="../common/putlog.asp"-->		<% 'ログ出力ファイル %>

<%'新common%>
<!--#INCLUDE FILE="vbs_const.asp"-->			<% '定数定義ファイル %>
<!--#INCLUDE FILE="vbs_message.asp"-->			<% '文言定義ファイル %>
<!--#INCLUDE FILE="vbs_vbscript_core.asp"-->	<% 'VBScript標準関数ファイル（コア機能） %>
