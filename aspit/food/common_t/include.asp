<%
'************************************************************************
'*  モジュール名　: INCLUDE一括呼び出しファイル
'*  版数　　　　　: 001
'*  機能概要　　　: includeされるファイルを一括で呼び出す
'*  備考　　　　　: 
'*  更新履歴　　　: 2011/05/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<%'旧common%>
<!--#INCLUDE virtual="/config/config.asp"-->		<% '定数定義ファイル2 %>
<!--#INCLUDE FILE="../common/const.asp"-->			<% '定数定義ファイル %>
<!--#INCLUDE FILE="../common/javascript.asp"-->		<% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../common/vbscript.asp"-->		<% 'vbScript標準関数ファイル %>
<!--#INCLUDE FILE="../common/javacheck.asp"-->		<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../common/make_list.asp"-->		<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../common/format.asp"-->			<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../common/rptConfig.asp"-->		<% '帳票関連定義ファイル %>
<!--#INCLUDE FILE="../common/svfAccessor.asp"-->	<% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../common/putlog.asp"-->			<% 'ログ出力ファイル %>

<%'新common%>
<!--#INCLUDE FILE="vbs_const.asp"-->	<% '定数定義ファイル %>
<!--#INCLUDE FILE="vbs_message.asp"-->	<% '文言定義ファイル %>
<!--#INCLUDE FILE="vbs_vbscript.asp"-->	<% 'vbScript標準関数ファイル %>
<!--#INCLUDE FILE="vbs_html.asp"-->		<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="vbs_sql.asp"-->		<% '共通SQL定義ファイル %>
