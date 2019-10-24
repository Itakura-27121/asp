<%
'************************************************************************
'*  モジュール名　: INCLUDE一括呼び出しファイル
'*  版数　　　　　: 1.2.0
'*  機能概要　　　: includeされるファイルを一括で呼び出す
'*  備考　　　　　: 
'*  更新履歴　　　: 2000/12/13 Ver 001 版数を001とする  by 志藤
'*				  : 2002/01/11 Ver 1.1.0 版数を002とする  by 山村
'*				  : 2002/04/23 Ver 1.2.0 rptConfig追加 By J.Yamaguchi
'*				  : 2010/01/14 Ver 1.3.0 svfAccessor追加 By 鈴木
'************************************************************************
%>
<!--#INCLUDE FILE="const.asp"-->        <% '定数定義ファイル %>
<!--#INCLUDE virtual="/config/config.asp"-->        <% '定数定義ファイル2 %>
<!--#INCLUDE FILE="javascript.asp"-->   <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="vbscript.asp"-->     <% 'vbScript標準関数ファイル %>
<!--#INCLUDE FILE="javacheck.asp"-->    <% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="make_list.asp"-->    <% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="format.asp"-->		<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="rptConfig.asp"-->	<% '帳票関連定義ファイル %>
<!--#INCLUDE FILE="svfAccessor.asp"-->	<% 'SVF帳票操作クラスファイル %>

