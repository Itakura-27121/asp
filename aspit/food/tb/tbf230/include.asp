<!-- include.asp -->
<%
'************************************************************************
'*	ファイル名　: include.asp
'*  機能概要　　: 一括INCLUDE(※どのファイルでも必ず読み込むファイルを記載！)
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*  　　　　　　: Rev 14.11.17 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
%>

<!--#INCLUDE FILE="../../common_t/include_core.asp "-->			<%' common_t共通%>
<!--#INCLUDE FILE="../../common/format.asp"-->			        <%' format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->		        <%' JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		        <%' javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp "-->			    <%' 共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	    <%' VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/timerecorder/include.asp"-->	<%' timerecorder共通%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->				<%' タブレット対応%>
<!--#INCLUDE FILE="const.asp"-->		        <%' 定数・変数%>
<!--#INCLUDE FILE="error.asp"-->		        <%' エラー関連%>
<!--#INCLUDE FILE="FakeCommon.asp"-->	        <%' 共通関数の複製%>
<!--#INCLUDE FILE="default_vbsfunction.asp"-->	<%' TBF230の共通関数%>
