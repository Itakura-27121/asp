<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.8.17 -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->		
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tmf600/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../tmf600/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../tmf600/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../tmf600/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 部署マスタ：開始画面
'*	備考			:
'*	更新履歴		: Rev 12.3.29  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

	SESSION("PROCID") = "TMF600"

' 初期画面は、部署マスタ画面
%>
<!--#INCLUDE FILE="config_busyo.asp"-->

<%	If False Then %>
<!--

☆ MEMO！！

○ファイル一覧

・default.asp					：開始画面のこのファイルです
・command.asp					：ヘッダ部分のコマンド画面を表示します
・title.asp						：ヘッダ部分のタイトル画面を表示します
・message.asp					：メッセージブロック表示用のASPファイルです
・0common_vbscript.asp			：VBScriptのプロジェクト内共通処理を記述したASPファイルです
・TMF600.css					：勤怠基本マスタ固有スタイルのCSSファイルです
・config_busyo.asp				：部署マスタ画面の制御処理とSQLを記述したASPファイルです
・meisai.asp		        	：部署マスタ画面のHTMLを記述したASPファイルです
・meisai_busyojyoi.asp        	：部署上位CD登録画面のHTMLを記述したASPファイルです
・js_common.asp				    ：部署マスタ画面のJavaScript関数を記述したjsファイルです
・search.asp	        		：部署検索画面（レイヤ）の制御処理とSQLを記述したASPファイルです
                            	：部署検索画面（レイヤ）の検索条件HTMLを記述したASPファイルです



部署上位コード	<% = apDataTbl(P_CON_COL_BUSYOJYOICD, 0) %>
部署コード  	<% = apDataTbl(P_CON_COL_BUSYOCD, 0) %>
部署名称	    <% = apDataTbl(P_CON_COL_BUSYONAME, 0) %>
標準生産性	    <% = apDataTbl(P_CON_COL_SEISANSEI, 0) %>
標準接客数  	<% = apDataTbl(P_CON_COL_SEKYAKUSU, 0) %>
調整時間    	<% = apDataTbl(P_CON_COL_TIME, 0) %>
調整方向	    <% = apDataTbl(P_CON_COL_HOKO, 0) %>
変更後名称	    <% = apDataTbl(P_CON_COL_CHGNAME, 0) %>

-->
<%	End If %>
