<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.7.22 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->              <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->               <% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->                  <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->              <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->     <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->    <% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->      <% 'VBScript標準関数ファイル（任意追加機能） %>

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->								<%' 共通%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/existstenpo/ExistsTenpoSearch.asp"-->		<%' 条件付き店舗セレクトボックス				%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/existstenpo/ExistsTenpoSearch_js.asp"-->	<%' 条件付き店舗セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kanrikubun/KanriKubunSelect.asp"-->			<%' 管理区分セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kanrikubun/KanriKubunSelect_js.asp"-->		<%' 管理区分セレクトボックス(JavaScript)%>

<!--#INCLUDE FILE="../tmf670/common_vbs.asp"-->
<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 従業員ダウンロード：初期画面を表示
'*	備考			: ===============================================================================================
'*	    			: Rev 18.12.18の対応にてダウンロード項目の取得をベタ書きに変更（旧：systemテーブルから全項目取得）
'*	    			: ※ASP側で項目追加対応が必要な場合は要注意（基本的にASPの改修はない想定）
'*	    			: ===============================================================================================
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                  : Rev 17.11.27 No.17_034 PHPログオン対応・INCLUDEを修正 by 吉村
'*                  : Rev 18.12.18 No.17_088 勤怠大改修PJ_2次 by 力久
'*                  : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************

	SESSION("PROCID") = "TMF670"
%>

<!--#INCLUDE FILE="../tmf670/default_Control.asp"-->
