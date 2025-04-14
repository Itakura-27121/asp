<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.4.11 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 応援入力：初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 14.5.22  勤怠日付切替対応 by 高木
'*              : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*              : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 14.11.28 B_勤怠Fの退勤時間なく応援入力された場合のエラー対応 by tamura
'*              : Rev 15.5.22  未締なのに締済みとなってしまうバグ対応 by 高木
'*              : Rev 15.6.8   応援交通費対応 by 田中
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.8   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正
'*              :              従業員検索レイヤ自体を差し替え・ついでにINCLUDE順整理 by 吉村
'*              : Rev 15.10.07 №15_035 店舗ごとに部署作成・時間表記対応 部署セレクトの部署管理単位対応 by 佐藤
'*              : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.4.5   No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'*              : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No9 by 吉村
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->		                                <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->		                                <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->     	                    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->		                        <% 'VBScript標準関数ファイル（任意追加機能） %>

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/busho_tbf010/Busho_Tbf010_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/busho_tbf010/Busho_Tbf010_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../tbf010/common_vbs.asp"-->
<%
	SESSION("PROCID") = "TBF010"
%>

<!--#INCLUDE FILE="../tbf010/default_Control.asp"-->
