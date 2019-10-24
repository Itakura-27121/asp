<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'*              : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/layer/detailanalyze/include.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->			    <%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->		    <%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->			    <%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->		    <%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->			    <%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->		    <%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/busho2/Busho2Select.asp"-->			    <%' 部署(企業識別なし版)セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/busho2/Busho2Select_js.asp"-->		    <%' 部署(企業識別なし版)セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->

<%'tb共通INCLUDE'%>
<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../ter070/common.asp"-->
<!--#INCLUDE FILE="../ter070/kensaku.asp"-->
<!--#INCLUDE FILE="../ter070/error.asp"-->
<!--#INCLUDE FILE="../ter070/kensaku_js.asp"-->
