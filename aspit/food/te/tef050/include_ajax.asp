<!-- include_ajax.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_ajax.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（ajax呼び出し受付asp用）
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
'★★★INCLUDEは最小限になるように調整してください★★★
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->								<%' 共通%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->                        <%' 部署セレクトのみParam化 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->             <%' 部署セレクトボックス Param%>

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../tef050/common.asp"-->
<!--#INCLUDE FILE="../tef050/const.asp"-->
<!--#INCLUDE FILE="../tef050/error.asp"-->
<!--#INCLUDE FILE="../tef050/kensaku.asp"-->
