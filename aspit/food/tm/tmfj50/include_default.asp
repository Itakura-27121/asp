<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
'★★★INCLUDEは最小限になるように調整してください★★★
'
'共通系INCLUDE'
' 帳票を使う場合：common/svfAccessor.aspとcommon_t/vbs_vbscript_print.aspを追加'
' PCでしか使用しない場合：common_t/vbs_multidevice.aspを削除'
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>

<%
'セレクト・検索レイヤ関連INCLUDE'
' セレクト・検索レイヤが無くてもselectbox_param/common.aspは多くの場合必要'
' セレクト・検索レイヤがある場合selectbox_param/common_js.aspも必要'
' あとは必要なaspを追加'
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tmfj50/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../tmfj50/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../tmfj50/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho_shiiresaki/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho_shiiresaki/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho_shiiresaki/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../tmfj50/eigyosho_shiiresaki/EigyoshoSearch_js.asp"-->
<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_const.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_dim.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_dispatcher.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_framework.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_vbsfunction.asp"-->

<!--#INCLUDE FILE="../tmfj50/kensaku_html.asp"-->
<!--#INCLUDE FILE="../tmfj50/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/kensaku_vbs.asp"-->
