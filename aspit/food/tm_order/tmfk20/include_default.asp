<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->  <%'VBScript標準関数サブファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfk20/default_const.asp"-->
<!--#INCLUDE FILE="../tmfk20/default_dim.asp"-->
<!--#INCLUDE FILE="../tmfk20/default_dispatcher.asp"-->
<!--#INCLUDE FILE="../tmfk20/default_framework.asp"-->
<!--#INCLUDE FILE="../tmfk20/default_vbsfunction.asp"-->

<!--#INCLUDE FILE="../tmfk20/kensaku_html.asp"-->
<!--#INCLUDE FILE="../tmfk20/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tmfk20/kensaku_vbs.asp"-->

<%
'セレクト・検索レイヤ関連INCLUDE'
' セレクト・検索レイヤが無くてもselectbox_param/common.aspは多くの場合必要'
' セレクト・検索レイヤがある場合selectbox_param/common_js.aspも必要'
' あとは必要なaspを追加'
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<% If apstrWkComType = CON_HONBU Then %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmfk20/KigyoShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmfk20/KigyoShokuzaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20/HacchuBunruiGyotai_tmfk20_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20/HacchuBunruiGyotai_tmfk20_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20/HacchuBunruiGyotai_tmfk20_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20/HacchuBunruiGyotai_tmfk20_Search_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20/HacchuBunruiTenpo_tmfk20_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20/HacchuBunruiTenpo_tmfk20_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20/HacchuBunruiTenpo_tmfk20_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20/HacchuBunruiTenpo_tmfk20_Search_js.asp"-->

<% ElseIf apstrWkComType = CON_SIIRE Then %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmfk20_shiiresaki/KigyoShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmfk20_shiiresaki/KigyoShokuzaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20_shiiresaki/HacchuBunruiGyotai_tmfk20_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20_shiiresaki/HacchuBunruiGyotai_tmfk20_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20_shiiresaki/HacchuBunruiGyotai_tmfk20_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20_shiiresaki/HacchuBunruiGyotai_tmfk20_Search_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20_shiiresaki/HacchuBunruiTenpo_tmfk20_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20_shiiresaki/HacchuBunruiTenpo_tmfk20_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20_shiiresaki/HacchuBunruiTenpo_tmfk20_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tenpo_tmfk20_shiiresaki/HacchuBunruiTenpo_tmfk20_Search_js.asp"-->

<% End If %>