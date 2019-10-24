<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
'★★★INCLUDEは最小限になるように調整してください★★★
'
'共通系INCLUDE'
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>
<%'できれば削減したい共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<%
'セレクト・検索レイヤ関連INCLUDE'
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_shiiresaki_group/HacchuShiiresakiGroupSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_shiiresaki_group/HacchuShiiresakiGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/haisou_pattern_thf020/HaisouPatternSelect_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf100/default_const.asp"-->
<!--#INCLUDE FILE="../thf100/default_dim.asp"-->
<!--#INCLUDE FILE="../thf100/default_dispatcher.asp"-->
<!--#INCLUDE FILE="../thf100/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../thf100/default_html.asp"-->
<!--#INCLUDE FILE="../thf100/default_js.asp"-->
<!--#INCLUDE FILE="../thf100/default_vbs.asp"-->

<!--#INCLUDE FILE="../thf100/meisai_html.asp"-->
<!--#INCLUDE FILE="../thf100/meisai_js.asp"-->
<!--#INCLUDE FILE="../thf100/meisai_vbs.asp"-->
