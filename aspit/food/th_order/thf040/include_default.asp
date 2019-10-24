<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->     <%'発注入力関連の共通関数'%>

<%
'セレクト・検索レイヤ関連INCLUDE'
' セレクト・検索レイヤが無くてもselectbox_param/common.aspは多くの場合必要'
' セレクト・検索レイヤがある場合selectbox_param/common_js.aspも必要'
' あとは必要なaspを追加'
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_haisou_pattern_thf040/ShiiresakiHaisouPattern_thf040_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_haisou_pattern_thf040/ShiiresakiHaisouPattern_thf040_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo_shokuzai/KigyoShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo_shokuzai/KigyoShokuzaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<%'食の安心情報（レイヤ）'%>
<!--#INCLUDE FILE="../../../food/common_t/layer/safetyfoodinfo/include.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf040/default_const.asp"-->
<!--#INCLUDE FILE="../thf040/default_dim.asp"-->
<!--#INCLUDE FILE="../thf040/default_dispatcher.asp"-->
<!--#INCLUDE FILE="../thf040/default_framework.asp"-->
<!--#INCLUDE FILE="../thf040/default_vbsfunction.asp"-->

<!--#INCLUDE FILE="../thf040/kensaku_html.asp"-->
<!--#INCLUDE FILE="../thf040/kensaku_js.asp"-->
<!--#INCLUDE FILE="../thf040/kensaku_vbs.asp"-->
