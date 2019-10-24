<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.2.19 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「在庫照会」・初期アクセスファイル(ジーログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 末永、安田
'************************************************************************
' ⇒INCLUDEは最小限になるように調整してください。
%>
<%
'共通系INCLUDE'
' 帳票を使う場合：common/svfAccessor.aspとcommon_t/vbs_vbscript_print.aspを追加'
' PCでしか使用しない場合：common_t/vbs_multidevice.aspを削除'
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSearch_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSearch_js.asp"-->
<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->

<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_html.asp"-->
<!--#INCLUDE FILE="../tgf480/default_js.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->


<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_html.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->

<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_html.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_vbs.asp"-->

<!--#INCLUDE FILE="../tgf480/kensaku_nyushukko_html.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_nyushukko_vbs.asp"-->

<!--#INCLUDE FILE="../tgf480/kensaku_js.asp"-->

<!--#INCLUDE FILE="../tgf480/tenpobumon/TenpoBumonSearch.asp"-->
<!--#INCLUDE FILE="../tgf480/tenpobumon/TenpoBumonSearch_js.asp"-->
<%

SESSION("PROCID") = "tgf481"
If apblnConst_DebugMode Then
    apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_SEE


Call asInitialize_Default()


'ファイル説明（画面非依存）
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　================================================================
%>
