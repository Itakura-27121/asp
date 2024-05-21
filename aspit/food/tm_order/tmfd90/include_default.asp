<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*              : 部門セレクト用includeの追加（Rev 24.5.15）
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）by 村山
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
' セレクト・検索レイヤが無くてもselectbox_shiiresaki/common.aspは多くの場合必要'
' セレクト・検索レイヤがある場合selectbox_param/common.asp、common_js.aspも必要'
' あとは必要なaspを追加'
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank/BankSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank/BankSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank/BankSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank/BankSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSearch_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfd90/default_const.asp"-->
<!--#INCLUDE FILE="../tmfd90/default_dim.asp"-->
<!--#INCLUDE FILE="../tmfd90/default_dispatcher.asp"-->
<!--#INCLUDE FILE="../tmfd90/default_framework.asp"-->
<!--#INCLUDE FILE="../tmfd90/default_vbsfunction.asp"-->

<!--#INCLUDE FILE="../tmfd90/kensaku_html.asp"-->
<!--#INCLUDE FILE="../tmfd90/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tmfd90/kensaku_vbs.asp"-->

<!--#INCLUDE FILE="../tmfd90/csvDownload_Config.asp"-->
