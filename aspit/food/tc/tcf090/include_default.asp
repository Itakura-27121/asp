<!-- include_default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_default.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（default.asp用）
'*  備考        : default.asp以外からの利用を禁止！！！
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/popup/showImage_include.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tcf090/default_const.asp"-->
<!--#INCLUDE FILE="../tcf090/default_dim.asp"-->
<!--#INCLUDE FILE="../tcf090/default_dispatcher.asp"-->
<!--#INCLUDE FILE="../tcf090/default_framework.asp"-->
<!--#INCLUDE FILE="../tcf090/default_vbsfunction.asp"-->

<!--#INCLUDE FILE="../tcf090/makeKouteihyo_html.asp"-->
<!--#INCLUDE FILE="../tcf090/makeKouteihyo_js.asp"-->
<!--#INCLUDE FILE="../tcf090/makeKouteihyo_vbs.asp"-->

<!--#INCLUDE FILE="../../tm/common/tmf310RecipeLayer_ajax_js.asp"-->

