<!-- include_ajax.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_ajax.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（ajax呼び出し受付asp用）
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
'★★★INCLUDEは最小限になるように調整してください★★★
'★このファイルはajax呼び出し受付aspでの共通分のみとし、個別のaspで不足を補完してください
' PCでしか使用しない場合：common_t/vbs_multidevice.aspを削除'
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf420/default_const.asp"-->
<!--#INCLUDE FILE="../thf420/default_dim.asp"-->
<!--#INCLUDE FILE="../thf420/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../thf420/UserActionLog.asp"-->
