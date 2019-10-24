<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 16.4.5 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/kanrikubun/KanriKubunSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/kanrikubun/KanriKubunSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tbf200/common_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 勤怠データダウンロード：初期画面を表示(ｼﾞｰ本部機能)
'*  備考        :
'*  更新履歴    : Rev 11.5.11  新規作成 by 鈴木
'*              : Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*              : Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*              : Rev 13.10.22 バグ修正 by 吉村
'*				: Rev 14.12.5  勤怠改修４次 by 内田
'*              : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

	SESSION("PROCID") = "TBF201"
    agblnDebugMode = apblnDegugMode
    agstrLogName = SESSION("PROCID")
%>

<!--#INCLUDE FILE="../tbf200/default_Control.asp"-->
