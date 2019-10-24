<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.8.27 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../tmf610/0common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->

<!--#INCLUDE FILE="../tmf610/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../tmf610/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../tmf610/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../tmf610/busho/BushoSelect_js.asp"-->

<!--#INCLUDE FILE="../../common/make_list.asp"-->

<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 従業員マスタ(FCｼﾞｰ用)：開始画面
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 12.4.11  No.303 新勤怠管理(2次フェーズ) by 神田
'*                  : Rev 15.7.14  FCジーログイン時のエラー対応 by 高木
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

	SESSION("PROCID") = "TMF611"

' 初期画面は、従業員マスタ画面
%>
<!--#INCLUDE FILE="../tmf610/config_shain.asp"-->

