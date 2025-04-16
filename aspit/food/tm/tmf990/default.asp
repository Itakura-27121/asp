<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.2.3 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「メニューマスタUL/DL」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 19.9.20 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*              : Rev 22.1.6   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 24.4.1   V2A9-492 メニューマスタＵＬ対応項目の追加（s-1279） by 山下
'*              : Rev 24.7.10  V2A9-492 メニューマスタＵＬ対応項目の追加（s-1279） by 伊藤
'*              : Rev 25.2.3   V2A9-1184 メニューマスタDLができない (help-13180) by 廣瀬
'************************************************************************
' ⇒INCLUDEは最小限になるように減らしてください。
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->


<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf990/const.asp"-->
<!--#INCLUDE FILE="../tmf990/default_html.asp"-->
<!--#INCLUDE FILE="../tmf990/default_js.asp"-->
<!--#INCLUDE FILE="../tmf990/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf990/common_js.asp"-->

<!--#INCLUDE FILE="../tmf990/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf990/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf990/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf990/download_html.asp"-->
<!--#INCLUDE FILE="../tmf990/download_vbs.asp"-->
<!--#INCLUDE FILE="../tmf990/download_js.asp" -->

<%
SESSION("PROCID") = "tmf990"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL

Call asInitialize_Default()

%>
