<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.6.20 default.asp -->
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
'*  機能概要    : 勤怠データダウンロード：初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.5.11  新規作成 by 鈴木
'*              : Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*              : Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*              : Rev 13.10.22 バグ修正 by 吉村
'*				: Rev 14.8.6   計算式設定で四則演算・優先順位・値の入力対応 by 内田
'*              : Rev 14.12.5  「20141205 勤怠データDLタイムアウト」バグ修正 by 内田
'*				: Rev 14.12.5  勤怠改修４次 by 内田
'*				: Rev 15.5.22  No.15_013 勤怠データダウンロード（応援人件費） by 江崎
'*				: Rev 15.7.3  20150703 勤怠データDLの表示対象データ制御不具合対応 by 江崎
'*				: Rev 15.8.11 No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*              : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 16.10.24 No.16_018 アマノタイムプロ連携(#240) by 藤本
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************

	SESSION("PROCID") = "TBF200"
    agblnDebugMode = apblnDegugMode
    agstrLogName = SESSION("PROCID")
%>

<!--#INCLUDE FILE="../tbf200/default_Control.asp"-->
