<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.3.5 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->

<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->

<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<!--#INCLUDE FILE="../tsf230/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/maintenance_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 会計連携ダウンロード：初期画面を表示
'*  備考        : 
'*  更新履歴    : Rev 11.11.4  新規作成 by 高木
'*              : Rev 12.3.30  FC企業セレクトボックス表示対象を[店舗]→[店舗+本部]に修正 by 田坂
'*              : Rev 12.3.30  FC企業レイヤが正しく表示されない不具合を修正 by 田坂
'*              : Rev 12.4.6   DL前実行ｽﾄｱﾄﾞ名追加 by 田坂
'*              : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*              : Rev 12.5.9   yymmdd(和暦)フォーマットに対応（商奉行対応） by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.2.21  変換表設定レイヤのレイアウトが崩れている部分を修正(help-3384) by 末永
'*              : Rev 19.9.5   No.18_015 軽減税率対応(s-57) 区分値説明を追加 by 岩武
'*              : Rev 19.11.28 No.26 会計連携ダウンロードタイムアウトエラーの改善（s-1011） by 松尾
'*              : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No26 by 吉村
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'*              : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'*              : Rev 23.1.11  V2A9-486 売上日報入力の機能追加リリース後対応 by tamura
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'*              : Rev 25.3.5  V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376）by 戸田
'************************************************************************

	SESSION("PROCID") = "TSF230"
%>

<!--#INCLUDE FILE="../tsf230/default_Control.asp"-->
