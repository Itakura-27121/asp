<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.4.11 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  新規作成 by森川
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 16.10.3  No.16_036 売掛元帳機能追加対応 by 佐藤
'*              : Rev 17.4.3   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 17.9.25  No.17_040　内部エラー修正 by 松尾
'*              : Rev 18.4.22  17_081 新サーバー移行作業 by 鈴木
'*              : Rev 19.4.23  No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.9   No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 PHP機能からの遷移に対応 by 鈴木
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'*              : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 23.6.8   V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*              : Rev 23.7.3   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.1.11  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 森口
'*              : Rev 24.3.4   V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by 伊藤
'*              : Rev 24.4.5   V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 24.8.19  V2A9-856 iOS17・Android13対応（s-1248） by 高柳
'*              : Rev 24.9.19  V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/haisou_route/HaisouRouteSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/haisou_route_group/HaisouRouteGroupSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/haisou_route/HaisouRouteSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/haisou_route_group/HaisouRouteGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/tn/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/make_list.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr080/const.asp"-->
<!--#INCLUDE FILE="../tjr080/default_html.asp"-->
<!--#INCLUDE FILE="../tjr080/default_js.asp"-->
<!--#INCLUDE FILE="../tjr080/default_vbs.asp"-->

<!--#INCLUDE FILE="../tjr080/meisai_html.asp"-->
<!--#INCLUDE FILE="../tjr080/meisai_js.asp"-->
<!--#INCLUDE FILE="../tjr080/meisai_vbs.asp"-->



<%
SESSION("PROCID") = "TJR080"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If


Call asInitialize_Default()


'フォルダ説明
'　================================================================
'　|
'　|●images
'　|　このプログラムでのみ利用する画像ファイルを配置する。
'　|
'　================================================================
'
'
'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●pop_pdf.asp
'　|　帳票の出力
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
