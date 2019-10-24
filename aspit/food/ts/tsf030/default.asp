<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.8.28 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 14.9.24  タイムアウトエラー対応 by 内田
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 15.1.5   データ出力処理追加 by 末永
'*              : Rev 15.4.16  伝票検索実行時、検品済伝票は対象としない様修正 by tamura
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.3.18   CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev.16.5.19 No.16_007 ホンダ開発 仕入実績ＤＬの部分を改修 by 吉村
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev.17.10.16【保守対応】同一発注書兼納品書番号に対して備考にNULLと空文字がある場合のエラー対応 by 末永
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 18.6.19  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 By 石川
'*              : Rev.18.8.28 【保守対応】明細単位にて検索時、同一伝票中に検品済のものがある場合、未検品明細の数量を変更した場合にヘッダと明細で金額差異が発生する不具合を修正  by 末永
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->					
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->				
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->				
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf030/const.asp"-->
<!--#INCLUDE FILE="../tsf030/default_html.asp"-->
<!--#INCLUDE FILE="../tsf030/default_js.asp"-->
<!--#INCLUDE FILE="../tsf030/default_vbs.asp"-->

<!--#INCLUDE FILE="../tsf030/meisai_html.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_js.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tsf030/meisai_html_SmartPhone.asp"-->
<!--#INCLUDE FILE="../tsf030/meisai_html_Tablet.asp"-->

<!--#INCLUDE FILE="../tsf030/UserActionLog.asp"-->

<%
SESSION("PROCID") = "tsf030"		'値はTXX990のような形式のプログラムID
apstrLogName = SESSION("PROCID")
apintFcMode = G_CON_FC_MODE_NORMAL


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
'　|●***_Tablet.asp
'　|　タブレット用画面
'　|
'　|●***_SmartPhone.asp
'　|　スマートフォン用画面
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
'　|●ajax_multidevice.asp
'　|　スマートフォン、タブレット画面ヘッダ・フッタ部のHTML
'　|
'　|●UserActionLog.asp
'　|　操作監視ログ出力処理
'　|
'　================================================================
%>
