<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.9.19 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*              : Rev 14.04.09 1or6週間ずらすボタン追加 by 佐藤
'*              : Rev 14.07.15 include変更 by 山村
'*              : Rev 14.12.25 レイヤーの上部に更新ボタンを追加 by 森川
'*              : Rev 20.10.29 No.134 配送確認カレンダー画面のタブレット対応（s-1057） by 鈴木
'*              : Rev 20.12.17 【保守対応】No.217 臨時配送の設定文言追加対応 by tamura
'*              : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 21.12.23 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応（s-1103） by 吉村
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.8.28 V2A9-1113 配送・締時間設定(臨時）更新時のエラー対応 (help-12231) by 川村
'*              : Rev 24.9.19 V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'************************************************************************

%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf880/const.asp"-->
<!--#INCLUDE FILE="../tmf880/default_html.asp"-->
<!--#INCLUDE FILE="../tmf880/default_js.asp"-->
<!--#INCLUDE FILE="../tmf880/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf880/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf880/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf880/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf880/HaisoPatternSelect.asp"-->
<!--#INCLUDE FILE="../tmf880/HaisoPatternSelect_js.asp"-->


<%
SESSION("PROCID") = "tmf880"
apstrLogName = SESSION("PROCID")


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
'　|●meisai_ajax_search.asp
'　|　カレンダー表示画面処理
'　|
'　|●meisai_ajax_kensaku.asp
'　|　休日・追加配送・締時間設定画面表示
'　|
'　|●meisai_ajax_kensaku_crud.asp
'　|　休日・追加配送・締時間更新処理
'　|
'　|●meisai_ajax_kensaku_data_check.asp
'　|　追加配送・締時間データ存在チェック処理
'　|
'　|●HaisoPatternSelect***.asp
'　|　配送ﾊﾟﾀｰﾝCDのselectbox表示処理
'　|
'　|●meisai_layer_ajax.asp
'　|　meisai_ajax_kensaku.aspの検索条件画面
'　|
'　|●meisai_html.asp
'　|　カレンダー検索部・表示部
'　|
'　|●meisai_js.asp
'　|　javascript処理部分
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
