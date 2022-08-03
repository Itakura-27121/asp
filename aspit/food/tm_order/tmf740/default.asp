<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.7.22 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「オーダーブックダウンロード」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 14.5.19  ｵｰﾀﾞｰﾌﾞｯｸ印刷画面への遷移追加 by 原田
'*              : Rev 14.7.8   仕入先ログイン時処理修正 by 福岡
'*              : Rev 15.1.28  レスポンス対応 by 福岡
'*              : Rev 15.2.17  店舗ログイン時のエラー対応 by 福岡
'*              : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*              : Rev 16.6.1   No.16_010 複数店舗対象オーダーブックアップロード(#224) 対応 エラーデータあり時も発注分類別の結果件数を表示できるように修正 by 吉村
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*              : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'*              : Rev 17.4.20  店舗ログイン時アップロード失敗する不具合を修正 by 末永
'*              : Rev 17.10.27 【保守対応】40MB以上のデータダウンロード時に一部のデータが取得出来ない不具合対応 by 末永
'*              : Rev 19.10.31 No.19_039 仕入先側のオーダーブックのアップロードについて(s-1004) by 廣瀬
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No33&34 by 吉村
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<!--#INCLUDE FILE="../tmf740/default_html.asp"-->
<!--#INCLUDE FILE="../tmf740/default_js.asp"-->
<!--#INCLUDE FILE="../tmf740/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf740/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf740/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf740/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf740/zyoukyou_layer_js.asp"-->

<%
SESSION("PROCID") = "TMF740"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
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
'　|●download.asp
'　|　ダウンロード処理
'　|
'　|●regist.asp
'　|　進捗率ダウンロード処理
'　|
'　|●hacchu_ajax_search.asp
'　|　発注分類の中身表示処理（アップロード履歴から開く画面）
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●upload_***.asp
'　|　アップロード画面処理と制御
'　|
'　|●uploadHistory_***.asp
'　|　アップロード履歴画面処理と制御
'　|
'　|●zyoukyou_***.asp
'　|　登録状況DLの画面処理と制御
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
'　|●tmf740.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
