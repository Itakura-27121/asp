<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.6.23 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「在庫照会」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.2.19  新規作成 by末永、安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.7   G_在庫照会対象店舗部門Fの登録で店舗Indexを登録していた不具合を修正 by 末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'*              : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'*              : Rev 25.6.23 V2A9-1042 棚卸金額参照テーブルの標準化（s-1323） by 中間
'************************************************************************
' ⇒INCLUDEは最小限になるように調整してください。
%>
<%
'共通系INCLUDE'
' 帳票を使う場合：common/svfAccessor.aspとcommon_t/vbs_vbscript_print.aspを追加'
' PCでしか使用しない場合：common_t/vbs_multidevice.aspを削除'
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<%
'セレクト・検索レイヤ関連INCLUDE'
' セレクト・検索レイヤが無くてもselectbox_param/common.aspは多くの場合必要'
' セレクト・検索レイヤがある場合selectbox_param/common_js.aspも必要'
' あとは必要なaspを追加'
%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSearch_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSearch_js.asp"-->
<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->

<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_html.asp"-->
<!--#INCLUDE FILE="../tgf480/default_js.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->


<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_html.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->

<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_html.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_vbs.asp"-->

<!--#INCLUDE FILE="../tgf480/kensaku_nyushukko_html.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_nyushukko_vbs.asp"-->

<!--#INCLUDE FILE="../tgf480/kensaku_js.asp"-->

<!--#INCLUDE FILE="../tgf480/tenpobumon/TenpoBumonSearch.asp"-->
<!--#INCLUDE FILE="../tgf480/tenpobumon/TenpoBumonSearch_js.asp"-->
<%

SESSION("PROCID") = "tgf480"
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
'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_loss_rate_***.asp
'　|　ロス率検索画面の処理
'　|
'　|●kensaku_loss_rateLoad_meisai.asp
'　|　ロス率明細検索処理時のajax処理
'　|
'　|●kensaku_loss_rateLoad_preview.asp
'　|　ロス率プレビュー処理時のajax処理
'　|
'　|●kensaku_loss_rateLoad_download.asp
'　|　ロス率ダウンロード処理時のajax処理
'　|
'　|●download_loss_rate.asp
'　|　ロス率ダウンロード処理時のsubmit処理
'　|
'　|●kensaku_nyushukko_***.asp
'　|　入出庫一覧検索画面の処理
'　|
'　|●kensaku_nyushukkoLoad_meisai.asp
'　|　入出庫一覧明細検索処理時のajax処理
'　|
'　|●kensaku_nyushukkoLoad_previre.asp
'　|　入出庫一覧プレビュー処理時のajax処理
'　|
'　|●kensaku_nyushukkoLoad_download.asp
'　|　入出庫一覧ダウンロード処理時のajax処理
'　|
'　|●download_nyushukko.asp
'　|　入出庫一覧ダウンロード処理時のsubmit処理
'　|
'　|●kensaku_zaiko_***.asp
'　|　在庫回転期間検索画面の処理
'　|
'　|●kensaku_zaiko_kaitenLoad_meisai.asp
'　|　在庫回転期間明細検索処理時のajax処理
'　|
'　|●kensaku_zaiko_kaitenLoad_download.asp
'　|　在庫回転期間ダウンロード処理時のajax処理
'　|
'　|●download_zaiko_kaiten.asp
'　|　在庫回転期間ダウンロード処理時のsubmit処理
'　|
'　|●kensakuLoad_registLayer.asp
'　|　新規登録レイヤのajax処理
'　|
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
'　|
'　================================================================
'
'
'ファイル説明（画面非依存）
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
