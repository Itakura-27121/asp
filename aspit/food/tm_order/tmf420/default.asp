<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 17.3.24 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 食材承認一覧 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 14.05.27 M_業者企業食材の大分類・中分類更新追加 by福岡
'*              : Rev 14.06.20 却下時に日付範囲条件追加 by福岡
'*              : Rev 14.07.15 include見直し by yamamura
'*              : Rev 14.07.15 明細表示時の処理速度対応 by佐藤
'*              : Rev 14.09.17 FDB取得処理の回数対応 by佐藤
'*              : Rev 14.10.01 一括承認時のタイムアウト回避対応および一括上限対応 by tamura
'*              : Rev 15.1.19  企業食材名称・企業食材ｶﾅ名称未入力時承認は不可とする by福岡
'*              : Rev 15.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.03.24 企業食材CD・名称未設定時リンク表示対応 by 内田
'*              : Rev 15.4.24  業者食材マスタより同時更新時の不具合対応 by 福岡
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 15.9.24  企業食材コード付番ルール頭文字クリア処理追加(バグ対応) by tamura
'*              : Rev 15.10.5  No.15_058 iOS9対応 iPadで透明な四角の枠が画面の左下に表示される現象に対応 by 吉村
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.2.29  更新処理完了前にコマンドボタンが押せてしまう不具合対応 by 森川
'*              : Rev 16.3.15  仕入先存在チェック時に企業仕入先マスタのみを見るよう修正 by 森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'*              : Rev 17.3.24  タブレットで利用できなくなる不具合を修正 by 末永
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf420/const.asp"-->
<!--#INCLUDE FILE="../tmf420/default_html.asp"-->
<!--#INCLUDE FILE="../tmf420/default_js.asp"-->
<!--#INCLUDE FILE="../tmf420/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf420/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf420/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf420/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf420/guidance_html.asp"-->
<!--#INCLUDE FILE="../tmf420/guidance_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmf420/KigyoShokuzai_tmf420_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmf420/KigyoShokuzai_tmf420_Search_js.asp"-->



<%
SESSION("PROCID") = "TMF420"		'値はTXX990のような形式のプログラムID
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
'　|●guidance_***.asp
'　|　ガイダンス画面の処理
'　|
'　|●rireki_***.asp
'　|　履歴検索、表示画面の処理
'　|
'　|●download.asp
'　|　ダウンロード処理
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
