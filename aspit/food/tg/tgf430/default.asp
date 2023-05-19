<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.5.18 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 振替伝票(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by 成尾
'*              : Rev 14.6.13  引継パラメータ変更(店舗Idx→店舗CD) by 福岡
'*              : Rev 14.7.13  Include修正 by 山村
'*              : Rev 14.11.12 同一振替条件で同一半製品の自動生産が複数回発生する場合に数量が正しくなくなるバグ修正
'*              :              G_振替F、G_自動生産F_振替にキー項目追加 by 鈴木
'*              : Rev 15.1.14  データ修正不可時食材表示機能追加(不具合対応) by tamura
'*              : Rev 15.2.11  食材検索レイヤの共通化
'*              :              在庫照会からの遷移機能追加 by  末永
'*              : Rev 15.7.2   棚卸実施単位が店舗単位の場合、未設定を表示(不具合対応) by tamura
'*              : Rev 15.8.6   新規登録時、振替数量が全て０の場合の振替データの不整合対応 by 高木
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.12.3  タイムアウト対応(VM_店舗使用ﾒﾆｭｰ廃止) by tamura
'*              : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'*              : Rev 16.5.11  振替目的マスタが存在しない場合のメッセージ表示不具合修正 by 江崎
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'*              : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No17 by 吉村
'*              : Rev 22.4.8   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'*              : Rev 22.5.9   V2A9-369 振替伝票0更新対応(help-7763) by 吉村
'*              : Rev 23.5.18   V2A9-495 振替伝票作成時の挙動変更（s-1221） by 吉田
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->

<!--#INCLUDE FILE="../common/layer_shokuzai/layer_html.asp"-->
<!--#INCLUDE FILE="../common/layer_shokuzai/layer_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/default_html.asp"-->
<!--#INCLUDE FILE="../tgf430/default_js.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgf430/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tgf430/jouken_html.asp"-->
<!--#INCLUDE FILE="../tgf430/jouken_js.asp"-->
<!--#INCLUDE FILE="../tgf430/jouken_vbs.asp"-->

<!--#INCLUDE FILE="../tgf430/FurikaeMokuteki/FurikaeMokutekiSelect.asp"-->
<!--#INCLUDE FILE="../tgf430/FurikaeMokuteki/FurikaeMokutekiSelect_js.asp"-->

<!--#INCLUDE FILE="../tgf430/FurikaeMokuteki/FurikaeMokutekiSearch.asp"-->
<!--#INCLUDE FILE="../tgf430/FurikaeMokuteki/FurikaeMokutekiSearch_js.asp"-->

<!--#INCLUDE FILE="../tgf430/KamokuSelect/FurikaeKamokuSelect_js.asp"-->

<!--#INCLUDE FILE="../tgf430/layer_html.asp"-->
<!--#INCLUDE FILE="../tgf430/layer_js.asp"-->

<!--#INCLUDE FILE="../tgf430/Bumon_All/BumonSelect_js.asp"-->

<!--#INCLUDE FILE="../tgf430/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../tgf430/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../tgf430/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../tgf430/tenpo/TenpoSearch_js.asp"-->


<%
SESSION("PROCID") = "tgf430"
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
'　|●pattern_***.asp
'　|　パターン設定画面の処理…ページ遷移の実装サンプル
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
