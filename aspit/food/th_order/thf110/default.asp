<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.3.10 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「週間発注入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 14.7.12  include修正 by やまむら
'*              : Rev 14.9.9   商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 14.12.24 IE8で100件表示後のページ遷移がエラーとなる現象を回避 by 森川
'*              : Rev 15.2.24  締時間設定無しチェックを廃止 by 鈴木
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 15.9.25  発注データが無いと摘要リンクが表示されない不具合に対応 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.1.28  検索処理時のレスポンス対応（発注量の更新SQL、前週累計発注締済量の更新SQLのレスポンス改善) by 森川
'*              : Rev 16.2.2   検索処理時のレスポンス対応_2（暫定版：INSERT時にRECOMPILEさせない対応　等） by 森川
'*              : Rev 16.2.8   検索処理時のレスポンス対応_3 （共通APIでRECOMPILEさせない対応　等）
'*              :              前週累計発注量が計算されない不具合対応、IE9のレイアウト異常対応 by 森川
'*              : Rev 16.3.14  ウインドウサイズが小さい時に明細の先頭のテキストボックスの上部が隠れる不具合対応 by 森川
'*              : Rev 16.6.7   PC以外の場合、入力チェックエラー時に、前の値に戻すように修正 by 吉村
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'*              : Rev 16.9.1   発注想定日が配送不可の場合に、他の週の同曜日が確定入力納品日となってしまう不具合対応 by 森川
'*              : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.9  発注分類の連動設定を修正 by 吉村
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              :              数値入力用InputNumber導入（タブレット・スマートフォン） by 吉村
'*              : Rev 17.1.26  No.16_055 iOS10対応(ダブルタップやピンチ操作での拡大操作を禁止) by 藤本
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'*              : Rev 17.6.1   No.17_029  Androidタブレット　Chrome最新版（57.0.2987.132）対応 by 力久
'*              : Rev 17.8.10  No.17_043 更新ボタン非表示対応・部門名、仕入先名の未取得チェック追加 by 松尾
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              :             【保守対応】タイムアウト対応(afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork インデックス指定) by tamura
'*              : Rev 18.9.19 【保守対応】部門DB側チェック追加(help-2478) by tamura
'*              : Rev 18.11.26 No.18_049 タイムアウト・内部エラー改善(s-894) by 鈴木
'*              : Rev 19.8.28  【保守対応】 明細部のレイアウト不具合対応(help-4258) by 末永
'*              : Rev 19.9.30  【保守対応】 タイムアウト時間延長対応（30s→150s）(help-4615) by 末永
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 小川・川浪
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.8.12  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 22.2.1   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.5.9   V2A9-1060 【週間発注入力】入力ができない日がある(help-11487) by 森口
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'*  			: Rev 25.01.29 V2A9-1185 help-13204 発注実績の詳細を確認したい by 廣瀬
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/haisou_pattern_thf020/HaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/layer/safetyfoodinfo/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf110/const.asp"-->
<!--#INCLUDE FILE="../thf110/common.asp"-->
<!--#INCLUDE FILE="../thf110/UserActionLog.asp"-->
<!--#INCLUDE FILE="../thf110/default_html.asp"-->
<!--#INCLUDE FILE="../thf110/default_js.asp"-->
<!--#INCLUDE FILE="../thf110/default_vbs.asp"-->

<!--#INCLUDE FILE="../thf110/meisai_html.asp"-->
<!--#INCLUDE FILE="../thf110/meisai_js.asp"-->
<!--#INCLUDE FILE="../thf110/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "THF110"		'値はTXX990のような形式のプログラムID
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
'　|●sample_***.asp
'　|　共通部品使用サンプル画面の処理…セレクトボックス・検索レイヤの実装サンプル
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
