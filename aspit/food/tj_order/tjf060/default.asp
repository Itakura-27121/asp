<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.6 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by 安田
'*              : Rev 14. 7.30 数値丸め処理マイナス対応 by 安田
'*              : Rev 14. 8. 1 買掛締チェックで利用するビューを変更 by 鈴木
'*                             画面遷移前確認ﾒｯｾｰｼﾞ追加・返品伝票数量ﾏｲﾅｽ入力ﾁｪｯｸ追加 by 安田
'*              : Rev 14.8.8   タイムアウトエラー対応 by tamura
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*              : Rev 14.10.20 部門が存在する店舗で部門:0登録される不具合対応 by 安田
'*              : Rev 14.11. 4 確定キャンセル後食材を削除して再確定すると金額が不正となる不具合対応 by 西野
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'*              : Rev 17.5.26  【保守対応】ｵｰﾀﾞｰﾌﾞｯｸ登録状況：登録済のデータが正しく絞り込まれない不具合を修正（help-1016） by 末永
'*              : Rev 17.9.25  No.17.040　内部エラー修正 by 松尾
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 17.12.25 【保守対応】科目セレクトボックスが読み込まれるまでは確定できないよう制御を追加、スマホ・タブレット表示制御修正 by 末永
'*              : Rev 18.4.23  No.17_081 新サーバー移行作業 レスポンス改善 by 鈴木
'*              : Rev 18.5.17  レスポンス改善 by 末永
'*              : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*              : Rev 18.7.9   レスポンス改善（tempテーブル追加） by 末永
'*              : Rev 18.12.7  【保守対応】タイムアウト対応 (LOOP JOIN 削除) by tamura
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No36 by 吉村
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../tjf060/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/tn/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjf060/const.asp"-->
<!--#INCLUDE FILE="../tjf060/default_html.asp"-->
<!--#INCLUDE FILE="../tjf060/default_js.asp"-->
<!--#INCLUDE FILE="../tjf060/default_vbs.asp"-->

<!--#INCLUDE FILE="../tjf060/meisai_html.asp"-->
<!--#INCLUDE FILE="../tjf060/meisai_js.asp"-->
<!--#INCLUDE FILE="../tjf060/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tjf060/meisai_html_tablet.asp"-->
<!--#INCLUDE FILE="../tjf060/meisai_html_smartphone.asp"-->

<!--#INCLUDE FILE="../tjf060/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tjf060/kensaku_tablet_smartphone.asp"-->
<%
SESSION("PROCID") = "tjf060"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL
apstrDateTime = cfSetDatetime()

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
'　|　表示画面の処理
'　|
'　|●kensaku_***.asp
'　|　食材画面の処理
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
