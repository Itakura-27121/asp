<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.3.13 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「受注予定照会」・初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'*              : Rev 17.10.10 No.17_030  ソフトメリット連携時の固有データのcsvダウンロード機能追加（s-707）by 藤本
'*              : Rev 17.11.28 検索条件で「配送パターンごとに改ページする」を選択するとエラーとなる不具合の修正 by 藤本
'*              : Rev 17.12.11 【保守対応】検索実行時の内部エラー対応 by 末永
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*              : Rev 20.1.30  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川浪
'*              : Rev 21.10.20 【保守対応】 No.296 受注予定照会で検索条件によって数量が異なる不具合(help-7137) by 松尾
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
'*              : Rev 22.4.26  【保守対応】受注予定CSVファイル名について(help-7611) by 井上
'*              : Rev 23.3.14  【保守対応】V2A9-533 受注予定照会 タイムアウトエラー対応(help-9155) by 末永
'*              : Rev 23.4.24  【保守対応】V2A9-673 タイムアウトエラー（受注予定照会）対応(help-9386) by 末永
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.9.19 V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'*              : Rev 24.11.18  【保守対応】V2A9-1164 受注予定照会のタイムアウトエラー対応(help-12824) by 末永
'*              : Rev 24.11.28 【保守対応】V2A9-1168 受注予定照会のタイムアウトエラー対応(help-12835) by 高柳
'*              : Rev 25.3.13 【保守対応】V2A9-1211 受注予定照会タイムアウトエラー対応(help-13476) by tamura
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			<% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"--><% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<%'■企業検索・セレクト %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<%'■仕入先営業所検索・セレクト %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<%'■仕分グループセレクト %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiwake_group/ShiwakeGroupSelect_js.asp"-->
<%'■配送パターンセレクト %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr240/const.asp"-->
<!--#INCLUDE FILE="../tjr240/default_html.asp"-->
<!--#INCLUDE FILE="../tjr240/default_js.asp"-->
<!--#INCLUDE FILE="../tjr240/default_vbs.asp"-->

<!--#INCLUDE FILE="../tjr240/meisai_html.asp"-->
<!--#INCLUDE FILE="../tjr240/meisai_js.asp"-->
<!--#INCLUDE FILE="../tjr240/meisai_vbs.asp"-->



<%
SESSION("PROCID") = "TJR240"		'値はTXX990のような形式のプログラムID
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
'　|●preview_ajax.asp
'　|　帳票出力用ワーク作成処理のサンプル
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
'　|●pop_pdf.asp
'　|　帳票出力ポップアップ画面
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
