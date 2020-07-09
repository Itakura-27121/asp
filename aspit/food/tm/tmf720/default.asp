<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 20.7.9 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 仕入先食材マスタ・初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 17.3.8   No.16_073 国分直送システム利用部署追加対応 検索条件「仕入先名」入力後検索実行するとエラーとなる障害対応 by 江崎
'*              : Rev 19.2.12  No.19_003 店舗価格マスタ一覧表示の不具合対応(s-912) by 末永
'*              : Rev 20.7.9   No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<%'▽▽▽▽▽ 仕入先発注セレクトボックス ▽▽▽▽▽%>
<!--#INCLUDE FILE="../../tn/common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect.asp"-->                               <%' 業者食材大分類 %>
<!--#INCLUDE FILE="../../tn/common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect_js.asp"-->                            <%' 業者食材大分類JavaScript %>
<!--#INCLUDE FILE="../../tn/common/gyosha_chu_bunrui/GyoshaChuBunruiSelect.asp"-->                               <%' 業者食材中分類 %>
<!--#INCLUDE FILE="../../tn/common/gyosha_chu_bunrui/GyoshaChuBunruiSelect_js.asp"-->                            <%' 業者食材中分類JavaScript %>
<!--#INCLUDE FILE="../../tn/common/gyosha_sho_bunrui/GyoshaShoBunruiSelect.asp"-->                               <%' 業者食材小分類 %>
<!--#INCLUDE FILE="../../tn/common/gyosha_sho_bunrui/GyoshaShoBunruiSelect_js.asp"-->                            <%' 業者食材小分類JavaScript %>
<!--#INCLUDE FILE="../../tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiText_js.asp"-->                    <%' 発注先仕入先テキストJavaScript %>
<!--#INCLUDE FILE="../../tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch.asp"-->                     <%' 発注先仕入先 %>
<!--#INCLUDE FILE="../../tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch_js.asp"-->                  <%' 発注先仕入先JavaScript %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf720/const.asp"-->
<!--#INCLUDE FILE="../tmf720/default_html.asp"-->
<!--#INCLUDE FILE="../tmf720/default_js.asp"-->
<!--#INCLUDE FILE="../tmf720/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf720/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf720/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf720/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "tmf720"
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
'　|●meisai_ajax_search.asp
'　|　明細検索実行および結果HTML出力処理
'　|
'　|●meisai_ajax_update.asp
'　|　コマンド部の更新ボタン押下時の処理
'　|
'　|●foodInfo_layer_ajax.asp、foodInfo_layer_js.asp
'　|　食材情報設定レイヤの処理
'　|
'　|●foodInfo_layer_ajax_update.asp
'　|　食材情報設定レイヤの更新ボタン・一時保存ボタン押下時の処理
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
