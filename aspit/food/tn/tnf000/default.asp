<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.3.18 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 発注代行入力・初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.4.3   No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18  No.14_024 国分(受発注) 機能追加 by 末永
'*              : Rev 15.3.11  伝票情報修正レイヤーの発注元伝票番号桁数を修正(8⇒18) by 鈴木
'*              : Rev 15.4.23  No.14_048 国分受発注４次 表示順に「食材コード指定順」を追加 他.. by 藤本
'*              : Rev 16.2.9    No.15_044 国分発注代行アップロード 納品日での絞込対応 by 末永
'*              : Rev 17.1.6   No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 22.3.18   No.318 レスポンス改善対応（s-1144） by 川上
'*  特記事項    : ★★★★★★★★★★★★★★★★★★★★★
'*              : ★ 次回改修時にexe呼び出し個所を改修し、★
'*              : ★ このコメントを削除する事             ★
'*              : ★★★★★★★★★★★★★★★★★★★★★
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%'▽▽▽▽▽ パラメータ化セレクトボックス ▽▽▽▽▽%>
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
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect.asp"-->                   <%' 仕入先発注企業 %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect_js.asp"-->                <%' 仕入先発注企業JavaScript %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch.asp"-->                   <%' 仕入先発注企業検索レイヤー %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch_js.asp"-->                <%' 仕入先発注企業検索レイヤーJavaScript %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect.asp"-->                   <%' 仕入先発注店舗 %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect_js.asp"-->                <%' 仕入先発注店舗JavaScript %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch.asp"-->                   <%' 仕入先発注店舗検索レイヤー %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch_js.asp"-->                <%' 仕入先発注店舗検索レイヤーJavaScript %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/default_html.asp"-->
<!--#INCLUDE FILE="../tnf000/default_js.asp"-->
<!--#INCLUDE FILE="../tnf000/default_vbs.asp"-->

<!--#INCLUDE FILE="../tnf000/meisai_html.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_js.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tnf000/insertRecord_layer_js.asp"-->

<%
SESSION("PROCID") = "tnf000"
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
'　|●meisai_ajax_***.asp
'　|　明細表示Ajaxの処理
'　|
'　|●insertRecord_layer_***.asp
'　|　食材コード無し行追加レイヤー関連の処理
'　|
'　|●inputBikou_layer_***.asp
'　|　発注書備考入力レイヤー関連の処理
'　|
'　|●displayAmountOrdered_layer_***.asp
'　|　発注済数量表示レイヤー関連の処理
'　|
'　|●changeDenpyo_layer_***.asp
'　|　発注元伝票番号・納品日レイヤー関連の処理
'　|
'　|●kakutei_ajax_***.asp
'　|　発注確定明細表示Ajaxの処理
'　|
'　|●kakuteiHistory_ajax_***.asp
'　|　発注確定履歴明細表示Ajaxの処理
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
