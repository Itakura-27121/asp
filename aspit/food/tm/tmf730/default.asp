<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.1.24 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 仕入先オーダーブックマスタ・初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 25.1.24  help-13182 オーダーブックのアクセス集中エラー by 吉村
'*  特記事項    : ★★★★★★★★★★★★★★★★★★★★★
'*              : ★ 次回改修時にexe呼び出し個所を改修し、★
'*              : ★ このコメントを削除する事             ★
'*              : ★★★★★★★★★★★★★★★★★★★★★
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
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect.asp"-->                   <%' 仕入先発注企業 %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect_js.asp"-->                <%' 仕入先発注企業JavaScript %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch.asp"-->                   <%' 仕入先発注企業検索レイヤー %>
<!--#INCLUDE FILE="../../tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch_js.asp"-->                <%' 仕入先発注企業検索レイヤーJavaScript %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<!--#INCLUDE FILE="../tmf730/default_html.asp"-->
<!--#INCLUDE FILE="../tmf730/default_js.asp"-->
<!--#INCLUDE FILE="../tmf730/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf730/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf730/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf730/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "tmf730"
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
