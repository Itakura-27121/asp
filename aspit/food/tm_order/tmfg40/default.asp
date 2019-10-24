<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.3.30 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 店舗別食材取扱終了設定・初期アクセスファイル
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*  更新履歴    : Rev 15.2.16  取扱終了日（在庫）設定機能追加　店舗ﾛｸﾞｲﾝ機能追加 by 酒匂
'*              : Rev 16.3.30  他ﾕｰｻﾞからの更新チェックで、検索時のワークテーブル作成単位まで条件を絞り込むよう修正 by 森川
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo_shokuzai/KigyoShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo_shokuzai/KigyoShokuzaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo_shokuzai/KigyoShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo_shokuzai/KigyoShokuzaiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfg40/const.asp"-->
<!--#INCLUDE FILE="../tmfg40/default_html.asp"-->
<!--#INCLUDE FILE="../tmfg40/default_js.asp"-->
<!--#INCLUDE FILE="../tmfg40/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfg40/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmfg40/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmfg40/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "tmfg40"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If


Call asInitialize_Default()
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
