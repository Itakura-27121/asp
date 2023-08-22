<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.8.17 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「在庫ダウンロード」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 19.2.21   変換表設定レイヤのレイアウトが崩れている部分を修正(help-3384) by 末永
'*              : Rev 19.11.7  No.19_029 棚卸ダウンロードの項目追加(s-929) by 川村   
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.6.20  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈 
'*              : Rev 22.11.11 【保守対応】V2A9-452 在庫DL アクセス集中エラー対応 by 西野
'*              : Rev 23.7.31  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'*              : Rev 23.8.17  No.281 在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************
' ⇒INCLUDEは最小限になるように減らしてください。
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->

<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			<% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tgf460/daichubunrui/DaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../tgf460/daichubunrui/DaiChuBunruiSelect_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf460/const.asp"-->
<!--#INCLUDE FILE="../tgf460/default_html.asp"-->
<!--#INCLUDE FILE="../tgf460/default_js.asp"-->
<!--#INCLUDE FILE="../tgf460/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgf460/common_js.asp"-->

<!--#INCLUDE FILE="../tgf460/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgf460/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgf460/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tgf460/pattern_html.asp"-->
<!--#INCLUDE FILE="../tgf460/pattern_js.asp"-->
<!--#INCLUDE FILE="../tgf460/pattern_vbs.asp"-->

<!--#INCLUDE FILE="../tgf460/convert_html.asp"-->
<!--#INCLUDE FILE="../tgf460/convert_js.asp"-->
<!--#INCLUDE FILE="../tgf460/convert_vbs.asp"-->

<!--#INCLUDE FILE="../tgf460/download_html.asp"-->
<!--#INCLUDE FILE="../tgf460/download_vbs.asp"-->
<!--#INCLUDE FILE="../tgf460/download_js.asp" -->
<%
SESSION("PROCID") = "TGF460"		'値はTXX990のような形式のプログラムID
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
'　|●daichubunrui
'　|　このプログラムでのみ利用する食材分類セレクトボックスを配置する。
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
'　|　パターン設定画面の処理
'　|
'　|●convert_***.asp
'　|　変換表設定画面の処理
'　|
'　|●download_***.asp
'　|　ダウンロード画面の処理
'　|
'　|●downloadHistory_***.asp
'　|　定期出力実行履歴画面の処理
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
