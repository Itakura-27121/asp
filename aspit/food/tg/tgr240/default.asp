<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.8.18 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸集計表」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 14.10.24 ログインユーザーがアメイズの場合、月別総平均単価の計算方法をアメイズ仕様に変更 by 佐藤
'*              : Rev 15.3.6 新在庫棚卸管理システム対応 by 森川
'*              : Rev 15.4.3 レスポンス対応(ワーク作成処理を分割) by 福岡
'*              : Rev 15.9.2 実棚未入力の食材を集計値に含まない条件の場合も理論値で集計表示される不具合対応 by 高木
'*              : Rev 18.2.28 No.18_007 棚卸集計表のタイムアウトエラー改善(s-825) by 西野 
'*              : Rev 20.3.2 棚卸集計表にて「プレビュー」と「全データ出力」で表示される帳票に差異がある不具合対応 by 廣瀬
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'*              : Rev 23.3.2 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'*              : Rev 23.4.14  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'*              : Rev 25.6.23 V2A9-1042 棚卸金額参照テーブルの標準化（s-1323） by 中間
'************************************************************************
' ⇒INCLUDEは最小限になるように減らしてください。
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->         <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"--><% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->  <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<%'店舗セレクト時の店舗インデックス取得用 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->


<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgr240/const.asp"-->
<!--#INCLUDE FILE="../tgr240/default_html.asp"-->
<!--#INCLUDE FILE="../tgr240/default_js.asp"-->
<!--#INCLUDE FILE="../tgr240/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgr240/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgr240/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgr240/meisai_vbs.asp"-->



<%
SESSION("PROCID") = "tgr240"        '値はTXX990のような形式のプログラムID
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
'　|　帳票出力用ワーク作成処理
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
