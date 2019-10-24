<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.7.19 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「企業食材一覧」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7   「商品情報管理区分」の表示対応 by 森川
'*              : Rev 14.8.20  半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 15.1.12  検索SQL高速化 by 鈴木
'*              : Rev 15.2.26  食材検索不具合修正 by tamura
'*              : Rev 15.4.24  VB実行ファイル先パス変更 by 安田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 16.3.15  仕入先存在チェック時に企業仕入先マスタのみを見るよう修正 by 森川
'*              : Rev 17.3.7   ワークテーブル登録時のSQLタイムアウトエラー改善 by 末永
'*              : Rev 18.7.19  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->                      <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->                      <% 'JavaScript標準関数ファイル %>
<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->									<%' 仕入先 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->								<%' 仕入先(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->					<%' 食材大分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->				<%' 食材大分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->					<%' 食材中分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->				<%' 食材中分類(JavaScript) %>

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->									<%' 仕入先 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->								<%' 仕入先(JavaScript) %>

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf480/const.asp"-->

<!--#INCLUDE FILE="../tmf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf480/default_html.asp"-->
<!--#INCLUDE FILE="../tmf480/default_js.asp"-->

<!--#INCLUDE FILE="../tmf480/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmf480/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf480/meisai_js.asp"-->

<!--#INCLUDE FILE="../tmf480/koumoku_vbs.asp"-->
<!--#INCLUDE FILE="../tmf480/koumoku_html.asp"-->
<!--#INCLUDE FILE="../tmf480/koumoku_js.asp"-->

<!--#INCLUDE FILE="../tmf480/koumoku_DL_vbs.asp"-->
<!--#INCLUDE FILE="../tmf480/koumoku_DL_html.asp"-->
<!--#INCLUDE FILE="../tmf480/koumoku_DL_js.asp"-->

<!--#INCLUDE FILE="../tmf480/uploadhistory_js.asp"-->

<%
SESSION("PROCID") = "tmf480"		'値はTXX990のような形式のプログラムID
apstrLogName = SESSION("PROCID")
apintFcMode = SYS_PORTAL_ID_LOGIN_KBN_NORMAL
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
'　|　明細検索、表示画面の処理
'　|
'　|●koumoku***.asp
'　|　表示項目設定画面の処理
'　|
'　|●shokuzai_csvDownload.asp
'　|　ダウンロードファイル生成処理
'　|
'　|●upload_***.asp
'　|　ｱｯﾌﾟﾛｰﾄﾞ画面処理、制御
'　|
'　|●uploadhistory_***.asp
'　|　ｱｯﾌﾟﾛｰﾄﾞ履歴画面処理、制御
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
'　|●tmf480.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
