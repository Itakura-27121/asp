<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 17.5.24 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 14.04.15 食材却下 by 樋野
'*              : Rev 14.06.03 名称等をMSゴシックに変更、フォーカス遷移時に入力チェク追加 by 佐藤
'*              : Rev 14.06.10 項目「温度帯」追加
'*              :              企業食材マスタ存在時でも自動承認処理を行う by 江崎
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14.7.16 頭文字 + 業者食材コードで自動付番で自動承認でない場合、自動付番しない by 福岡
'*              : Rev 14.9.17  M_企業食材の大分類が条件の対象となるように修正 by 高木
'*              : Rev 14.9.18  企業食材マスタ削除判断処理変更 by 土井
'*              : Rev 14.10.15 関連商品情報チェック追加 by 西野
'*              : Rev 14.12.3  通知判定時、企業更新ﾌﾗｸﾞ=0の前提条件を追加 by 福岡
'*              : Rev 15.1.19  企業食材名称・企業食材ｶﾅ名称の入力チェックをデフォルト任意に変更 by 福岡
'*              : Rev 15.2.23  登録時に大分類の存在チェックを追加 by 福岡
'*              : Rev 15.4.24  VB実行ファイル先パス変更 by 安田
'*              : Rev 15.6.1   [登録日付]=NULLで[修正日付]<>NULLの食材（企業で新規登録→業者でFTPデータ更新した食材）
'*                             を更新する場合、[修正日付]も更新するよう修正 by 森川
'*              : Rev 15.7.16  承認通知項目がない場合に企業反映日付が更新されないバグ修正 by 福岡
'*              : Rev 15.8.19  自動承認時、大分類CD:0チェック追加 by tamura
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.5.23  No.16_007 ホンダ開発 by 佐藤
'*              : Rev 16.12.9  業者委任が『可』の設定時、業者が変更不可の項目が企業から変更されても、申請の際未承認になる不具合修正 by 力久
'*              : Rev 17.1.26  相場品区分変更後の確認チェックが動作するよう修正、新規登録未承認食材の業者委任不可対象項目変更時、変更されるよう修正 by 末永 
'*              : Rev 17.3.13  コマンド部の横幅を修正 by 末永
'*              : Rev 17.5.24  No.17_028 却下後再申請時に「自動承認区分：更新のみ」でも自動承認される不具合を修正（s-701） by 末永
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->                      <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->              <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->                      <% 'JavaScript標準関数ファイル %>

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->											<%' 企業 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->											<%' 企業(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->					<%' 食材大分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->				<%' 食材大分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->					<%' 食材中分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->				<%' 食材中分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->		<%' 仕入先配送パターン %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->	<%' 仕入先配送パターン(JavaScript) %>

<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->											<%' 企業 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->											<%' 企業(JavaScript) %>

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf490/const.asp"-->
<!--#INCLUDE FILE="../tmf490/default_html.asp"-->
<!--#INCLUDE FILE="../tmf490/default_js.asp"-->
<!--#INCLUDE FILE="../tmf490/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf490/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf490/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf490/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf490/touroku_html.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_js.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_vbs.asp"-->
<!--#INCLUDE FILE="../tmf490/touroku_function_vbs.asp"-->

<!--#INCLUDE FILE="../tmf490/confirm_html.asp"-->
<!--#INCLUDE FILE="../tmf490/confirm_js.asp"-->
<!--#INCLUDE FILE="../tmf490/confirm_vbs.asp"-->

<!--#INCLUDE FILE="../tmf490/result_message_html.asp"-->
<!--#INCLUDE FILE="../tmf490/result_message_js.asp"-->
<!--#INCLUDE FILE="../tmf490/result_message_vbs.asp"-->

<!--#INCLUDE FILE="../tmf490/koumoku_vbs.asp"-->
<!--#INCLUDE FILE="../tmf490/koumoku_html.asp"-->
<!--#INCLUDE FILE="../tmf490/koumoku_js.asp"-->

<!--#INCLUDE FILE="../tmf490/koumoku_DL_vbs.asp"-->
<!--#INCLUDE FILE="../tmf490/koumoku_DL_html.asp"-->
<!--#INCLUDE FILE="../tmf490/koumoku_DL_js.asp"-->

<!--#INCLUDE FILE="../tmf490/uploadhistory_js.asp"-->

<%
SESSION("PROCID") = "TMF490"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If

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
'　|●touroku_***.asp
'　|　業者食材マスタ・登録画面の処理
'　|
'　|●confirm_***.asp
'　|　業者食材マスタ・確認画面の処理
'　|
'　|●result_message_***.asp
'　|　業者食材マスタ・DB更新時の処理
'　|
'　|●ruleInformation_ajax.asp
'　|　業者食材マスタ・食材登録ルール取得処理
'　|
'　|●optionalHaisouPattern_layer_ajax.asp
'　|　業者食材マスタ・追加配送パターンレイヤの処理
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
'　|●tmf490.css
'　|　プログラム固有のスタイルシート
'　|
'　|●koumoku_***.asp
'　|　画面表示項目設定の処理
'　|
'　|●shokuzai_csvDownload.asp
'　|　ダウンロードファイル生成処理
'　|
'　|●upload_***.asp
'　|　アップロード処理
'　|
'　|●uploadhistory_***.asp
'　|　アップロード履歴処理
'　|
'　================================================================
%>
