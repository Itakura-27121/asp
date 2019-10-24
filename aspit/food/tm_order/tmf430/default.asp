<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.8.3 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 食材承認・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  No.14_004 食の安心情報 「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14.6.27  No.13_001 新受発注システム 却下時の文言変更 by 江崎
'*              : Rev 14.8.20  半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 15.1.5   承認時に表示中の使用食材選択の内容が登録されないバグ修正 by 鈴木
'*              : Rev 14.1.28  フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.7.27  M_業者企業食材 対象食材ID存在チェック追加 by tamura
'*              : Rev 15.8.10  対象食材ID存在チェックのバグ修正 by tamura
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.1.13  共通セレクトの空白チェックで配送ﾊﾟﾀｰﾝが初期化される不具合対応、
'*                             業者企業食材登録から同一企業CD、企業食材CD、業者CD、業者食材CDのデータができる不具合対応 by 森川
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.3.25  仕入実績のある店舗、業態において使用不可食材として更新できないよう修正 by 末永
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'*              : Rev 18.7.23  【保守対応】タイムアウト対応 (loop join 追加) by tamura
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->                      <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->              <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->               <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->                      <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->                          <% 'format関数ファイル(スクリプト作成) %>
<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->        
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->									<%' 仕入先 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->								<%' 仕入先(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->					<%' 食材大分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->				<%' 食材大分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->					<%' 食材中分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->				<%' 食材中分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->		<%' 仕入先配送パターン %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->	<%' 仕入先配送パターン(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->											    <%' 店舗（配送部門） %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->											<%' 店舗（配送部門）(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmf420/KigyoShokuzai_tmf420_Search.asp"-->           <%' 企業食材情報 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/kigyo_shokuzai_tmf420/KigyoShokuzai_tmf420_Search_js.asp"-->        <%' 企業食材情報(JavaScript) %>

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf430/const.asp"-->
<!--#INCLUDE FILE="../tmf430/default_html.asp"-->
<!--#INCLUDE FILE="../tmf430/default_js.asp"-->
<!--#INCLUDE FILE="../tmf430/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/function_html.asp"-->
<!--#INCLUDE FILE="../tmf430/function_js.asp"-->
<!--#INCLUDE FILE="../tmf430/function_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/shokuzai_shonin_html.asp"-->
<!--#INCLUDE FILE="../tmf430/shokuzai_shonin_js.asp"-->
<!--#INCLUDE FILE="../tmf430/shokuzai_shonin_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_shokuzai_html.asp"-->
<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_shokuzai_js.asp"-->
<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_shokuzai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_hanseihin_html.asp"-->
<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_hanseihin_js.asp"-->
<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_hanseihin_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_new_html.asp"-->
<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_new_js.asp"-->
<!--#INCLUDE FILE="../tmf430/kigyo_shokuzai_new_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/gyosha_kigyo_shokuzai_html.asp"-->
<!--#INCLUDE FILE="../tmf430/gyosha_kigyo_shokuzai_js.asp"-->
<!--#INCLUDE FILE="../tmf430/gyosha_kigyo_shokuzai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/confirm_html.asp"-->
<!--#INCLUDE FILE="../tmf430/confirm_js.asp"-->
<!--#INCLUDE FILE="../tmf430/confirm_vbs.asp"-->

<!--#INCLUDE FILE="../tmf430/result_message_html.asp"-->
<!--#INCLUDE FILE="../tmf430/result_message_js.asp"-->
<!--#INCLUDE FILE="../tmf430/result_message_vbs.asp"-->

<%
SESSION("PROCID") = "TMF430"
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
'　|●function_***.asp
'　|　default_***.aspから関数を分離
'　|
'　|●shokuzai_shonin_***.asp
'　|　食材承認画面の処理（※１-a）
'　|
'　|●kigyo_shokuzai_shokuzai_***.asp
'　|　企業食材マスタ(食材)画面の処理（※１-b）
'　|
'　|●kigyo_shokuzai_hanseihin_***.asp
'　|　企業食材マスタ(半製品)画面の処理（※１-c）
'　|
'　|●kigyo_shokuzai_new_***.asp
'　|　企業食材マスタ(新規登録)画面の処理（※１-d）
'　|
'　|●gyosha_kigyo_shokuzai_***.asp
'　|　業者企業食材マスタ画面の処理（※１-e）
'　|
'　|●confirm_***.asp
'　|　確認画面の処理（※２(１-a～eからの遷移先)）
'　|
'　|●result_message_***.asp
'　|　結果メッセージ画面の処理（※３(２からの遷移先)）
'　|
'　|●gyotaiTenpoListWindow.asp
'　|　業態店舗リスト画面の処理（※単独独立動作のポップアップウィンドウ）
'　|
'　|●optionalHaisouPattern_layer_ajax.asp
'　|　追加配送パターン設定レイヤ画面の処理（※レイヤ）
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
