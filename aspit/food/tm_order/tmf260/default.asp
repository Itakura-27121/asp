<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.2.28 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.1.28  処理修正,複写ﾌﾃｯﾌﾟ化 by 原田
'*              : Rev 14.7.11  OBﾒﾝﾃ区分=1(可)の場合、優先順位変更可とする by 福岡
'*              : Rev 14.7.15  Include見直し by yamamura
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'*              : Rev 14.10.23 仕入先ログイン時・発注分類設定単位を変更したときの不具合対応 by 森川
'*              : Rev 14.11.14 企業未承認を含むかつセレクトの条件指定して検索時にエラーとなる不具合を修正 by 田坂
'*              : Rev 14.11.20 業態変更後の初回仕入先先選択がキャンセルされるバグ修正
'*              :              選択分押下時に明細が存在しない場合にエラーが発生するバグ修正 by 鈴木
'*              : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*              : Rev 15.10.5  No.15_058 iOS9対応 レイヤーのレイアウト調整 by 吉村
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'*              : Rev 17.3.16  No.16_103 同一店舗名称の場合OBマスタが複写できない件の改善 by 力久
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更(店舗単位のみ) by 矢俣
'*              : Rev 19.5.31  【保守対応】誤記訂正 by tamura
'*              : Rev 19.10.25 No.19_035  ios12,android9対応(s-978) by ogawa
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.3.4   【保守対応】No.111 オーダーブックで複数指定をするとエラーになる(help-5316) by 吉村み
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="default_html.asp"-->
<!--#INCLUDE FILE="default_js.asp"-->
<!--#INCLUDE FILE="default_vbs.asp"-->

<!--#INCLUDE FILE="meisai_html.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="meisai_vbs.asp"-->

<!--#INCLUDE FILE="copy_html.asp"-->
<!--#INCLUDE FILE="copy_js.asp"-->

<!--#INCLUDE FILE="meisai_ajax_search_js.asp"-->

<%
SESSION("PROCID") = "TMF260"		'値はTXX990のような形式のプログラムID
apstrLogName = SESSION("PROCID")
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
'　|　明細検索画面の処理
'　|
'　|●meisai_ajax_search_***.asp
'　|　明細検索処理
'　|
'　|●meisai_ajax_update_***.asp
'　|　明細の更新処理
'  |
'　|●copy_***.asp
'　|　複写画面の処理
'　|
'　|●copy_ajax_search_***.asp
'　|　複写元・複写先検索処理
'  |
'　|●copy_ajax_update_***.asp
'　|　複写先の更新処理
'  |
'　|●Period_ajax_***.asp
'　|　発注分類の利用期間の検索、表示処理
'  |
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●tmf260.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
