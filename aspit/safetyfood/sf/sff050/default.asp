<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.9.27 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.7.24  版数を001とする by 鈴木
'*              : Rev 12.4.16  タブレット端末での表示に対応 by 鈴木
'*              : Rev 12.10.15 「予算グループ」の追加 by 吉村
'*              : Rev 12.11.13 見積作成支援対応 by 田坂
'*              : Rev 13.8.8   国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 13.9.24  項目選択ダウンロード対応 by 成尾
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'*  			: Rev 13.10.31 画像ファイル名 取得方法変更 by tamura
'*  			: Rev 16.2.5   統計部門の区分変更対応 by 鈴木
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 17.6.8   No.17_032  国分商品情報検索改修（営業問合先）要注意仕入先画像変更 by 西野
'*              : Rev 17.6.8   【保守対応】アクセスランキング順でのDL時に発生するエラーを修正 by 末永
'*              : Rev 17.8.31  【保守対応】ランキングの表示順を修正 by 鈴木
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 18.1.12  No.17_065 商品情報検索システム改修_2次 by 矢俣
'*              : Rev 18.1.22  PBサインの区分値変更への対応漏れ修正、空白をキーワード登録しない by 鈴木
'*              : Rev 19.1.7   No.18_050 国分様商品情報検索機能改修(s-892) by 松尾み
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*              : Rev 20.12.14 No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064）PB区分名称変更暫定対応 by 鈴木
'*              : Rev 21.11.11 【保守対応】「ネット通販サイン」ラベル変更のお願い by 鈴木
'*              : Rev 21.12.1 No.210 商品情報検索機能のPBサイン仕様改修（s-1088） by 川上
'*              : Rev 21.12.1 No.275 商品情報検索 要注意仕入先仕様の改修（s-1127） by 川上
'*              : Rev 22.1.6   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応 by 中間
'*              : Rev 23.2.22   V2A9-419 ios16-android12対応 by メーダーヴィ
'*              : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'*              : Rev 24.7.31  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 24.9.27  V2A9-1079 商品情報検索システム PB商品項目の定義変更対応（s-1351） by 村山
'************************************************************************

'==========================================================================
'
'■imagesフォルダ
'　sff05*でのみ利用する画像ファイルをこのフォルダ以下に配置する。
'
'■jyokenフォルダ
'　検索条件に関わる処理をこのフォルダ以下に配置する。
'　ひとつの条件につき、１ファイルを作成してinclude.aspで各ファイルをincludeする。
'　各ファイルにはその条件固有のHTML、SQL生成処理等を記載する。
'　include.aspには各条件をまとめた処理を記載する。
'
'□ajax_*.asp
'　ajax処理時の読み込みファイルに"ajax_"のプロフィックスを付加。
'　
'　　○ajax_execute_search_display.asp
'　　　明細表示用の検索処理を実行する。この機能のメインとなる処理。
'　　○ajax_execute_search_download.asp
'　　　ダウンロード用の検索処理を実行する。明細表示用の検索処理とは中身が微妙に異なる。
'
'
'□jyoken_*.asp
'　条件入力画面に関する処理を記載する。
'
'□meisai_*.asp
'　明細表示画面に関する処理を記載する。
'
'□layer_*.asp
'　レイヤー(擬似ポップアップ)に関する処理を記載する。
'
'□common_*.asp
'　全画面に共通の処理を記載する。
'
'□file_download.asp
'　ファイルダウンロード時にダウンロードダイアログを開く為のレスポンスを生成する。
'
'　※注※
'　　HTML、Javascript、VBscriptそれぞれファイルを分けて記載している。
'　　(*_html.asp、*_js.asp、*_vbs.asp)
'
'==========================================================================

'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff050/jyoken/include.asp"-->
<!--#INCLUDE FILE="../sff050/common_html.asp"-->
<!--#INCLUDE FILE="../sff050/common_js.asp"-->
<!--#INCLUDE FILE="../sff050/common_vbs.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<!--#INCLUDE FILE="../sff050/jyoken_html.asp"-->
<!--#INCLUDE FILE="../sff050/jyoken_js.asp"-->
<!--#INCLUDE FILE="../sff050/jyoken_vbs.asp"-->
<!--#INCLUDE FILE="../sff050/meisai_html.asp"-->
<!--#INCLUDE FILE="../sff050/meisai_js.asp"-->
<!--#INCLUDE FILE="../sff050/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../sff050/layer_html.asp"-->
<!--#INCLUDE FILE="../sff050/layer_js.asp"-->
<%
SESSION("PROCID") = P_CON_PGID
%>
<!--#INCLUDE FILE="../sff050/default_vbs.asp"-->
