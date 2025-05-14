<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.04.15 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.11.6  新規作成 by 神田
'*              : Rev 13.10.9  No.13_017 国分(商品検索改修) アップロード処理のバグ修正 by 吉村
'*  			: Rev 13.10.31  画像ファイル名 取得方法変更 by tamura
'*              : Rev 16.10.31  タイトル部が途中改行されていた不具合修正 by 末永
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'*              :Rev 25.04.15 V2A9-1105 スマートフォン・タブレット端末のAndroid14対応 by 川﨑
'*  特記事項    : ★★★★★★★★★★★★★★★★★★★★★
'*              : ★ 次回改修時にexe呼び出し個所を改修し、★
'*              : ★ このコメントを削除する事             ★
'*              : ★★★★★★★★★★★★★★★★★★★★★
'************************************************************************

'==========================================================================
'
'■imagesフォルダ
'　sff230でのみ利用する画像ファイルをこのフォルダ以下に配置する。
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
%>

<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff230/jyoken/include.asp"-->
<!--#INCLUDE FILE="../sff230/common_html.asp"-->
<!--#INCLUDE FILE="../sff230/common_js.asp"-->
<!--#INCLUDE FILE="../sff230/common_vbs.asp"-->
<!--#INCLUDE FILE="../sff230/jyoken_html.asp"-->
<!--#INCLUDE FILE="../sff230/jyoken_js.asp"-->
<!--#INCLUDE FILE="../sff230/jyoken_vbs.asp"-->
<!--#INCLUDE FILE="../sff230/meisai_html.asp"-->
<!--#INCLUDE FILE="../sff230/meisai_js.asp"-->
<!--#INCLUDE FILE="../sff230/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../sff230/layer_html.asp"-->
<!--#INCLUDE FILE="../sff230/layer_js.asp"-->
<!--#INCLUDE FILE="../sff220/estimate_js.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
SESSION("PROCID") = P_CON_PGID
%>
<!--#INCLUDE FILE="../sff230/default_vbs.asp"-->
