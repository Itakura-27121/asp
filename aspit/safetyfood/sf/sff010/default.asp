<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.06.17 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*              : Rev 24.3.18  V2A9-1038 (保守対応)仕入割戻条件が表示されない商品について） by 鈴木
'*              : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************

'==========================================================================
'
'■imagesフォルダ
'　sff010でのみ利用する画像ファイルをこのフォルダ以下に配置する。
'
'□command_*.asp
'　コマンド表示画面に関する処理を記載する。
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
'★引数
'  ■画面からわたってくる引数
'　hidStartMode   　：画面表示区分=2（閉じるボタン表示）
'　hidSessionID	  　：SESSIONID
'　hidWorkDateTime　：作成日時（yyyy/mm/dd hh:nn:ss）
'　hidBaseDate    　：基準日  （yyyy/mm/dd）
'　hidJICode   　　 ：JIコード（単一商品選択時のみ）
'　hidKaikeiUnit　　：会計単位（単一商品選択時のみ）
'  ■submit処理で追加する引数
'　hidDataCategory　：データカテゴリ（商品情報orITF情報or…）
'　hidKomokuCategory：項目カテゴリ　（基本属性or営業属性or…）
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
<!--#INCLUDE FILE="../sff050/layer_html.asp"-->
<!--#INCLUDE FILE="../sff050/jyoken/include.asp"-->
<!--#INCLUDE FILE="../sff010/common_js.asp"-->
<!--#INCLUDE FILE="../sff010/common_html.asp"-->
<!--#INCLUDE FILE="../sff010/common_vbs.asp"-->
<!--#INCLUDE FILE="../sff010/command_vbs.asp"-->
<!--#INCLUDE FILE="../sff010/layer_html.asp"-->
<!--#INCLUDE FILE="../sff010/layer_js.asp"-->
<!--#INCLUDE FILE="../sff010/meisai_html.asp"-->
<!--#INCLUDE FILE="../sff010/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
SESSION("PROCID") = P_CON_PGID
%>
<!--#INCLUDE FILE="../sff010/default_vbs.asp"-->
