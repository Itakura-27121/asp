<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 17.1.6 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'*              : Rev 16.1.15　発注書備考2の文言変更対応 by 森川
'*              : Rev 16.6.20  不正データ防止対応 by 田坂
'*              : Rev 17.1.6   No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<%'■共通部品 %>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->                      <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->              <% 'VBScript標準関数ファイル（任意追加機能） %>


<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<%'■発注先検索 %>
<!--#INCLUDE FILE="../common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiText_js.asp"-->			<%' テキスト検索用JavaScript %>
<!--#INCLUDE FILE="../common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch.asp"-->			<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>
<%'■企業検索 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>
<%'■店舗検索 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>
<%'■食材検索 %>
<!--#INCLUDE FILE="../tnf070/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../tnf070/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch_js.asp"-->	<%' 検索レイヤー用JavaScript %>
<%'--業者大分類セレクト %>
<!--#INCLUDE FILE="../common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>
<%'--業者中分類セレクト %>
<!--#INCLUDE FILE="../common/gyosha_chu_bunrui/GyoshaChuBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_chu_bunrui/GyoshaChuBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>
<%'--業者小分類セレクト %>
<!--#INCLUDE FILE="../common/gyosha_sho_bunrui/GyoshaShoBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_sho_bunrui/GyoshaShoBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>

<%'■TNF070 %>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf070/const.asp"-->
<!--#INCLUDE FILE="../tnf070/default_html.asp"-->
<!--#INCLUDE FILE="../tnf070/default_js.asp"-->
<!--#INCLUDE FILE="../tnf070/default_vbs.asp"-->

<!--#INCLUDE FILE="../tnf070/denpyo_html.asp"-->
<!--#INCLUDE FILE="../tnf070/denpyo_js.asp"-->
<!--#INCLUDE FILE="../tnf070/denpyo_vbs.asp"-->

<!--#INCLUDE FILE="../tnf070/update_ajax_js.asp"-->

<%
SESSION("PROCID") = "TNF070"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If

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
'　|●denpyo_***.asp
'　|　伝票ヘッダ部、明細部の処理
'　|
'　|●update_***.asp
'　|　伝票登録処理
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
