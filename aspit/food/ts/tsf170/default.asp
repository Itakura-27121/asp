<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.6.20 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「仕入実績ダウンロード」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.4.15  本部単価,納品先,自社管理項目ﾌﾗｸﾞ追加 by 末永
'*              : Rev 15.8.7   出力項目選択レイヤ追加 by 末永
'*              : Rev 15.12.10 ﾊﾟﾀｰﾝ設定・出力項目レイアウト修正 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
'*              : Rev 17.1.12  部門選択時、文字化けにより内部エラーが発生する不具合修正 by 末永
'*              : Rev 17.2.16  IIS規定のバッファ以上の容量をDLできるよう修正、その他細かな部分を修正 by 末永
'*              : Rev 17.8.22  No.17_039 変換区分によって集計チェックボックスの状態が変化するように修正 by 松尾
'*              : Rev 17.8.22  No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 吉村
'*              : Rev 18.9.12  No.17_064 仕入実績ダウンロードのファイル自動圧縮処理追加(s-779) by 松尾み
'*              : Rev 19.2.21  変換表設定レイヤのレイアウトが崩れている部分を修正(help-3384) by 末永
'*              : Rev 19.7.24  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 松尾み
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'*              : Rev 20.10.22 【保守対応】No.198 FCジー企業本部の仕入実績ダウンロード by 松尾
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
' ⇒INCLUDEは最小限になるように減らしてください。
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_deferred/include_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_daichu_bunrui/ShokuzaiDaiChuBunruiSelect.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf170/const.asp"-->
<!--#INCLUDE FILE="../tsf170/default_html.asp"-->
<!--#INCLUDE FILE="../tsf170/default_js.asp"-->
<!--#INCLUDE FILE="../tsf170/default_vbs.asp"-->

<!--#INCLUDE FILE="../tsf170/common_js.asp"-->

<!--#INCLUDE FILE="../tsf170/meisai_html.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_js.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tsf170/pattern_html.asp"-->
<!--#INCLUDE FILE="../tsf170/pattern_js.asp"-->
<!--#INCLUDE FILE="../tsf170/pattern_vbs.asp"-->

<!--#INCLUDE FILE="../tsf170/convert_html.asp"-->
<!--#INCLUDE FILE="../tsf170/convert_js.asp"-->
<!--#INCLUDE FILE="../tsf170/convert_vbs.asp"-->

<!--#INCLUDE FILE="../tsf170/download_html.asp"-->
<!--#INCLUDE FILE="../tsf170/download_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/download_js.asp" -->
<%
SESSION("PROCID") = "TSF170"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL

Call asInitialize_Default()

%>
