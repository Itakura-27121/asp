<!-- default_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->		                                <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	                            <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		                                <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->				<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect.asp"-->				<%' 部署セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect_js.asp"-->			<%' 部署セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/kanrikubun2/KanriKubun2Select_js.asp"-->	<%' 管理区分(企業識別なし版)セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<!--#INCLUDE FILE="../common/vbs_pageInfomation.asp"-->
<!--#INCLUDE FILE="../tbr020/default_Common.asp"-->
<!--#INCLUDE FILE="../tbr020/default_Control.asp"-->
<!--#INCLUDE FILE="../tbr020/report_default.asp"-->
<%

'************************************************************************
'*	ファイル名		: default_Default.asp
'*	機能概要		: 勤怠一覧表：処理起点aspから呼ばれる共通asp
'*	備考			: 定番処理（セッション関連）と、画面の振り分けを担当
'*					: （勤怠一覧表では画面の振り分けなし）
'*  更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*  　　　　　      : Rev 14.11.17 HTTP500エラー対応(include見直し) by 江崎
'*                  : Rev 15.9.10 №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
'■定数宣言(あれば)

'■変数宣言(ボタン表示制御用)
Dim apblnShowActionBtn			'検索実行ボタン・プレビューボタン表示可否
Dim apblnShowBackToPreUrlBtn	'戻るボタン表示可否
	apblnShowActionBtn = False
	apblnShowBackToPreUrlBtn = False

'■変数宣言(タイトル)
Dim apstrTitle				'タイトル文字列
	apstrTitle = "勤怠一覧表"

'●定番処理
'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionCheck_t() Then
	Response.End()
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
If Not(apblnDegugMode) Then
	Call csCheckUseFunction(SESSION("PROCID"))
End If

'●画面の振り分け（勤怠一覧表では画面の振り分けなし）

'Select Case XXXXXX
'Case Xxxxxx
'	Call asXxxxxxMain()
'Case Else
	Call asReportMain()
'End Select
%>
