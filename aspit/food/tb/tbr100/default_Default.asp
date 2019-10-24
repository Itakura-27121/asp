<!-- default_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		                                <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	                            <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->				<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<!--#INCLUDE FILE="../../common/javascript.asp"-->		                                <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../common/vbs_pageInfomation.asp"-->
<!--#INCLUDE FILE="../tbr100/default_Common.asp"-->
<!--#INCLUDE FILE="../tbr100/default_Control.asp"-->
<!--#INCLUDE FILE="../tbr100/report_default.asp"-->

<%
'************************************************************************
'*	ファイル名		: default_Default.asp
'*	機能概要		: 勤怠集計表(部署)：処理起点aspから呼ばれる共通asp
'*	備考			: 定番処理（セッション関連）と、画面の振り分けを担当
'*					: （勤怠一覧表(部署)では画面の振り分けなし）
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*  　　　　　      : Rev 14.11.21 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
'■定数宣言(あれば)

'■変数宣言(ボタン表示制御用)
Dim apblnShowActionBtn			'検索実行ボタン・プレビューボタン表示可否
Dim apblnShowBackToPreUrlBtn	'戻るボタン表示可否
	apblnShowActionBtn = False
	apblnShowBackToPreUrlBtn = False

'■変数宣言(タイトル)
Dim apstrTitle				'タイトル文字列
	apstrTitle = "勤怠集計表(部署)"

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

'●画面の振り分け（勤怠一覧表(部署)では画面の振り分けなし）

'Select Case XXXXXX
'Case Xxxxxx
'	Call asXxxxxxMain()
'Case Else
	Call asReportMain()
'End Select
%>
