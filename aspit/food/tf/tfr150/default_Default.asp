<!-- default_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Common.asp"-->
<!--#INCLUDE FILE="../tfr150/default_Control.asp"-->
<!--#INCLUDE FILE="../tfr150/report_default.asp"-->

<%
'************************************************************************
'*	ファイル名		: default_Default.asp
'*	機能概要		: 小口現金支出一覧表：処理起点aspから呼ばれる共通asp
'*	備考			: 定番処理（セッション関連）と、画面の振り分けを担当
'*					: （小口現金支出一覧表では画面の振り分けなし）
'*  更新履歴		: Rev 12.12.7  No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
'■定数宣言(あれば)

'■変数宣言(ボタン表示制御用)
Dim apblnShowActionBtn			'検索実行ボタン・プレビューボタン表示可否
	apblnShowActionBtn = False

'■変数宣言(タイトル)
Dim apstrTitle				'タイトル文字列
	apstrTitle = "小口現金支出一覧表"

'●定番処理
'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionCheck_t() Then
	Response.End()
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
If Not(apblnDebugMode) Then
	Call csCheckUseFunction(SESSION("PROCID"))
End If

'●画面の振り分け（小口現金支出一覧表では画面の振り分けなし）

'Select Case XXXXXX
'Case Xxxxxx
'	Call asXxxxxxMain()
'Case Else
	Call asReportMain()
'End Select
%>
