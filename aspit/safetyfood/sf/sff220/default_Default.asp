<!-- default_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff220/default_Common.asp"-->
<!--#INCLUDE FILE="../sff220/default_Control.asp"-->
<!--#INCLUDE FILE="../sff220/default_View.asp"-->
<!--#INCLUDE FILE="../sff220/estimate_js.asp"-->
<!--#INCLUDE FILE="../sff220/tokuisaki/TokuisakiSearch.asp"-->
<!--#INCLUDE FILE="../sff220/tokuisaki/TokuisakiSearch_js.asp"-->
<!--#INCLUDE FILE="../sff220/ryohanten/RyohantenSearch.asp"-->
<!--#INCLUDE FILE="../sff220/ryohanten/RyohantenSearch_js.asp"-->
<!--#INCLUDE FILE="../sff220/maker/MakerSearch.asp"-->
<!--#INCLUDE FILE="../sff220/maker/MakerSearch_js.asp"-->
<!--#INCLUDE FILE="../sff220/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../sff220/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*	ファイル名		: default_Default.asp
'*	機能概要		: 見積入力：処理起点aspから呼ばれる共通asp/メイン制御処理
'*	備考			: 定番処理（セッション関連）と、主処理を担当
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■変数宣言(タイトル)
Dim apstrTitle				'タイトル文字列
	apstrTitle = "見積入力"
	
'■変数宣言(見積入力)
Dim apintTransitFlag		'遷移元フラグ(0:システムポータル、2:業務用商品検索画面から見積作成、3:見積検索から見積選択)
Dim apstrEstimateNo			'処理対象見積書番号
Dim apstrWkCreateDate		'ワーク作成日時
Dim apstrLastSessionId		'前回編集セッションID
Dim apstrLastCreateDate		'前回編集作成日時
Dim apblnIsError			'エラーモード（致命的エラーの場合にTrue）

'●定番処理
'セッションの値設定
Call cfSessionSet_sf

'セッションチェック
If Not cfSessionCheck_sf() Then
	Response.End()
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
If Not(apblnDebugMode) Then
	Call csCheckUseFunction(SESSION("PROCID"))
End If

'●主処理のCall

'Select Case XXXXXX
'Case Xxxxxx
'	Call asXxxxxxMain()
'Case Else
	Call asEstimateMain()
'End Select

Sub asEstimateMain()
'************************************************************************
'*	関数名			: Sub asEstimateMain
'*	機能概要		: 見積入力メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	'変数初期化
	apintTransitFlag	 = cfTryCInt(Trim(CStr(Request("hidTransitFlag"))), 0)
	apstrEstimateNo		 = cfNullToDefault(Trim(CStr(Request("hidEstimateNo"))), "")
	apstrWkCreateDate	 = cfNullToDefault(Trim(CStr(Request("hidWkCreateDate"))), "")
	apstrLastSessionId = ""
	apstrLastCreateDate = ""
	
	If apstrSSOLogonID = "" Or Len(apstrSSOLogonID) > 7 Then
		'シングルサインオンしなおして下さい。
		apblnIsError = True
		apstrMessage = MSG_ERR045
		Call asCreateErrorHtml()
		Exit Sub
	End If
	
	'DB接続
	If cfConnectDatabaseSecond = False Then
		apblnIsError = True
		apstrMessage = MSG_ERR001
		Call asCreateErrorHtml()
		Exit Sub
	End If
	
	'処理毎分岐
	Select Case apintTransitFlag
	Case 2	'業務用商品検索画面から見積作成
	Case 3	'見積検索から見積選択
	Case Else	'システムポータル
		apintTransitFlag = 0
		'前回編集データ有無チェック
		If Not(afCheckLastEdited(apstrLastSessionId, apstrLastCreateDate)) Then
			apblnIsError = True
			Call cfCloseDatabase
			Call asCreateErrorHtml()
			Exit Sub
		End If
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTMLを作成
	Call asCreateHtml()
	
End Sub

%>
