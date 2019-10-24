<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="kensaku_html.asp"-->
<!--#INCLUDE FILE="kensaku_javascript.asp"-->
<!--#INCLUDE FILE="kensaku_sql.asp"-->
<%
'************************************************************************
'*	ファイル名		: kensaku_main.asp
'*	版数			: 001
'*	機能概要		: 検索画面関連の制御処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
'モジュール変数
Dim apstrShiiresakiListTbl()	'仕入先リスト
Dim apintShiiresakiListCnt		'仕入先件数
Dim apstrKigyoListTbl()			'企業リスト
Dim apintKigyoListCnt			'企業件数
Dim apstrDaibunruiListTbl()		'大分類リスト
Dim apintDaibunruiListCnt		'大分類件数
Dim apstrUpdateDate				'最終更新日
%>

<%
Sub asControl_Kensaku()
'************************************************************************
'*	関数名			: Sub asControl_Kensaku
'*	版数			: 001
'*	機能概要		: コントロール処理（検索画面用）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	
	'セッションチェック
	If Not(cfSessionChk) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If
	
	If afIsKigyoLogin() Then
		'仕入先リスト作成
		If Not(afGetShiiresakiList(apstrShiiresakiListTbl, apintShiiresakiListCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	Else
		'企業リスト作成
		If Not(afGetKigyoList(apstrKigyoListTbl, apintKigyoListCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	End If
	
	'大分類リスト作成
	If Not(afGetDaibunruiList(apstrDaibunruiListTbl, apintDaibunruiListCnt)) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'最終更新日付取得
	If Not(afGetLastUpdateDate(apstrUpdateDate)) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'セッションID取得
	agstrSessionID = session.SessionID
	
	'DB切断
	Call cfCloseDatabase
	
End Sub
%>
