<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.7.7 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : シフト表：初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.6.20  新規作成 by 佐藤
'*              : Rev 14.11.25 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 15.3.27  同日、同社員で店舗や部門を往復するようにシフト入力するとエラーとなるバグ修正 by 鈴木
'*              : Rev 15.8.20  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正
'*              :              従業員検索レイヤ自体を差し替え・ついでにINCLUDE順整理 by 吉村
'*              : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.8.20  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'************************************************************************
%>
<!--#INCLUDE FILE="../ter070/include_default.asp"-->
<%
	'SESSIONIDを設定
	SESSION("PROCID") = "TER070"

	'セッションの値設定
	Call cfSessionSet
		
	Call asMakeMain
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
		'初期処理呼出
	Call asMainInit()
	
	'HTML作成
	Call asCreateHTML()
%>
