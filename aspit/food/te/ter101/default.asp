<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.10.5 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : シフト予定実績表：初期画面を表示(ＦＣジー)
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 14.11.17 INCLUDE見直し by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正
'*              :              従業員検索レイヤ自体を差し替え・ついでにINCLUDE順整理 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../ter100/include_default.asp"-->
<%
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
	
	'SESSIONIDを設定
	SESSION("PROCID") = "TER101"
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil

	'初期処理呼出
	Call asMainInit()
	
	'HTML作成
	Call asCreateHTML()

    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
%>
