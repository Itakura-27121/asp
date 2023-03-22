<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.2.28 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : シフト予定実績表：初期アクセスファイル(通常ログイン)
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.5.29  日別時間売上データの取得仕様バグ対応 by 土井
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 13.12.4  出勤時間＆休憩開始時間一致時バグの対応 by 吉村
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 14.11.17 INCLUDE見直し by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.7   【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正
'*              :              従業員検索レイヤ自体を差し替え・ついでにINCLUDE順整理 by 吉村
'*              : Rev 15.10.23 開始時間バグ修正(FC店舗判断間違い) by tamura
'*              : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 16.6.2 60進表示の不具合対応 by 福岡
'*              : Rev 17.8.7 【保守対応】乖離時間の表示誤り対応 by 末永
'*              : Rev 17.10.2 No.17_058  シフト予定実績表不具合対応 by 西野
'*              : Rev 18.8.7  No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'*              : Rev 21.8.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>
<!--#INCLUDE FILE="../ter100/include_default.asp"-->
<%
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
	
	'SESSIONIDを設定
	SESSION("PROCID") = "TER100"
	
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
