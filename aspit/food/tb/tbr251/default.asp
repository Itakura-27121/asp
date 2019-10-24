<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 15.10.5 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 警告者一覧：初期画面を表示(ＦＣジー)
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正
'*              :              従業員検索レイヤ自体を差し替え・ついでにINCLUDE順整理 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr250/include_default.asp"-->
<%
	'SESSIONIDを設定
	SESSION("PROCID") = "TBR251"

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
	
	'ダウンロード呼出
	If Request("hidPhase") = "CSV" Then
	    Call asMainDownload()
	End If
	
	'HTML作成
	Call asCreateHTML()
%>

