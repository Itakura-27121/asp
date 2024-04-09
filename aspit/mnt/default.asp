<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  機能概要        : 会員情報メンテナンス
'*  備考            :
'*  更新履歴        : 2009/04/16 Ver 9.4.16  新規作成  by 土井
'*					: 2009/09/01 Rev 9.9.1   アドレス帳追加　by Seike
'*					: 2010/02/16 Rev 10.2.16 スーパーバイザーの場合、全企業を選択可能とする by 鈴木
'*					: 2010/09/02 Rev 10.9.2 URLチェック追加 by M.Iiduka
'*　　　　　　　　　: 2010/11/08 Rev 10.11.8 お客様情報メンテナンス機能追加 by 神田
'*　　　　　　　　  : 2011/01/21 Rev 11.1.21 削除時に　PDAメニュー管理が対象になっていなかったので追加　By東嶋
'*　　　　　　　　　: 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*　　　　　　　　　: 2011/03/03 Rev 11.3.3 お客様メンテナンス改善対応 by M.Iiduka
'*　　　　　　　    : 2011/04/27 Rev 11.4.27 型エラー対応 by M.Iiduka
'*　　　　　　　　　: 2011/05/13 Rev 11.5.13 会員情報申請テーブル登録対応 by 池松
'*　　　　　　　　　: Rev 11.8.9 Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*　　　　　　　　　: 2012/02/27 Rev 12.2.27 お客様情報メンテナンス　「口座名義」に半角カナの注意書き追加 by 田中
'*　　　　　　　　　: Rev 13.9.30  M_利用停止ユーザを加味した重複ﾁｪｯｸ処理追加　by 土井
'*　　　　　　　　　: Rev 14.7.29  「CXDネクストSSO使用」項目追加　by 森川
'*                  : Rev 14.10.22 セッションチェックが行われない不具合の対応 by 末永
'*                  : Rev 16.4.4  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                  : Rev 16.9.30  管理者以外でユーザ一覧にアクセスできるようになっているバグを対応 by 山村
'*                  : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*                  : Rev 23.2.15  V2A9-458 請求システムID発行・紐付け機能の開発（s-1203） by 吉村
'*                  : Rev 23.12.19 V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258） by 横尾
'*                  : Rev 24.2.2   V2A9-1024 【請求システム】発行側の利用登録ができない（help-10893） by 鈴木
'*                  : Rev 24.4.5   V2A9-1046 【請求書システム】P_ﾕｰｻﾞ_ﾛｰﾙ設定の呼び出しについて（help-11329） by 鈴木
'************************************************************************
%>
<!-- Revision 24.4.5 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>会員情報（ＡＳＰＩＴ管理者用）</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
Dim agSuperUserKbn		'ｽｰﾊﾟｰ管理者区分(0:通常 1:ｽｰﾊﾟｰ)
Dim agURL

	SESSION("PROCID") = "MNT"
	'メイン
	Call asMain

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
		
	'セッションの値設定
	Call cfSessionSet


	'使用可能ユーザであるかどうかチェック
	'Call csCheckUseFunction(SESSION("PROCID"))
	if Session("ComType")<>"1" then
		Response.Redirect ("../food/common/errorselect.asp?errorCd=3")
	end if


	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(ichirankensaku.asp):データベース接続エラー " &  err.Description, "Error","MNT")
		call asErrorHTML(99)
		exit sub
	end if

	'使用ﾃﾞﾊﾞｲｽ判断 add Rev 11.1.26
	Call csSessionSetLogonDevice()

	'スーパー管理者判定
	if not afSuperUserChk then exit sub
	
	'URLの引数指定
	agURL = "hidSuperUser=" & agSuperUserKbn & "&hidEigyoTanto=" & Request("hidEigyoTanto")
	agURL = agURL & "&hidKeyword=" & Request("hidKeyword") & "&hidSKigyo=" & Request("hidSKigyo")
	agURL = agURL & "&hidSTenpo=" & Request("hidSTenpo") & "&hidHyojiTaisyo=" & Request("hidHyojiTaisyo")
	agURL = agURL & "&hidSSentaku=" & Request("hidSSentaku")
	agURL = agURL & "&hidSQL1=" & Request("hidSQL1") & "&hidSQL2=" & Request("hidSQL2")
	'Rev9.9.1
	agURL = agURL & "&hidHyozikensu=" & Request("hidHyozikensu")
	agURL = agURL & "&hidKensakuHoho=" & Request("hidKensakuHoho")
	agURL = agURL & "&hidSGkigyo=" & Request("hidSGkigyo")
	agURL = agURL & "&hidSTorihiki=" & Request("hidSTorihiki")
	agURL = agURL & "&hidSMeka=" & Request("hidSMeka")
	agURL = agURL & "&hidSEigyo=" & Request("hidSEigyo")
	agURL = agURL & "&hidSUser=" & Request("hidSUser")
	agURL = agURL & "&hidSSeikyu=" & Request("hidSSeikyu")
	'by Seike
	
%>

<% if agSuperUserKbn = "1" then %>
<frameset rows="320px,*" frameborder="0" border="0" framespacing="1"> 
<% else %>
<frameset rows="280px,*" frameborder="0" border="0" framespacing="1"> 
<% end if %>
	<frame name="fraIchiran" src="ichirankensaku.asp?<%=agURL%>" scrolling="no" noresize>
	<frame name="fraMeisai" src="null.asp" scrolling="no">
	<!--<frame name="fraMeisai" src="ichiranmeisai.asp?<%=agURL%>" scrolling="yes">-->
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>

<%
end sub
%>

<%
Function afSuperUserChk()
'************************************************************************
'*  関数名　　: Function afSuperUserChk() 
'*  版数　　　: 001
'*  機能概要　: スーパー管理者判定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql
Dim xTemp
	
	afSuperUserChk = false

	xSql = "SELECT SPﾕｰｻﾞ区分 FROM M_ユーザ "
	xSql = xSql & "WHERE ﾕｰｻﾞID='" & SESSION("LogonID") & "' AND 企業CD=" & SESSION("ComCD")
	select case cfGetSearchData(xSql,agSuperUserKbn,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afSuperUserChk(ichirankensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","MNT")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

	afSuperUserChk = true
	
End Function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 版数を001とする by 土井
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>
