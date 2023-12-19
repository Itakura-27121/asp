<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.12.19 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレームを表示
'*  備考        :
'*  更新履歴    : 2004/01/15 Ver 001 版数を001とする  by toho大森
'*              : 2004/02/13 Rev 4.2.13   操作監視履歴作成処理追加  by toho大森
'*              : 2005/02/05 Rev 5.2.5    レスポンス改善(第一弾) by 山村
'*              : 2005/09/28 Rev 5.9.28   レスポンス改善(第２弾) by 山村
'*              : 2006/10/02 Rev 6.10.2   伝票制御機能追加 by T.Yoshimura
'*              : 2010/10/18 Rev 10.10.18 買掛締の確認テーブルを『S_買掛締F』から『VJ_買掛締』に変更 by 鈴木
'*              : 2011/04/28 Rev 11.4.20  CK在庫対応(ﾏｽﾀ単価反映機能追加) BY 江﨑
'*              : 2011/08/02 Rev 11.8.2   エラー時のメッセージ変更 BY 鈴木
'*              : Rev11.10.23 VM_企業店舗食材の廃止 BY 鈴木
'*              : Rev18.4.27  レスポンス対応 BY 鈴木
'*              : Rev18.9.14  No.18_037 レスポンス改善(s-867) By 松尾
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.6.5   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'*              : Rev 23.9.28 V2A9-947 「出荷単価一括変更」画面にて検索後データベースエラーになる(help-10171) By 末永
'*              : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 松本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>出荷単価一括変更</title>
</head>

<%

	SESSION("PROCID") = "GJF130"
	
	'メイン
	Call asMain


Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
    Call asCheckUserLimitedTenpo
	
	Dim xTitleAsp
	xTitleAsp="title.asp?hidPhase=" & Request("hidPhase")
%>
<frameset rows="190px,*" frameborder="yes" border="1" framespacing="1" cols="*">
	<frameset cols="*,400px,120px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="<% =xTitleAsp %>" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>
	
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
</body>
</noframes>
</html>
<%
End Sub

Sub asCheckUserLimitedTenpo()
'************************************************************************
'*  関数名      : Sub asCheckUserLimitedTenpo()
'*  機能概要    : M_仕入先ユーザ参照不可店舗の存在チェックを行い、存在する場合は利用不可の画面を表示する
'*  引数        : なし
'*  戻り値      : なし
'*  備考        : 
'*  更新履歴    : Rev 23.12.19 新規作成 by 松本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT TOP 1 *"
    xSql = xSql & " FROM M_仕入先ユーザ参照不可店舗"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)
    xSql = xSql & " AND ユーザID = ?"
    Call xParameterList.AddVarchar(CStr(Session("LogonID")), 8)
    'データベースに接続
	If cfConnectDatabase = False Then
		'エラー画面の表示
		Response.Redirect ("../../common/errorselect.asp?errorCd=0")
		Exit Sub
	End If
    'SQL実行
    Select Case cfIsExistData(xSql, xParameterList, "asCheckUserLimitedTenpo(default.asp)").Code
    Case SQL_SUCCESS
        'データあり
        '利用不可の画面を表示
        Response.Redirect ("../../common/errorselect.asp?errorCd=3")
    Case SQL_DATA_NONE
        'データなし
        '利用可能
    Case Else
        'DBエラー
        'エラー画面の表示
		Response.Redirect ("../../common/errorselect.asp?errorCd=0")
    End Select
    Call cfCloseDatabase
    Set xParameterList = Nothing
End Sub
%>
