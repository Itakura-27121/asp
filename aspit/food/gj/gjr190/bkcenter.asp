<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: bkcenter.asp
'*	機能概要	: 初期画面を表示
'*	備考		:
'*	更新履歴	: Rev 12.8.10 [バックアップセンター] 新規作成 by 吉村
'************************************************************************
%>
<html>
<!-- Rev 12.8.10 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>未受信リスト</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%
	SESSION("PROCID") = "GJR190"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'バックアップセンター締準備作成
	Call asPrepareBackupCenter()

%>
	<frameset rows="240px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,600px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?bkcenter=1" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>

	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	
<%
End sub

Sub asPrepareBackupCenter()
'************************************************************************
'*	関数名		: Sub asPrepareBackupCenter() 
'*	機能概要	: バックアップセンター締準備作成
'*	引数		: 無し
'*	備考		: 
'*	更新履歴	: Rev 12.8.10 バックアップセンター対応 by 吉村
'************************************************************************
	'データベース接続
	If not cfConnectDatabase Then
		Call csOutputLogTxt(err.number, "asPrepareBackupCenter(bkcenter.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	
	'■■■PH_バックアップセンター締準備作成
	'ｵﾌﾞｼﾞｪｸﾄ生成
	Dim apobjCommand
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	'ストアド実行
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PH_バックアップセンター締準備作成"
		
		'実行
		.Execute
	End With
	
	If Err.number<>0 Then
		Call csOutputLogTxt(Err.Number,"asPrepareBackupCenter(bkcenter.asp):" & Err.Description & "【PH_バックアップセンター締準備作成】", "Error", SESSION("PROCID"))
	End If
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'データベース接続解除
	Call cfCloseDatabase

End Sub
%>
