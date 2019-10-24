<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku_Top.asp
'*  機能概要　　　: 問合せ検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/11 Rev 9.9.11 新規作成  by 清家
'*  更新履歴　    : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'*  更新履歴      : Rev 12.4.20 iOS5で表示されないバグを修正 by 田坂
'************************************************************************
%>
<!-- Revision 12.4.20 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>FAQ</title>
</head>

<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	
	Dim apCnt	'業務数
	Dim Userflg	'ユーザ区分(0:ユーザ　1:管理者)
	
	'メイン
	Call asMain
	
    'データベース接続解除
	call cfCloseDatabase

Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(Kensaku_Top.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		call asErrorHTML(99)
		exit sub
	end if
	
	
	Dim xSQL				'SQL分
	Dim strCnt				'抽出用
	Dim strResult()			'SQL実行結果
    '権限チェック
	xSQL =			" select	ユーザID	from M_ユーザ"
	xSQL = xSQL &	" Where		企業CD = "	 & (Session("ComCD"))
	xSQL = xSQL &	" and		ユーザID = '" & Session("LogonID") & "'"
	xSQL = xSQL &	" and		利用者区分 = "	& 1
	Select Case cfMkArraySearchData(xSQL, strCnt, strResult, False)
		'☆エラー
		Case SQL_NG			
			Call csOutputLogTxt(Err.Number, "asMain(Kensaku_Top.asp):SQLエラー" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			Call cfCloseDatabase
		    Exit Sub
		'☆取得成功(管理者)
		Case SQL_SUCCESS
			Userflg = 1
		'☆取得データなし(ユーザ)
		Case SQL_DATA_NONE
			Userflg = 0
	End Select
%>
<body onload="frmKensaku.submit();">
<FORM name="frmKensaku" action="kensaku.asp" method="post" target="fraIchiran">
	<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
	<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
	<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
	<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
	<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
	<input type="hidden" name="hidUserflg" value="<%=Request("hidUserflg")%>">
	<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
	<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
	<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
	<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
	<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
	<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
	<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
	<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
</FORM>
<%call afGetData()%>
<script type="text/javascript">
    height_top = <%= 250+(31*(int((apCnt-1)/5)+1))%>
    height_bottom = document.body.clientHeight - height_top - 30;
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraIchiran" width="100%" height="' + height_top + '"></iframe><br />');
    document.write('<iframe src="../FAQ/null.asp" frameborder="0" scrolling="no" name="fraMeisai" width="100%" height="' + height_bottom + '"></iframe><br />');
</script>
</body>
<%
End Sub

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 版数を001とする by Seike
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

Function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  機能概要　: 使用業務一覧取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xSql
Dim apGyomTbl()

	xSql = " SELECT distinct KN_業務一覧.業務CD,KN_業務一覧.業務名称 FROM KN_業務一覧"
	if Userflg = 0 then
	'修正後
		xSql = xSql & " left JOIN KN_業務ﾒﾆｭｰﾘﾝｸ ON KN_業務一覧.業務CD=KN_業務ﾒﾆｭｰﾘﾝｸ.業務CD"
		xSql = xSql & " inner JOIN (SELECT * FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "			    AND 企業CD=" & Session("ComCd") & ") WK_ﾕｰｻﾞ管理"
		xSql = xSql & " ON KN_業務ﾒﾆｭｰﾘﾝｸ.ﾒﾆｭｰ番号=WK_ﾕｰｻﾞ管理.ﾒﾆｭｰ番号"
	end if
	xSql = xSql & " ORDER BY KN_業務一覧.業務CD"
	select case cfMkArraySearchData(xSql,apCnt,apGyomTbl,false)
	case SQL_SUCCESS
	case else
	'エラー
	end select
	
	afGetData = true
End Function
%>