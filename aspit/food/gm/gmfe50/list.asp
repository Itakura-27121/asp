<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 摘要設定マスタの検索画面を作成
'*  備考        :
'*  更新履歴    : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'*              : Rev 21.10.22 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<style type="text/css">
.display-none {
    display: none;
}
</style>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afOnload(){
	afDataSet();
	afMongonDisp(0);
	if (wkKigyoMTbl[2][0] != ""){
		//企業CD・企業略称・摘要区分をhiddenに設定
		document.frmSearch.hidKigyoCD.value=wkKigyoMTbl[0][0];
		document.frmSearch.hidKigyoNM.value=wkKigyoMTbl[1][0];
		document.frmSearch.hidTekiyoKubun.value=wkKigyoMTbl[2][0];
	}
}

function afMongonDisp(xIndex){

	//摘要"CDのみ"の場合、検索条件「摘要文言」は非表示
    if (wkKigyoMTbl[2][xIndex] == 1) {<%'本来はclassNameよりclassListのadd/removeだが、IE非対応なのでこっちを使う'%>
        document.getElementById("clmMongon").className = "display-none";
    } else {
        document.getElementById("clmMongon").className = "";
    }
	
		//企業CD・企業略称・摘要区分をhiddenに設定
		document.frmSearch.hidKigyoCD.value=wkKigyoMTbl[0][xIndex];
		document.frmSearch.hidKigyoNM.value=wkKigyoMTbl[1][xIndex];
		document.frmSearch.hidTekiyoKubun.value=wkKigyoMTbl[2][xIndex];
}

-->
</script>
</head>

<%
	Dim agblnResultFlg			'検索結果フラグ
	Dim aglngSiiresakiCd		'引継仕入先コード
	Dim agstrUserId				'引継ﾕｰｻﾞID
	Dim strKoumoku              '項目名
	
	Dim agstrKigyoMTbl()		'企業情報検索結果格納配列
	Dim aglngKigyoCnt			'企業情報検索結果件数
	Dim agintKigyoResult		'企業情報検索結果
	
	Dim xIdx                    'カウンタ

	'メイン
	call Main
	
Sub Main()
	Dim apintIdx	' カウンタ変数

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngSiiresakiCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

	' 検索条件の企業を取得
	If afGetKigyo = false Then
		Exit Sub
	End If
		
	'項目名を設定
	If  Session("wk_ComType") = 2 Then
	'仕入先にて
		strKoumoku="企業名"
	Else
	'企業にて
		strKoumoku="仕入先名"
	End If
	
	select case aglngKigyoCnt
	case 0
		'エラー表示
		Call asErrorHTML
	case else
		'リスト表示
		Call asListHTML
	end select
	
End sub
%>

<%
Sub asListHTML()
'************************************************************************
'*  関数名　　: Sub asListHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
%>
	<center>
	<body onload="afOnload();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	<input type="hidden" name="hidPhase" value="1">
	
	<p>
	<table>
	<tr>
	<td>
	<table WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<!-- 企業セレクトボックス作成 -->
		<tr height="20px">
			<td nowrap width="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white"><%=strKoumoku%></font>
			</td>
			<td nowrap width="275px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selKigyo" id="selKigyo" style="width:275px" onchange="afMongonDisp(this.selectedIndex);">
					<% call csMakeList(agstrKigyoMTbl,0,1,0,false,aglngKigyoCnt) %>
				</select>
				<input type="hidden" name="hidKigyoCD" value="">
				<input type="hidden" name="hidKigyoNM" value="">
				<input type="hidden" name="hidTekiyoKubun" value="">
			</td>
			<td nowrap width="80" bgcolor=<% = MASTER_TABLE_FIELD %>>
				<input type="button" value="入力リセット" style="height: 20px; width: 80px"
				id="reset1" name="btnReset" onclick="reset();afOnload();">
			</td>
		</tr>
		<tr height="20px">
			<td nowrap width="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">摘要コード</font>
			</td>
			<td nowrap width="355px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<INPUT type="text" name="txtCodeFrom" maxlength="4" style="height: 20px; width: 63px; text-align:right">
				～
				<INPUT type="text" name="txtCodeTo" maxlength="4" style="height: 20px; width: 63px; text-align:right">
			</td>
		</tr>
		<tr height="20px">
			<td nowrap width="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">摘要名称</font>
			</td>
			<td nowrap width="355px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				＊<INPUT type="text" name="txtName" maxlength="30" style="height: 20px; width: 200px">＊
			</td>
		</tr>
		<tr id="clmMongon" height="20px">
			<td nowrap width="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">摘要文言</font>
			</td>
			<td nowrap width="355px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				＊<INPUT type="text" name="txtMongon" maxlength="60" style="height: 20px; width: 300px">＊
			</td>
		</tr>	
	</table>
	</td>
	</tr>
	</table>
	</form>
	</center>
	</body>
	<script Language="JavaScript">
	<!--
	function afDataSet(){
		wkKigyoMTbl = new Array;
		for (i=0;i < 3;i++){wkKigyoMTbl[i] = new Array;}
		<%for xIdx=0 to aglngKigyoCnt - 1 %>
			wkKigyoMTbl[0][<%=xIdx%>] = "<% = agstrKigyoMTbl(0,xIdx) %>"; //企業略称
			wkKigyoMTbl[1][<%=xIdx%>] = "<% = agstrKigyoMTbl(1,xIdx) %>"; //企業略称
			wkKigyoMTbl[2][<%=xIdx%>] = "<% = agstrKigyoMTbl(2,xIdx) %>"; //摘要区分
		<%next%>
		//企業略称・摘要区分をhiddenに設定
		document.frmSearch.hidKigyoCD.value=wkKigyoMTbl[0][0];
		document.frmSearch.hidKigyoNM.value=wkKigyoMTbl[1][0];
		document.frmSearch.hidTekiyoKubun.value=wkKigyoMTbl[2][0];
	}
	-->
	</script>
	</html>
<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/29 Ver 7.5.29 新規作成  by Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "default.asp?errFlg=1";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: Function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業の情報を取得
'*  引数　　　: 無し
'*  戻り値　　: 成功: true, 失敗: false
'*  備考　　　: 無し
'*  更新履歴  : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
Dim xSql

	afGetKigyo = false

	'◆◆◆ 該当する企業CD/企業名称を検索するクエリを作成 ◆◆◆
	If  Session("wk_ComType") = 2 Then
		'仕入先でログインした場合
		xSql = " SELECT M_摘要管理.企業CD, M_企業.企業略称, M_摘要管理.摘要区分 "
		xSql = xSql & " FROM M_摘要管理 "
		xSql = xSql & " INNER JOIN M_企業選択 "
		xSql = xSql & " ON M_企業選択.企業CD = M_摘要管理.企業CD "
		xSql = xSql & " AND M_企業選択.仕入先CD = M_摘要管理.仕入先CD "
		xSql = xSql & " LEFT JOIN M_企業 "
		xSql = xSql & " ON M_企業.企業CD = M_企業選択.企業CD"
		xSql = xSql & " WHERE M_企業選択.仕入先CD=" & Session("WK_ComCD")
		xSql = xSql & " AND M_摘要管理.摘要区分 <> 0 "
		xSql = xSql & " AND M_摘要管理.摘要区分 <> 2 "
		xSql = xSql & " ORDER BY M_摘要管理.企業CD ASC "
	Else
		'企業でログインした場合
		xSql = " SELECT M_摘要管理.仕入先CD, M_仕入先.仕入先略称, M_摘要管理.摘要区分 "
		xSql = xSql & " FROM M_摘要管理 "
		xSql = xSql & " INNER JOIN M_企業選択 "
		xSql = xSql & " ON M_企業選択.企業CD = M_摘要管理.企業CD "
		xSql = xSql & " AND M_企業選択.仕入先CD = M_摘要管理.仕入先CD "
		xSql = xSql & " LEFT JOIN M_仕入先 "
		xSql = xSql & " ON M_仕入先.仕入先CD = M_企業選択.仕入先CD"
		xSql = xSql & " WHERE M_企業選択.企業CD=" & Session("WK_ComCD")
		xSql = xSql & " AND M_摘要管理.摘要区分 <> 0 "
		xSql = xSql & " AND M_摘要管理.摘要区分 <> 2 "
		xSql = xSql & " ORDER BY M_摘要管理.仕入先CD ASC "	
	End If

	' クエリを実行して検索結果を配列に取得
	agintKigyoResult = cfMkArraySearchData(xSql, aglngKigyoCnt, agstrKigyoMTbl, true)

	Select Case agintKigyoResult
		Case SQL_NG		' SQLエラー発生
			Call csOutputLogTxt(err.number, "afGetKigyo(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe50")
			Call asDisplayMsg(1001)
			Exit Function
	End Select

	afGetKigyo = true
	
End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
</html>
<%
End Sub
%>

<%
Function afGetMessage(apintMsgCd)
'************************************************************************
'*  関数名      : afGetMessage()
'*  版数        : 001
'*  機能概要    : asDisplayMsg用のメッセージを返却する
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : asDisplayMsg用のメッセージ
'*  備考        :
'*  更新履歴    : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'************************************************************************
	Select Case apintMsgCd
	Case 100
		afGetMessage = "摘要管理マスタに必要なデータが<br>存在しませんでした"
	Case else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			afGetMessage = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			afGetMessage = "検索結果がありませんでした。"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			afGetMessage = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			afGetMessage = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
End Function
%>
