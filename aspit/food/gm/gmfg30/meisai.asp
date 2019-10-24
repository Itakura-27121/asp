<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/04/08 Ver 001 版数を001とする  by 片平
'************************************************************************
%>
<%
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
<SCRIPT Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>

<%
	Dim apstrKigyoTbl()			'仕入先格納配列
	Dim aplngKigyoCnt			'仕入先データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
	Dim aplngShiireCd			'ASPITメーカーCD
	Dim aplngUserCd				'ユーザID
	Dim apstrKigyoCdFrom
	Dim apstrKigyoCdTo
	Dim apstrKigyoKana
	Dim apintSentaku
	
	'メイン
	call asMain
	
Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apstrKigyoCdFrom = Request("hidKigyoCdFrom")
	apstrKigyoCdTo = Request("hidKigyoCdTo")
	apstrKigyoKana = Request("hidKigyoKana")
	apstrPhase = Request("hidPhase")					'フェイズ設定
	aplngShiireCd = Request("hidShiiresakiCd")			'ASPITメーカーCD
	aplngUserCd = Session("LogonID")					'ユーザID
	apintSentaku = Request("hidSentakuChk")				'選択分/未選択分/全部
	
	select Case apstrPhase
	Case 0
	'仕入先表示
		call asMeisaiHTML
	Case 1
	'更新終了
		if (asKoushin) then
			call asDispHtml(1)
		end if
	Case 2
	'更新して次のページを表示
		if (asKoushin) then
			call asMeisaiHTML
		end if
	End select
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/08 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xWhere

	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xStr = " SELECT M_仕入先.仕入先CD,仕入先略称"
	xStr = xStr & ",CASE WHEN TBL_選択.関連仕入先CD Is Null THEN '' ELSE 'CHECKED' END"
	xStr = xStr & " FROM M_仕入先 "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_メーカー仕入先 WHERE ASPITメーカーCD=" & aplngShiireCd & ") TBL_選択"
	xStr = xStr & "   ON M_仕入先.仕入先CD=TBL_選択.関連仕入先CD" 
	
	'WHERE
	xWhere = xWhere & " WHERE M_仕入先.仕入先CD >= " & apstrKigyoCdFrom 
	xWhere = xWhere & " AND M_仕入先.仕入先CD <= " & apstrKigyoCdTo
	if apstrKigyoKana <> "" then
	'略称絞込み有り
		xWhere = xWhere & " AND M_仕入先.仕入先略称 like '%" & apstrKigyoKana & "%' "
	end if
	if apintSentaku <> "0" then
	'略称絞込み有り
		if apintSentaku="1" then
			xWhere = xWhere & " AND Not TBL_選択.ASPITメーカーCD is Null"
		else
			xWhere = xWhere & " AND TBL_選択.ASPITメーカーCD is Null"
		end if
	end if
	xStr = xStr & xWhere
	xStr = xStr & " ORDER BY M_仕入先.仕入先CD" 
	
	
	'仕入先データ取得
	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),15,aplngRecNum,aplngKigyoCnt,apstrKigyoTbl,true)
	
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg30")		
		call asDispHtml(99)
	case else
		'仕入先表示
		call asMeisaiMakeHTML()
	end select
End sub
%>

<%
Sub asMeisaiMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/08 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim btnNext
Dim btnBack
Dim xIdx
Dim apstrKigyoNm

	'仕入先略称取得	
	xStr = "SELECT メーカー名称 FROM M_メーカー WHERE ASPITメーカーCD = " & aplngShiireCd & ""	
	
	if cfGetSearchData(xStr,apstrKigyoNm,true) <> SQL_SUCCESS then
		Call csOutputLogTxt(err.number, "asMeisaiMakeHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg30")	
		call asDispHtml(3)
		exit sub
	end if

%>	
<body>

	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidSentakuChk" value=<% = apintSentaku %>>
		<input type="hidden" name="hidShiiresakiCd" value=<% = aplngShiireCd %>>
		<input type="hidden" name="hidKigyosakiCnt" value=<% = aplngKigyoCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrKigyoTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aplngRecNum %>">
		<input type="hidden" name="hidKigyoCdFrom" value="<% = apstrKigyoCdFrom %>"> 
		<input type="hidden" name="hidKigyoCdTo" value="<% = apstrKigyoCdTo %>">  
		<input type="hidden" name="hidKigyoKana" value="<% = apstrKigyoKana %>"> 
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%" align="center">
	<tr align="center">
		<td NOWRAP align="center" valign="top">
	<!-- メーカー表示 -->
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="22px">
			<td width="130px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASPITメーカーコード</font></td>
			<td width="220px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = aplngShiireCd %></td></tr>
		<tr height="22px">
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">メーカー名称</font></td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrKigyoNm %></td></tr>
		</table>
<%
	select case apstrResult
	case BUTTON_NONE
		btnBack="disabled"
		btnNext="disabled"
	case BUTTON_NEXT
		btnBack="disabled"
		btnNext=""
	case BUTTON_BACK
		btnBack=""
		btnNext="disabled"
	case BUTTON_BOTH
		btnBack=""
		btnNext=""
	end select
%>
		<input type="hidden" name="hidPageHoukou">
		<table align="center" border="0" cellPadding="0" cellSpacing="0">
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();" id="button1" name="button1" <%=btnNext%>></td>
			<td width="85px">
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();" id="button1" name="button1" <%=btnNext%>></td></tr>
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=1;frmKoushin.submit();" id="button1" name="button1"></td>
			<td width="85px">
				<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1"></td>
			<td width="85px">
				<input type="button" value="全選択" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="zensentaku();" id="button2" name="button2"></td>
			<td width="85px">
				<input type="button" value="選択解除" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="zensentaku_off();" id="button2" name="button2"></td></tr>
		</table>
		
		<!-- 仕入先表示 -->
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<td width="80px" align="center"><font color="white">仕入先コード</font></td>
			<td width="220px" align="right"><font color="white">仕入先略称　　　　　(<%=aplngKigyoCnt%>件)</font></td>
			<td width="40px" align="center"><font color="white">選択</font></td></tr>
<%
	for xIdx=0 to ubound(apstrKigyoTbl,2)
%>
		<tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<td align="right"><% = apstrKigyoTbl(0,xIdx) %>
				<input type="hidden" name="hidKigyoCd" value="<% = apstrKigyoTbl(0,xIdx) %>"></td>
			<td align="left"><% = apstrKigyoTbl(1,xIdx) %></td>
			<td  align="center">
				<INPUT type="checkbox" name="chkSentaku" value="<% = apstrKigyoTbl(0,xIdx) %>" <% = apstrKigyoTbl(2,xIdx) %>></td></tr>
<%
	next
%> 
		</table>
	</form></td></tr></table>
	
<script Language="JavaScript">
<!--
//全選択
function zensentaku()
{
<%	if ubound(apstrKigyoTbl,2)=0 then	%>
		frmKoushin.chkSentaku.checked=true;
<%	else	%>
	var jIdx;
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		frmKoushin.chkSentaku[jIdx].checked=true;
	}
<%	end if	%>
}
//全選択解除
function zensentaku_off()
{
<%	if ubound(apstrKigyoTbl,2)=0 then	%>
		frmKoushin.chkSentaku.checked=false;
<%	else	%>
	var jIdx;
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		frmKoushin.chkSentaku[jIdx].checked=false;
	}
<%	end if	%>
}
//-->
</script>
	</body>
	</html>
	<%
End sub
%>

<%
function asKoushin()
'************************************************************************
'*  関数名　　: Sub asKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/08 Ver 001 版数を001とする  by 片平
'************************************************************************
dim apstrTemp
dim apstrChkNm
dim xIdx
dim aplngRecCnt		'更新件数

	on error resume next
	
	asKoushin=false
	
	'M_メーカー内データ存在チェック
	xStr = "select メーカー略称 from M_メーカー where ASPITメーカーCD = " & aplngShiireCd 
	
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg30")		
		call asDispHtml(3)
		exit function
	end if
	
	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","gmfg30")
		call asDispHtml(99)
		exit function
	end if
	
	objConn.BeginTrans
	
	'メーカー仕入先マスタのデータ削除
	xStr = "DELETE FROM M_メーカー仕入先 WHERE ASPITメーカーCD = " & aplngShiireCd 
	xStr = xStr & " AND 関連仕入先CD IN (" & Request("hidKigyoCd") & ")"

	objConn.execute xStr,aplngRecCnt

		If ERR.NUMBER = 0 Then
			'Lﾛｸﾞ
			Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg30")
			objConn.RollbackTrans
			call asDispHtml(99)
			exit function
		End If

	apstrChkNm=Split(Request("chkSentaku"),",")
	'企業選択マスタにデータ登録
	for xIdx=0 to Ubound(apstrChkNm)
		'仕入先マスタのデータ存在確認
		xStr = "SELECT 仕入先CD FROM M_仕入先 WHERE 仕入先CD = " & apstrChkNm(xIdx)		
		
		if cfGetSearchData(xStr,apstrTemp,false) = SQL_SUCCESS then
			'登録
			xStr = "INSERT INTO M_メーカー仕入先(ASPITメーカーCD,関連仕入先CD,ﾕｰｻﾞID,更新日付)"
			xStr = xStr & " VALUES("
			xStr = xStr & aplngShiireCd & "," & apstrChkNm(xIdx) & ",'" & aplngUserCd & "','" & cfSetDatetime & "')"

			objConn.execute xStr

			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg30")
				objConn.RollbackTrans
				call asDispHtml(99)
				exit function
			End If

		end if
	next
	
	objConn.CommitTrans
	call cfCloseDatabase
	asKoushin=true
	
End function
%>

<% 
Sub asDispHtml(pPhase)
'************************************************************************
'*  関数名　　: asDispHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/08 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "更新が終了しました"
	case 2
		xMsg = "検索データがありませんでした"
	case 3
		xMsg = "ASPITメーカーコード『" & aplngShiireCd & "』が削除されています"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<font color="red"><b><%=xMsg%></b></font>
		<input type="hidden" name="hidErr" value="<%=err.Description%>"></td></tr>
	</table>

</body>
</html>
<%	
end Sub
%>