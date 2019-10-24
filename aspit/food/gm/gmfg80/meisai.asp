	<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/03/10 Ver 001 版数を001とする  by 樋野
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
	Dim apstrKigyoTenTbl()		'企業店舗格納配列
	Dim aplngKigyoTenCnt		'企業店舗データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
	Dim aplngKigyoCd			'企業CD
	Dim aplngKigyoCdM			'企業CD明細
	Dim aplngLKigyoCd			'ログイン企業CD
	Dim aplngTenpoCd			'店舗CD
	Dim aplngTenpoCdM			'店舗CD明細
	Dim aplngUserId				'ユーザID
	Dim aplngLUserId			'ログインユーザID
	Dim apstrKigyoCdFrom		'企業CDfrom
	Dim apstrKigyoCdTo			'企業CDto
	Dim apstrKigyoKana			'企業カナ
	Dim apstrTenpoCdFrom		'店舗CDfrom
	Dim apstrTenpoCdTo			'店舗CDto
	Dim apstrTenpoKana			'店舗カナ
	Dim apintSentaku
	
		
	'メイン
	call asMain
	
Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apstrKigyoCdFrom = Request("hidKigyoCdFrom")			'企業CDfrom
	apstrKigyoCdTo   = Request("hidKigyoCdTo")				'企業CDto
	apstrKigyoKana   = Request("hidKigyoKana")				'企業名
	apstrTenpoCdFrom = Request("hidTenpoCdFrom")			'店舗CDfrom
	apstrTenpoCdTo   = Request("hidTenpoCdTo")				'店舗CDto
	apstrTenpoKana   = Request("hidTenpoKana")				'店舗名
	apstrPhase       = Request("hidPhase")					'フェイズ設定
	aplngKigyoCd     = Request("hidKigyoCd")				'企業CD
	aplngKigyoCdM    = Request("hidKigyoCdM")				'企業CD明細
	aplngTenpoCd     = Request("hidTenpoCd")				'店舗CD
	aplngTenpoCdM    = Request("hidTenpoCdM")				'店舗CD明細
	aplngUserId      = Request("hidUserId")					'選択ユーザID
	aplngLUserId     = Session("LogonID")					'ログインユーザID
	aplngLKigyoCd    = Session("wk_ComCD")					'ログイン企業CD
	apintSentaku     = Request("hidSentakuChk")				'選択分/未選択分/全部

	
	select Case apstrPhase
	Case 0
	'企業情報表示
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
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xWhere

	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xStr = "  SELECT M_企業.企業CD,M_店舗.店舗CD,M_企業.企業名称,M_企業.企業略称,M_店舗.店舗名称,"
 	xStr = xStr & "TBL_選択.ﾛｸﾞｲﾝ企業CD,TBL_選択.ﾛｸﾞｲﾝﾕｰｻﾞID,TBL_選択.企業CD,TBL_選択.店舗CD"
 	xStr = xStr & ",CASE WHEN TBL_選択.企業CD Is Null THEN '' "
 	xStr = xStr & " ELSE CASE WHEN TBL_選択.ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd & " AND "
 	xStr = xStr & " M_店舗.店舗CD = TBL_選択.店舗CD THEN 'CHECKED' "
 	xStr = xStr & " ELSE 'disabled' END END"
	xStr = xStr & " FROM M_店舗 (nolock) " 
	xStr = xStr & " INNER JOIN  M_企業 (nolock) "
	xStr = xStr & "   ON M_店舗.企業CD=M_企業.企業CD" 
	xStr = xStr & " LEFT JOIN   (SELECT * FROM M_SVR担当店舗"
	xStr = xStr & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd
	xStr = xStr & " AND   M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & aplngUserId & "') AS TBL_選択"
	xStr = xStr & "  ON   TBL_選択.ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd  
	xStr = xStr & " AND   TBL_選択.企業CD = M_店舗.企業CD"
	xStr = xStr & " AND   TBL_選択.店舗CD = M_店舗.店舗CD"
	
	'WHERE
	xWhere = " WHERE M_企業.企業CD >= " & apstrKigyoCdFrom 
	xWhere = xWhere & " AND M_企業.企業CD <= " & apstrKigyoCdTo
	if apstrKigyoKana <> "" then
	'企業略称絞込み有り
		xWhere = xWhere & " AND M_企業.企業略称 like '%" & apstrKigyoKana & "%' "
	end if
	xWhere = xWhere & " AND M_店舗.店舗CD >= " & apstrTenpoCdFrom 
	xWhere = xWhere & " AND M_店舗.店舗CD <= " & apstrTenpoCdTo
	if apstrTenpoKana <> "" then
	'店舗名称絞込み有り
		xWhere = xWhere & " AND M_店舗.店舗名称 like '%" & apstrTenpoKana & "%' "
	end if	
	
	if apintSentaku <> "0" then
	'選択有無絞込み有り
		if apintSentaku="1" then
			xWhere = xWhere & " AND Not TBL_選択.企業CD is Null"
		else
			xWhere = xWhere & " AND TBL_選択.企業CD is Null"
		end if
	end if
	xStr = xStr & xWhere
	xStr = xStr & " ORDER BY M_企業.企業CD,M_店舗.店舗CD" 

	'企業店舗データ取得
	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),15,aplngRecNum,aplngKigyoTenCnt,apstrKigyoTenTbl,true)

	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
		exit sub
	case SQL_NG
		'エラー
		call asDispHtml(99)
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg80")	
		exit sub
	case else
		'表示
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
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim btnNext
Dim btnBack
Dim xIdx
Dim apstrKigyoNm
Dim apstrUserNm


	'企業略称取得
	xStr = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & aplngKigyoCd 
	if cfGetSearchData(xStr,apstrKigyoNm,true) <> SQL_SUCCESS then
		call asDispHtml(3)
		exit sub
	end if
	
	'ﾕｰｻﾞｰ名取得
	xStr = "SELECT ﾕｰｻﾞ名 FROM M_ユーザ WHERE ﾕｰｻﾞID = " & "'" & aplngUserId & "'" 
	xStr = xStr & " AND 企業CD = " & aplngKigyoCd 
	xStr = xStr & " AND 店舗CD = " & aplngTenpoCd 
	if cfGetSearchData(xStr,apstrUserNm,true) <> SQL_SUCCESS then
		call asDispHtml(4)
		exit sub
	end if


%>	
<body>

	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidSentakuChk"  value=<% = apintSentaku %>>
		<input type="hidden" name="hidKigyoCd"     value=<% = aplngKigyoCd %>>
		<input type="hidden" name="hidTenpoCd"     value=<% = aplngTenpoCd %>>
		<input type="hidden" name="hidKigyoTenCnt" value=<% = aplngKigyoTenCnt - 1 %>>
		<input type="hidden" name="hidDataCnt"     value=<% = ubound(apstrKigyoTenTbl,2) %>>
		<input type="hidden" name="hidRecNum"      value="<% = aplngRecNum %>">
		<input type="hidden" name="hidKigyoCdFrom" value="<% = apstrKigyoCdFrom %>"> 
		<input type="hidden" name="hidKigyoCdTo"   value="<% = apstrKigyoCdTo %>">  
		<input type="hidden" name="hidKigyoKana"   value="<% = apstrKigyoKana %>"> 
		<input type="hidden" name="hidTenpoCdFrom" value="<% = apstrTenpoCdFrom %>"> 
		<input type="hidden" name="hidTenpoCdTo"   value="<% = apstrTenpoCdTo %>">
		<input type="hidden" name="hidUserId"      value="<% = aplngUserId %>">   
		<input type="hidden" name="hidLUserId"     value="<% = aplngLUserId %>">     
		<input type="hidden" name="hidTenpoKana"   value="<% = apstrTenpoKana %>"> 
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%" align="center">
	<tr align="center">
		<td NOWRAP align="center" valign="top">
	<!-- 企業略称表示 -->
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="22px">
			<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ﾕｰｻﾞID</font></td>
			<td width="270px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = aplngUserId %></td></tr>
		<tr height="22px">
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業名称</font></td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrKigyoNm %></td></tr>
		<tr height="22px">
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ﾕｰｻﾞ名</font></td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrUserNm %></td></tr>		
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
		
		<!-- 企業店舗テーブル表示 -->
		<table width="680px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<td width="12%" align="center"><font color="white">企業CD</font></td>
			<td width="12%" align="center"><font color="white">店舗CD</font></td>
			<td width="32%" align="center"><font color="white">企業名</font></td>
			<td width="38%" align="right"><font color="white">店舗名　　　　(<%=aplngKigyoTenCnt%>件)</font></td>
			<td width="8%" align="center"><font color="white">選択</font></td></tr>
<%
	for xIdx=0 to ubound(apstrKigyotenTbl,2)
%>
		<tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<td align="right"><% = apstrKigyoTenTbl(0,xIdx) %>
				<input type="hidden" name="hidKigyoCdM" value="<% = apstrKigyoTenTbl(0,xIdx) %>"></td>
			<td align="left"><% = apstrKigyoTenTbl(1,xIdx) %></td>
				<input type="hidden" name="hidTenpoCdM" value="<% = apstrKigyoTenTbl(1,xIdx) %>"></td>
			<td align="left"><% = apstrKigyoTenTbl(3,xIdx) %></td>
			<td align="left"><% = apstrKigyoTenTbl(4,xIdx) %></td>
			<td align="center">
				<INPUT type="checkbox" name="chkSentaku" value="<% = xIdx %>"<% = apstrKigyoTenTbl(9,xIdx) %>>
			</td>
		</tr>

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
<%	if ubound(apstrKigyoTenTbl,2)=0 then	%>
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
<%	if ubound(apstrKigyoTenTbl,2)=0 then	%>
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
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
'************************************************************************
dim apstrTemp
dim apstrChkNm
dim apstrChkKig
dim apstrChkTen
dim xIdx
dim yIdx
dim aplngRecCnt		'更新件数
dim apstrflg
dim apstrSvrKigyo

	on error resume next
	
	asKoushin=false

	apstrChkNm =Split(Request("chkSentaku"),",")
	apstrChkKig=Split(Request("hidKigyoCdM"),",")
	apstrChkTen=Split(Request("hidTenpoCdM"),",")	
	
	'企業マスタ内データ存在チェック
	xStr = "select 企業略称 from M_企業 where 企業CD = " & aplngKigyoCd 
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		call asDispHtml(3)
		exit function
	end if
	
	if cfConnectDatabase = false then	'DB接続
		call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","gmfg80")
		call asDispHtml(99)
		exit function
	end if
	
	objConn.BeginTrans
	
		'SVR担当店舗のデータ削除
	xStr = "DELETE FROM M_SVR担当店舗 " 
	xStr = xStr & "WHERE  ﾛｸﾞｲﾝﾕｰｻﾞID = '" & aplngUserId & "'"  				
	xStr = xStr & " AND   ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd			
	xStr = xStr & " AND 企業CD IN (" & Request("hidKigyoCdM") & ")"		
	xStr = xStr & " AND 店舗CD IN (" & Request("hidTenpoCdM") & ")"	
	objConn.execute xStr,aplngRecCnt
	if ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	else
		'ｴﾗｰﾛｸﾞ
		call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "deleteｴﾗｰ", "Error","gmfg80")
		objConn.RollbackTrans
		call asDispHtml(99)
		exit function
	end if	
		
	for xIdx=0 to Ubound(apstrChkNm)
		yIdx = apstrChkNm(xIdx)					'ﾁｪｯｸしたIdxを格納

		xStr = "INSERT INTO M_SVR担当店舗 "
		xStr = xStr & "(ﾛｸﾞｲﾝ企業CD,ﾛｸﾞｲﾝﾕｰｻﾞID,企業CD,店舗CD,ﾕｰｻﾞID,更新日付)"
		xStr = xStr & "VALUES("
		xStr = xStr & aplngKigyoCd       & ",'"  & aplngUserId       & "',"
		xStr = xStr & apstrChkKig(yIdx)  & ","   & apstrChkTen(yIdx) & ",'"
		xStr = xStr & Session("LogonID") & "','" & cfSetDatetime	 & "')"
		objConn.execute xStr
		if ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		else
			'ｴﾗｰﾛｸﾞ
			call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "insertｴﾗｰ", "Error","gmfg80")
			objConn.RollbackTrans
			call asDispHtml(99)
			exit function
		end If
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
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "登録が完了しました"
	case 2
		xMsg = "検索データがありませんでした"
	case 3
		xMsg = "企業コード『" & aplngKigyoCd & "』が削除されています"
	case 4
		xMsg = "ﾕｰｻﾞID,企業CD,店舗CD『" & aplngUserId & "," & aplngKigyoCd & "," & aplngTenpoCd & "』が削除されています"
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