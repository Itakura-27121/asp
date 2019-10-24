<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
%>
<html>
	<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	//検索範囲From＆Toのチェック
	function ChkFromTo() {
		//全角から半角へ変更(txtFrom)
<%		csToHankaku "document.frmChgPage.txtFrom"	%>
		//数値チェック(txtFrom)
<%		csIsNumeric "document.frmChgPage.txtFrom"	%>
		//全角から半角へ変更(txtTo)
<%		csToHankaku "document.frmChgPage.txtTo"		%>
		//数値チェック(txtTo)
<%		csIsNumeric "document.frmChgPage.txtTo"		%>
		//大小比較チェック
<%		csNumcompare "document.frmChgPage.txtFrom","document.frmChgPage.txtTo"	%>

		if(document.frmChgPage.selBumonList.length != 'undefined') {
			if(document.frmChgPage.selBumonList.selectedIndex < 0) {
				alert("部門が選択されていません");
				return false;
			}
		}
		return true;
	}

	// 選択された売上分類情報をmeisai.aspに渡す
	function asDataSend(apintKigyoCd, apintTenpoCd, apstrTenpoNm, apintBumonCd, apstrBumonNm, apintBunruiCd, apstrBunruiNm) {
		//明細表示用
		frmMeisai.hidKigyoCd.value = apintKigyoCd;
		frmMeisai.hidTenpoCd.value = apintTenpoCd;
		frmMeisai.hidTenpoNm.value = apstrTenpoNm;
		frmMeisai.hidBumonCd.value = apintBumonCd;
		frmMeisai.hidBumonNm.value = apstrBumonNm;
		frmMeisai.hidBunruiCd.value = apintBunruiCd;
		frmMeisai.hidBunruiNm.value = apstrBunruiNm;
		frmMeisai.submit();
	}
	//表示件数セット
	function asSetCookie(apintKensu) {
		parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
		csSetCookie("DefaultKensu",apintKensu);
	}
//-->
</script>

<%
	call csSetCookie

	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrTenpoData()		'店舗配列
	Dim aglngTenpoCount
	Dim aglngTenpoResult
	Dim agstrBumonData()		'部門配列
	Dim aglngBumonCount
	Dim aglngBumonResult
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim aglngKigyoCd			'企業CD
	Dim agintTenpoCd			'店舗CD
	Dim agstrBumonCd			'部門CD(複数選択時カンマ区切り文字列)
	Dim agintIndex
	Dim agblnResultFlg			'検索結果フラグ

	Dim aglngHyoujiKensu 			'表示件数

	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")

	'表示件数
	aglngHyoujiKensu = CINT(Request("selHyoujiKensuList"))

	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		' 部門配列を取得
		xStr = "select 店舗CD, 部門CD, 部門名称 from M_部門 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd
		If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then
			' 店舗ログイン時は店舗で絞込み
			xStr = xStr & " and 店舗CD = " & Session("wk_BrcCd")
		End If
		xStr = xStr & " order by 店舗CD, 部門CD "
		aglngBumonResult = cfMkArraySearchData(xStr, aglngBumonCount, agstrBumonData, True)
		Select Case agintResultFlg
			Case SQL_SUCCESS, SQL_DATA_NONE
			Case Else
				Call csOutputLogTxt(Err.Number, "asMain(list.asp)：" & Err.Description & "【SQL】" & xStr, "Error", "gmff40")
				Call asDisplayMsg(99)
				Exit Sub
		End Select

		' 店舗配列を取得
		xStr = " select 店舗CD, 店舗名称 from M_店舗 "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗区分 = 0"
		If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then
			' 店舗ログイン時は店舗で絞込み
			xStr = xStr & " and 店舗CD = " & Session("wk_BrcCd")
		End If
		xStr = xStr & " order by 店舗CD"
		aglngTenpoResult = cfMkArraySearchData(xStr,aglngTenpoCount,agstrTenpoData,True)
		Select Case agintResultFlg
			Case SQL_SUCCESS
				If CLng(aglngTenpoCount) > 0 Then
					' 店舗選択部分HTML文作成
					Call asEditHTML_TenpoM
				Else
					Call asDisplayMsg(1)
					Exit Sub
				End If
			Case SQL_DATA_NONE, SQL_DATA_DEL
				Call asDisplayMsg(1)
				Exit Sub
			Case Else
				Call csOutputLogTxt(Err.Number, "asMain(list.asp)：" & Err.Description & "【SQL】" & xStr, "Error", "gmff40")
				Call asDisplayMsg(99)
				Exit Sub
		End Select
%>
					<tr>
						<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">コード</font>
						</td>
						<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
							<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
							～
							<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
						</td>
					</tr>
					<tr>
						<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">名称</font></td>
						<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
							＊<input type="text" name="txtMeisyo" style="HEIGHT: 22px; WIDTH: 120px">＊
						</td>
					</tr>
				</table>
				<p>
				<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" id="button1" name="btnSerch"
					 onclick=" if (ChkFromTo()){asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}">
				<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
			</form>
		</center>
	</body>
</html>
<%
		exit sub
	end if

	' 店舗CD
	If Request("selTenpoList")="NOSELECT" Or Request("selTenpoList")= "" Then
		If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then
			agintTenpoCd = Session("wk_BrcCd")
		Else
			agintTenpoCd = ""
		End If
	Else
		agintTenpoCd = Request("selTenpoList")
	End if
	' 部門CD
	If InStr(Request("selBumonList"), "NOSELECT") > 0 Or Request("selBumonList")= "" Then
''	If Request("selBumonList") = "NOSELECT" Or Request("selBumonList") = "" Then
		agstrBumonCd = ""
	Else
		agstrBumonCd = Request("selBumonList")
	End If
	' 売上分類CDのFrom～To
	aglngFrom = Request("txtFrom")
	If aglngFrom= "" Then
		aglngFrom = 0
	End If
	aglngTo = Request("txtTo")
	If aglngTo = "" Then
		aglngTo = 9999
	End If
	'ﾒﾆｭｰ名称
	agstrKensakuNm = CStr(Request("txtMeisyo"))

	'SQL文
	xStr = "select M_売上分類.企業CD, M_売上分類.店舗CD, M_店舗.店舗名称, isnull(M_売上分類.部門CD, 0), isnull(M_部門.部門名称, '') as 部門名称 "
	xStr = xStr & ", M_売上分類.売上分類CD, M_売上分類.売上分類名称 "
	xStr = xStr & " from M_売上分類 inner join M_店舗 on "
	xStr = xStr & " 	M_売上分類.企業CD = M_店舗.企業CD and M_売上分類.店舗CD = M_店舗.店舗CD "
	xStr = xStr & " left join M_部門 on "
	xStr = xStr & " 	M_売上分類.企業CD = M_部門.企業CD and M_売上分類.店舗CD = M_部門.店舗CD and M_売上分類.部門CD = M_部門.部門CD "
	xStr = xStr & " where M_売上分類.企業CD = " & aglngKigyoCd
	If agintTenpoCd <> "" Then
		xStr = xStr & " and M_売上分類.店舗CD = " & agintTenpoCd
	End If
	If agstrBumonCd <> "" Then
		xStr = xStr & " and M_売上分類.部門CD in (" & agstrBumonCd & ") "
	End If
	xStr = xStr & " and M_売上分類.売上分類CD between " & aglngFrom & " and " & aglngTo 
	If agstrKensakuNm <> "" Then
		xStr = xStr & " and M_売上分類.売上分類名称 like '%" & agstrKensakuNm & "%' "
	End If
	xStr = xStr & " order by M_売上分類.企業CD, M_売上分類.店舗CD, M_売上分類.部門CD, M_売上分類.売上分類CD "

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	agintResultFlg = cfMkSearchTbl(xStr, Request("hidKensakuHoukou"), CInt(aglngHyoujiKensu), aglngRcdNum, aglngTotalData, agstrTblData, True)
	Select Case agintResultFlg
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff40")
			Call  asDisplayMsg(99)
		Case SQL_DATA_NONE
			Call  asDisplayMsg(10)
		Case SQL_DATA_DEL
			Call  asDisplayMsg(20)
		Case Else
			Call asEditHTML
	End Select
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
	<body>
<% 
	'ページ判定処理
	Select Case agintResultFlg
		Case BUTTON_NONE
			'初回検索時,残りデータ無しの処理
		Case BUTTON_BACK
			'最後のページのときの処理
			apblnNextBtn="disabled"
			apblnBackBtn=""
		Case BUTTON_BOTH
			'途中のページのときの処理
			apblnNextBtn=""
			apblnBackBtn=""
		Case BUTTON_NEXT
			'最初のページのときの処理
			apblnNextBtn=""
			apblnBackBtn="disabled"
	End Select

	If agintResultFlg <> BUTTON_NONE Then
%>
		<table width="100%" align="center" border="0" cellspacing="1" cellpadding="1">
			<tr>
				<td nowrap align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%>
						onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
				<td nowrap align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%>
						onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
		</table>
<%	End If

	'結果表示
	Call asKekkaTbl
%>
		<form action="list.asp" method="post" name="frmChgPage" target="fraList">
			<input type="hidden" name="selPage" value=<% = aglngHyoujiKensu %>>
			<input type="hidden" name="hidKensakuHoukou">
			<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
			<input type="hidden" name="selHyoujiKensuList" value=<% = aglngHyoujiKensu %>>
			<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
			<input type="hidden" name="txtTo" value=<% = aglngTo %>>
			<input type="hidden" name="selTenpoList" value="<% = agintTenpoCd %>">
			<input type="hidden" name="txtMeisyo" value=<% = agstrKensakuNm %>>
		</form>
	</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim apintIndx 
	Dim apintTenpoCd
	Dim apintBumonCd
	Dim i
%>
		<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="1"
					bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
					bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
					bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr align="center">
				<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
					<font color="white">件数：</font>
					<font color="white"><strong><% = aglngTotalData %></strong></font>
					<font color="white">件（</font>
<%			If CCur(aglngTotalData) <= CCur(aglngHyoujiKensu) Then	%>
					<font color=white>1</font>
<%			Else	%>
					<select name="selPage" style="width: 45px" onchange="MovePage(this.value);frmChgPage.submit();">
<%				For i = 1 To CCur((aglngTotalData+aglngHyoujiKensu-1) \ aglngHyoujiKensu)	%>
<%					If i = CLng(aglngRcdNum) / CLng(aglngHyoujiKensu) + 1 Then	%>
						<option value="<%=i%>" selected><%=i%></option>
<%					Else %>
						<option value="<%=i%>"><%=i%></option>
<%					End If %>
<%				Next	%>
					</select>
<%			End If	%>
					<font color=white>/ <% = (aglngTotalData+aglngHyoujiKensu-1)\aglngHyoujiKensu %>ページ）</font>
				</td>
			</tr>
		</table>

		<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1"
					bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
					bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
					bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
				<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売上分類名称</font></td>
			</tr>
			<form action method="post" name="frmList">

<%		apintIndx = 0	%>
<%		apintTenpoCd=99999	%>
<%		apintBumonCd=99999	%>

<%		Do until apintIndx > ubound(agstrTblData,2)	%>
<%			If CLng(apintTenpoCd) <> CLng(agstrTblData(1,apintIndx)) Then	%>
<%				' 店舗CDを切替	%>
<%				apintTenpoCd = CLng(agstrTblData(1,apintIndx))	%>
<%				' ついでに部門CDをクリア	%>
<%				apintBumonCd = 99999	%>
				<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<td  colspan=2><%=agstrTblData(2,apintIndx)%></td></tr>
<%			Else	%>
<%				If (CLng(apintBumonCd) <> CLng(agstrTblData(3, apintIndx))) And CLng(agstrTblData(3, apintIndx)) <> 0 Then %>
<%					' 部門CDを切替	%>
<%					apintBumonCd = CLng(agstrTblData(3, apintIndx))	%>
				<tr bgcolor="Khaki">
					<td  colspan=2><%=agstrTblData(4, apintIndx)%></td></tr>
<%				Else	%>
				<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
<%					' 企業CD, 店舗CD, 店舗名称, 部門CD, 部門名称, 売上分類CD, 売上分類名称をmeisai.aspに渡す %>
					<!--売上分類CD-->
					<td align="right">
						<a href="javascript:asDataSend(<%=agstrTblData(0,apintIndx)%>,<%=agstrTblData(1,apintIndx)%>,'<%=agstrTblData(2,apintIndx)%>',
								<%=agstrTblData(3,apintIndx)%>,'<%=agstrTblData(4,apintIndx)%>',<%=agstrTblData(5,apintIndx)%>,'<%=agstrTblData(6,apintIndx)%>');
							frmMeisai.submit();">
							<% = agstrTblData(5,apintIndx) %></a></td>
					<!--売上分類名称-->
					<td>
						<a href="javascript:asDataSend(<%=agstrTblData(0,apintIndx)%>,<%=agstrTblData(1,apintIndx)%>,'<%=agstrTblData(2,apintIndx)%>',
								<%=agstrTblData(3,apintIndx)%>,'<%=agstrTblData(4,apintIndx)%>',<%=agstrTblData(5,apintIndx)%>,'<%=agstrTblData(6,apintIndx)%>');
							frmMeisai.submit();">
							<% = agstrTblData(6,apintIndx) %></a></td>
				</tr>
<%				apintIndx = apintIndx + 1	%>
<%				End If %>
<%			End If	%>
<%		Loop %>
		</table>
	</form>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidKigyoCd">
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidTenpoNm">
		<input type="hidden" name="hidBumonCd">
		<input type="hidden" name="hidBumonNm">
		<input type="hidden" name="hidBunruiCd">
		<input type="hidden" name="hidBunruiNm">
	</form>
<%
End Sub
%>

<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: asEditHTML_TenpoM
'*  版数　　　: 001
'*  機能概要　: 店舗CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim apintIndx 

	'If CLng(aglngBumonCount) = 0 Then
	'	' 部門が全く無い場合
	'	Erase agstrBumonData
	'	Redim agstrBumonData(0, 2)
	'	agstrBumonData(0, 0) = 0
	'	agstrBumonData(0, 1) = 0
	'	agstrBumonData(0, 2) = ""
	'	aglngBumonResult = 0
	'End If

	' 店舗と部門のセレクトボックスを親子関係に設定
	cgstrSecondValueNm = "valBumon"
	cgstrSecondTextNm  = "txtBumon"
	cgstrSecondCountNm = "cntBumon"
	Call csMoveArray(agstrTenpoData, cgintFirst)
	Call csMoveArray(agstrBumonData, cgintSecond)
	Call csMakeSecondArray(aglngBumonResult, aglngTenpoCount, 0, 0, 1, 2)
	Call csChgSecondListValue
%>
<%	If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then %>
	<body onload="document.frmChgPage.selHyoujiKensuList.focus();">
<%	Else	%>
<%		If CLng(aglngBumonCount) > 0 Then	%>
	<body onload="csChgSecondListValue(frmChgPage.selBumonList, 0, null, true, true, valBumon, txtBumon, cntBumon);
				document.frmChgPage.selHyoujiKensuList.focus();">
<%		Else	%>
	<body onload="document.frmChgPage.selHyoujiKensuList.focus();">
<%		End If	%>
<%	End If %>
		<center>
			<form action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
				<input type="hidden" name="hidKensakuHoukou" value="0">
				<input type="hidden" name="hidRcdNumber" value="0">
				<p>
				<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
						bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
						bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
						bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
						<td ALIGN="center"><font color="white">売上分類検索</font></td>
					</tr>
				</table>
				<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
						bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
						bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
						bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr>
						<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">表示件数</font>
						</td>
						<td NOWRAP WIDTH="" bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%					For apintIndx = 5 To 25 Step 5	%>
<%						If apintIndx = CInt(aglngHyoujiKensu) Then	%>
								<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
<%						Else	%>
								<option value="<%=apintIndx%>"><%=apintIndx%></option>
<%						End If	%>
<%					Next	%>
							</select>
							<font color="black">件</font>
						</td>
					</tr>
<%				If CStr(Session("wk_ComType")) = CStr(CON_TENPO) Then %>
					<input type="hidden" name="selTenpoList" value="<%= Session("wk_BrcCd")%>">
<%				Else %>
					<tr>
						<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">店舗名</font></td>
						<td NOWRAP align="center"  bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select id="TenpoList" name="selTenpoList" style="WIDTH:100%" align="center"
<%							If CLng(aglngBumonCount) > 0 Then	%>
								onchange="csChgSecondListValue(frmChgPage.selBumonList, this.selectedIndex, null, true, true, valBumon, txtBumon, cntBumon);"
<%							End If	%>
							>
<%						Call csMakeList(agstrTenpoData, 0, 1, 0, true, aglngTenpoCount) %>
							</select>
						</td>
					</tr>
<%				End If %>
<%				If CLng(aglngBumonCount) > 0 Then	%>
					<tr>
						<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">部門名</font></td>
						<td NOWRAP align="center"  bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select multiple size="5" id="BumonList" name="selBumonList" style="WIDTH:100%" align="center">
<%						Call csMakeList(agstrBumonData, 1, 2, "NOSELECT", true, aglngBumonCount) %>
							</select>
						</td>
					</tr>
<%				Else	%>
					<input type="hidden" name="selBumonList" value="0">
<%				End If	%>
<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成 by 安倍
'************************************************************************
	Dim apstrMsg

	Select Case apintMsgCd
		case 1
			apstrMsg = "店舗マスタに該当データがありません"
		Case 10
			apstrMsg = "検索データはありませんでした"
		Case 20
			apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
		Case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
	<body>
		<center>
			<strong><font color="red"><%=apstrMsg%></font></strong>
			<p>
			<form action="list.asp" method="post" name="frmChgPage" target="fraList">
				<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
				<input type="hidden" name="selHyoujiKensuList" value=<% = aglngHyoujiKensu %>>
			</form>
		</center>
	</body>
</html>
<%
End Sub
%>
<script Language="JavaScript">
<!--//
	function MovePage(xNum) {
		ajDisable();
		frmChgPage.hidKensakuHoukou.value=1;
		frmChgPage.hidRcdNumber.value=<% = aglngHyoujiKensu%> * (xNum - 2);
		frmChgPage.submit();
	}

	function ajDisable() {
<%		Select Case agblnResultFlg
			Case BUTTON_NONE
				'初回検索時,残りデータ無しの処理
			Case BUTTON_BACK
				'最後のページのときの処理
%>				frmChgPage.btnBack.disabled=true;
<%			Case BUTTON_BOTH
				'途中のページのときの処理
%>				frmChgPage.btnBack.disabled=true;
				frmChgPage.btnNext.disabled=true;
<%			Case BUTTON_NEXT
				'最初のページのときの処理
%>				frmChgPage.btnNext.disabled=true;
<%		End Select	%>
		frmChgPage.selPage.disabled=true;
	}
//-->
</script>
