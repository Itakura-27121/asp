<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 食材選択マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/07/13 Rev6.7.19 新規作成 by 安倍
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--
//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	if (csFuncToHankaku(document.frmSearch.txtFrom)==false){return false;}
	//数値チェック(From)
	if (csFuncIsNumeric(document.frmSearch.txtFrom)==false){return false;}
	//全角から半角へ変更(To)
	if (csFuncToHankaku(document.frmSearch.txtTo)==false){return false;}
	//数値チェック(To)
	if (csFuncIsNumeric(document.frmSearch.txtTo)==false){return false;}
	//大小比較チェック
	if (csFuncNumcompare(document.frmSearch.txtFrom,document.frmSearch.txtTo)==false){return false;}
	//名称検索SQLチェック
	if (csFuncChkSQL(document.frmSearch.txtKana)==false){return false;}
	return true;
}

//
function afDataSend(xCd,xNm,xDaibunruiCd,xDaibunruiNm,xTyubunruiCd,xTyubunruiNm,xTaniCd,xTaniNm)
{
	//企業食材絞りこみ条件チェック
	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtFrom)==false){return false;}
	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtTo)==false){return false;}
	if (csFuncChkSQL(parent.fraShiborikomi.document.frmShiborikomi.txtKana)==false){return false;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtFrom.value==""){
		frmMeisai.hidSyokuzaiCdFrom.value = "";
	}else{
		frmMeisai.hidSyokuzaiCdFrom.value = parent.fraShiborikomi.document.frmShiborikomi.txtFrom.value;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtTo.value==""){
		frmMeisai.hidSyokuzaiCdTo.value = "";
	}else{
		frmMeisai.hidSyokuzaiCdTo.value = parent.fraShiborikomi.document.frmShiborikomi.txtTo.value;}
	frmMeisai.hidSyokuzaiKana.value = parent.fraShiborikomi.document.frmShiborikomi.txtKana.value;
	// 大分類CD選択
	if(parent.fraShiborikomi.document.frmShiborikomi.selDaibunrui.value == "NOSELECT") {
		frmMeisai.hidDaibunruiCd.value = 0;
	} else {
		frmMeisai.hidDaibunruiCd.value = parent.fraShiborikomi.document.frmShiborikomi.selDaibunrui.value;
	}
	// 中分類CD選択
	if(parent.fraShiborikomi.document.frmShiborikomi.selTyubunrui.value == "NOSELECT") {
		frmMeisai.hidTyubunruiCd.value = 0;
	} else {
		frmMeisai.hidTyubunruiCd.value = parent.fraShiborikomi.document.frmShiborikomi.selTyubunrui.value;
	}
	//明細表示用
	frmMeisai.hidKihonSyokuzaiCd.value = xCd;
	frmMeisai.hidKihonSyokuzaiNm.value = xNm;
	frmMeisai.hidKihonDaibunruiCd.value = xDaibunruiCd;
	frmMeisai.hidKihonDaibunruiNm.value = xDaibunruiNm;
	frmMeisai.hidKihonTyubunruiCd.value = xTyubunruiCd;
	frmMeisai.hidKihonTyubunruiNm.value = xTyubunruiNm;
	frmMeisai.hidKihonTaniCd.value = xTaniCd;
	frmMeisai.hidKihonTaniNm.value = xTaniNm;
	frmMeisai.hidShiborikomiKensu.value = parent.fraShiborikomi.document.frmShiborikomi.selShiborikomiKensu.value;
	//選択済み検索用
	frmMeisai.hidSentakuChk.value = parent.fraShiborikomi.frmShiborikomi.hidSentaku.value;
	// ソート順
	frmMeisai.hidSort.value = parent.fraShiborikomi.frmShiborikomi.hidSort.value;
	
	asSetShiborikomiCookie();

	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
function asSetShiborikomiCookie()
{
	csSetCookie("DefaultShiborikomiKensu", parent.fraShiborikomi.document.frmShiborikomi.selShiborikomiKensu.value);
}
<% call csFuncIsNumeric() %>
<% call csFuncToHankaku() %>
<% call csFuncNumcompare() %>
<% call csFuncChkSQL() %>
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</HEAD>

<%
	call csSetCookie

	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt_i		    'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数

	Dim agstrDaibunruiTbl()
	Dim agintDaibunruiCnt
	Dim agintDaibunruiResult
	Dim agstrTyubunruiTbl()
	Dim agintTyubunruiCnt
	Dim agintTyubunruiResult
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	If Not afCreateBunruiList Then Exit Sub

	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	if Request("hidKensakuHoukou") = "" then
		'初期検索画面表示
%>	<body onload="document.frmSearch.txtFrom.focus();
			csChgSecondListValue(frmSearch.selKihonTyubunrui,0,null,true,true,valKihonTyubunrui,txtKihonTyubunrui,cntKihonTyubunrui);">
		<center>
			<form action="list.asp" method="post" name="frmSearch" target="fraList">
				<input type="hidden" name="hidKensakuHoukou" value="0">
				<input type="hidden" name="hidRcdNumber" value="0">
				<table width="260px" height="20px" border="1" cellspacing="1" cellpadding="1"
					bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
					bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %>
					bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
					<tr bgcolor=<% = MASTER_TABLE_TITLE %>>
						<td align="center" colspan="2"><font color=white>基本食材検索</font></td></tr>
					<tr height="28px">
						<td nowrap width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
							<font color="white">表示件数</font>
						</td>
						<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
							<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%						for aglngCnt_i=5 to 25 step 5
							if aglngCnt_i=cint(agintHyoujiKensu) then
%>								<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
<%							else %>
								<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
<%							end if
						next
%>							</select>件</td>
					</tr>
					<tr height="28px">
						<td nowrap width="60px" bgcolor=<% = MASTER_TABLE_TITLE %>>
							<font color="white">大分類</font>
						</td>
						<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
							<select name="selKihonDaibunrui" style="width:100%"
							onchange="csChgSecondListValue(frmSearch.selKihonTyubunrui,this.selectedIndex,null,true,true,valKihonTyubunrui,txtKihonTyubunrui,cntKihonTyubunrui);">
<%						Call csMakeList(agstrDaibunruiTbl, 0, 1, 0, true, agintDaibunruiCnt) %>
							</select>
						</td>
					</tr>
					<tr height="28px">
						<td nowrap width="60px" bgcolor=<% = MASTER_TABLE_TITLE %>>
							<font color="white">中分類</font>
						</td>
						<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
							<select name="selKihonTyubunrui" style="width:100%">
<%						Call csMakeList(agstrTyubunruiTbl, 0, 1, 0, true, agintTyubunruiCnt) %>
							</select>
						</td>
					</tr>
					<tr height="28px">
						<td nowrap width="60px" bgcolor=<% = MASTER_TABLE_TITLE %>>
							<font color="white">コード</font>
						</td>
						<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
							<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 90px" maxlength=13 style="text-align:right">
							～
							<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 90px" maxlength=13 style="text-align:right">
						</td>
					</tr>
					<tr height="28px">
						<td nowrap width="60px" bgcolor=<% = MASTER_TABLE_TITLE %>>
							<font color="white">名称</font>
						</td>
						<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
							＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 160px">＊
						</td>
					</tr>
				</table>
				<p>
				<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
						onclick=" if (ChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
				<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id=reset1 name=reset1>
			</form>
		</center>
	</body>
</html>
<%		exit sub
	end if

	' 基本食材CD開始値
''	if Request("txtFrom")="" then
''		aglngFrom = 0
''	else
''		aglngFrom = Request("txtFrom")
''	end if
''	' 基本食材CD終了値
''	if Request("txtTo")="" then
''		aglngTo = 99999999
''	else
''		aglngTo = Request("txtTo")
''	end if
	' 基本食材名称
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	
	
	'SQL文
	xStr = "select M_基本食材.基本食材CD, M_基本食材.食材略称 "
	xStr = xStr & ", M_基本食材.大分類CD, isnull(M_大分類.大分類名称, '') "
	xStr = xStr & ", M_基本食材.中分類CD, M_中分類.中分類名称 "
	xStr = xStr & ", M_基本食材.調理単位CD, M_単位.単位名称 "
	xStr = xStr & " from M_基本食材 "
	xStr = xStr & " left join M_大分類 on "
	xStr = xStr & " M_基本食材.企業CD = M_大分類.企業CD "
	xStr = xStr & " and M_基本食材.大分類CD = M_大分類.大分類CD "
	xStr = xStr & " left join M_中分類 on "
	xStr = xStr & " M_基本食材.企業CD = M_中分類.企業CD "
	xStr = xStr & " and M_基本食材.大分類CD = M_中分類.大分類CD "
	xStr = xStr & " and M_基本食材.中分類CD = M_中分類.中分類CD "
	xStr = xStr & " left join M_単位 on "
	xStr = xStr & " M_基本食材.調理単位CD = M_単位.単位CD "
	xStr = xStr & " where M_基本食材.企業CD = " & Session("wk_ComCd")
''	xStr = xStr & " and M_基本食材.基本食材CD >= '" & aglngFrom & "' and M_基本食材.基本食材CD <= '" & aglngTo & "' "
	If CStr(Request("txtFrom")) <> "" Then
		xStr = xStr & " and M_基本食材.基本食材CD >= '" & CStr(Request("txtFrom")) & "' "
	End If
	If CStr(Request("txtTo")) <> "" Then
		xStr = xStr & " and M_基本食材.基本食材CD <= '" & CStr(Request("txtTo")) & "' "
	End If
	if agstrKensakuNm <> "" then
		xStr = xStr & " and M_基本食材.食材略称 like '%" & agstrKensakuNm & "%'"
	end if
	If Request("selKihonDaibunrui") <> "NOSELECT" And Request("selKihonDaibunrui") <> "" Then
		xStr = xStr & " and M_基本食材.大分類CD = " & Request("selKihonDaibunrui")
	End If
	If Request("selKihonTyubunrui") <> "NOSELECT" And Request("selKihonTyubunrui") <> "" Then
		xStr = xStr & " and M_基本食材.中分類CD = " & Request("selKihonTyubunrui")
	End If
	xStr = xStr & " order by M_基本食材.大分類CD, M_基本食材.中分類CD, M_基本食材.基本食材CD "

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg
		case SQL_DATA_NONE
			'データ無し処理
			'検索データ総数設定
			call asNullHTML(0)
		case SQL_DATA_DEL
			'他ユーザからのデータ削除時の処理
			'検索データ総数設定
			call asDelHTML
		case SQL_NG
			'エラー
			call asErrorHTML
		case else
			'HTML文作成
			'検索データ総数設定
			call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Rev6.7.19 新規作成 by 安倍
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<input type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>></FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Rev6.7.19 新規作成 by 安倍
'************************************************************************
	Dim agstrDaiburuiCd
	Dim apIdx
	Dim apstrData
%>
	<table WIDTH="260px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
			bordercolor=<% = MASTER_TABLE_BORDERCOLOR %>
			bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %>
			bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr ALIGN="center">
			<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngTotalData %></strong></font>
				<font color="white">
				件 (
				<select name="selPage" style="width:40px; text-align:right;"
					onchange="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.hidRcdNumber.value=<%=agintHyoujiKensu%> * (this.value - 2);frmChgPage.submit();">
<%			For apIdx = 1 To (aglngTotalData + CInt(agintHyoujiKensu) - 1) \ CInt(agintHyoujiKensu) %>
<%				If CInt(aglngRcdNum / CInt(agintHyoujiKensu) + 1) = CInt(apIdx) Then %>
					<option value="<%= apIdx %>" selected><%=apIdx%></option>
<%				Else %>
					<option value="<%= apIdx %>"><%=apIdx%></option>
<%				End If %>
<%			Next %>
				</select>
				 / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
				</font>
			</td>
		</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="260px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
			bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %>
			bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td width="60px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td width="180px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">食材名称</font></td>
		</tr>
<%	aglngCnt_i = 0
	agstrDaiburuiCd = agstrTblData(2, aglngCnt_i) %>
<%		If Trim(Cstr(agstrTblData(3, 0))) <> "" Then %>
		<tr bgcolor="<%= MASTER_TABLE_SUBFIELD %>">
			<td align="left" colspan="2"><%= agstrTblData(3, 0) %></td>
		</tr>
<%		End If %>
<%	Do until aglngCnt_i > ubound(agstrTblData,2) 
		If CInt(agstrDaiburuiCd) <> CInt(agstrTblData(2, aglngCnt_i)) Then
%>		<tr bgcolor="<%= MASTER_TABLE_SUBFIELD %>">
			<td align="left" colspan="2"><%=agstrTblData(3, aglngCnt_i)%></td>
		</tr>
<%			agstrDaiburuiCd = agstrTblData(2, aglngCnt_i)
		End If

		' JavaScript引数用文字列を作成
		apstrData = "'" & agstrTblData(0, aglngCnt_i) & "','" & agstrTblData(1, aglngCnt_i) & "'"
		apstrData = apstrData & "," & agstrTblData(2, aglngCnt_i) & ",'" & agstrTblData(3, aglngCnt_i) & "'"
		apstrData = apstrData & "," & agstrTblData(4, aglngCnt_i) & ",'" & agstrTblData(5, aglngCnt_i) & "'"
		apstrData = apstrData & "," & agstrTblData(6, aglngCnt_i) & ",'" & agstrTblData(7, aglngCnt_i) & "'"
%>		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--基本食材CD-->
			<td width="60px" align="right"><a href="javascript:if (afDataSend(<% = apstrData %>)){frmMeisai.submit();}"><% = agstrTblData(0,aglngCnt_i) %></a></td>
			<!--食材名称-->
			<td width="180px"><a href="javascript:if (afDataSend(<% = apstrData %>)){frmMeisai.submit();}"><% = agstrTblData(1,aglngCnt_i) %></a></td>
		</tr>
<%		aglngCnt_i = aglngCnt_i + 1
	Loop
%>
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidKihonSyokuzaiCd">
		<input type="hidden" name="hidKihonSyokuzaiNm">
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidKihonDaibunruiCd">
		<input type="hidden" name="hidKihonDaibunruiNm">
		<input type="hidden" name="hidKihonTyubunruiCd">
		<input type="hidden" name="hidKihonTyubunruiNm">
		<input type="hidden" name="hidKihonTaniCd">
		<input type="hidden" name="hidKihonTaniNm">
		<input type="hidden" name="hidShiborikomiKensu">
		<input type="hidden" name="hidSyokuzaiCdFrom">
		<input type="hidden" name="hidSyokuzaiCdTo">
		<input type="hidden" name="hidSyokuzaiKana">
		<input type="hidden" name="hidDaibunruiCd">
		<input type="hidden" name="hidTyubunruiCd">
		<input type="hidden" name="hidSentakuChk">
		<input type="hidden" name="hidSort">
	</form>

	</TABLE>
	<%
end sub
%>

<%
Sub asNullHTML(apIdx)
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: apIdx: 出力メッセ－ジ識別
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Rev 6.7.19 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	Select Case apIdx
		Case "1"
			xMsg = "大分類マスタに登録がありません"
		Case Else
			xMsg = "検索データはありませんでした"
	End Select
	'HTML作成
%>
	<body>
		<center>
			<strong><font color=red><%= xMsg %></font></strong>
			<p>
			<form action="list.asp" method="post" name="frmMeisai" target="fraList">
<%			If CStr(apIdx) = "0" Then %>
				<input type="submit" value="検索画面に戻る" id=button1 name=button1>
<%			End If %>
				<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
			</form>
		</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Rev 6.7.19 新規作成 by 安倍
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
		検索をやり直してください。</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Rev 6.7.19 新規作成 by 安倍
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>

<%
Function afCreateBunruiList()
'************************************************************************
'*  関数名　　: afCreateBunruiList
'*  機能概要　: 大分類、中分類のリストボックスを作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Rev 6.7.19 新規作成 by 安倍
'************************************************************************
	Dim xSql

	afCreateBunruiList = False

	xSql = "select 大分類CD, 大分類名称 from M_大分類 "
	xSql = xSql & " where 企業CD = " & Session("wk_ComCd")
	xSql = xSql & " order by 大分類CD "

	agintDaibunruiResult = cfMkArraySearchData(xSql, agintDaibunruiCnt, agstrDaibunruiTbl, true)
	Select Case agintDaibunruiResult
		Case SQL_NG
			Call asErrorHTML
			Exit Function
		Case SQL_DATA_NONE
			Redim agstrDaibunruiTbl(0,2)
''			Call asNullHTML(1)
''			Exit Function
	End Select

	xSql = "select 大分類CD, 中分類CD, 中分類名称 from M_中分類 "
	xSql = xSql & " where 企業CD = " & Session("wk_ComCd")
	xSql = xSql & " order by 大分類CD, 中分類CD "

	agintTyubunruiResult = cfMkArraySearchData(xSql, agintTyubunruiCnt, agstrTyubunruiTbl, true)
	Select Case agintTyubunruiResult
		Case SQL_NG
			Call asErrorHTML
			Exit Function
	End Select

	' 大分類と中分類で親子関係を作成
	cgstrSecondValueNm = "valKihonTyubunrui"
	cgstrSecondTextNm  = "txtKihonTyubunrui"
	cgstrSecondCountNm = "cntKihonTyubunrui"
	Call csMoveArray(agstrDaibunruiTbl, cgintFirst)
	Call csMoveArray(agstrTyubunruiTbl, cgintSecond)
	Call csMakeSecondArray(agintTyubunruiResult, agintDaibunruiCnt, 0, 0, 1, 2)
	Call csChgSecondListValue

	afCreateBunruiList = True
	Exit Function
End Function
%>

