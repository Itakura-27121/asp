<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: SVR設定マスタの検索画面を作成
'*  備考　　　　　:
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
	//ローマ字、数字以外不可(From)
	moto = frmSearch.txtFrom.value
	moto = new String(moto)
	result = moto.search(/[^0-9a-zA-Z ]/)	
	if (result >= 0) {
		alert('ユーザIDは半角英数で入力してください。')
		frmSearch.txtFrom.focus()
		return false;
	}
	//全角から半角へ変更(To)
	if (csFuncToHankaku(document.frmSearch.txtTo)==false){return false;}
	//ローマ字、数字以外不可(To)
	moto = frmSearch.txtTo.value
	moto = new String(moto)
	result = moto.search(/[^0-9a-zA-Z ]/)	
	if (result >= 0) {
		alert('ユーザIDは半角英数で入力してください。')
		frmSearch.txtTo.focus()
		return false;
	}
	//大小比較チェック
	if (csFuncNumcompare(document.frmSearch.txtFrom,document.frmSearch.txtTo)==false){return false;}
	//名称検索SQLチェック
	if (csFuncChkSQL(document.frmSearch.txtKana)==false){return false;}
	return true;
}

//企業選択時に企業CDをコマンド画面のフォーム(hidUserId,hidKigyoCd,hidTenpoCd)に送る
function afDataSend(xxx,xKigCd,xTenCd)
{
	//企業絞りこみ条件チェック
	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtKigFrom)==false){return false;}
	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtKigTo)==false){return false;}
	if (csFuncIsNumeric(parent.fraShiborikomi.document.frmShiborikomi.txtKigFrom)==false){return false;}
	if (csFuncIsNumeric(parent.fraShiborikomi.document.frmShiborikomi.txtKigTo)==false){return false;}
	if (csFuncNumcompare(parent.fraShiborikomi.document.frmShiborikomi.txtKigFrom,parent.fraShiborikomi.document.frmShiborikomi.txtKigTo)==false){return false;}
	if (csFuncChkSQL(parent.fraShiborikomi.document.frmShiborikomi.txtKigKana)==false){return false;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtKigFrom.value==""){
		frmMeisai.hidKigyoCdFrom.value = 0;
	}else{
		frmMeisai.hidKigyoCdFrom.value = parent.fraShiborikomi.document.frmShiborikomi.txtKigFrom.value;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtKigTo.value==""){
		frmMeisai.hidKigyoCdTo.value = 99999999;
	}else{
		frmMeisai.hidKigyoCdTo.value = parent.fraShiborikomi.document.frmShiborikomi.txtKigTo.value;}
	frmMeisai.hidKigyoKana.value = parent.fraShiborikomi.document.frmShiborikomi.txtKigKana.value;

	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtTenFrom)==false){return false;}
	if (csFuncToHankaku(parent.fraShiborikomi.document.frmShiborikomi.txtTenTo)==false){return false;}
	if (csFuncIsNumeric(parent.fraShiborikomi.document.frmShiborikomi.txtTenFrom)==false){return false;}
	if (csFuncIsNumeric(parent.fraShiborikomi.document.frmShiborikomi.txtTenTo)==false){return false;}
	if (csFuncNumcompare(parent.fraShiborikomi.document.frmShiborikomi.txtTenFrom,parent.fraShiborikomi.document.frmShiborikomi.txtTenTo)==false){return false;}
	if (csFuncChkSQL(parent.fraShiborikomi.document.frmShiborikomi.txtTenKana)==false){return false;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtTenFrom.value==""){
		frmMeisai.hidTenpoCdFrom.value = 0;
	}else{
		frmMeisai.hidTenpoCdFrom.value = parent.fraShiborikomi.document.frmShiborikomi.txtTenFrom.value;}
	if (parent.fraShiborikomi.document.frmShiborikomi.txtTenTo.value==""){
		frmMeisai.hidTenpoCdTo.value = 99999999;
	}else{
		frmMeisai.hidTenpoCdTo.value = parent.fraShiborikomi.document.frmShiborikomi.txtTenTo.value;}
	frmMeisai.hidTenpoKana.value = parent.fraShiborikomi.document.frmShiborikomi.txtTenKana.value;
	//明細表示用
	frmMeisai.hidUserId.value  = xxx;
	frmMeisai.hidKigyoCd.value = xKigCd;
	frmMeisai.hidTenpoCd.value = xTenCd;
	
	//選択済み検索用
	frmMeisai.hidSentakuChk.value = parent.fraShiborikomi.frmShiborikomi.hidSentaku.value;
	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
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
	Dim xxx 
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<BODY onload="document.frmSearch.txtFrom.focus();">
		<CENTER>
		<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou" value="0">
		<INPUT type="hidden" name="hidRcdNumber" value="0">
		<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
		<TD ALIGN="center"><FONT color=white>スーパーバイザーユーザ検索</FONT></TD>
		</TR>
		</TABLE>
		<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
						<%
						for aglngCnt_i=5 to 25 step 5
							if aglngCnt_i=cint(agintHyoujiKensu) then
						%>
							<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
						<%
							else
						%>
							<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
						<%
							end if
						next
						%>
					</select>件</td></tr>
			<TR>
				<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>コード</FONT>
				</TD>
				<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
				<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				～
				<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				</TD>
			</TR>
			<TR>
				<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<FONT color=white>略称</FONT>
				</TD>
				<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
				＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊
				</TD>
			</TR>
		</TABLE>
		<P>
		<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
							onclick=" if (ChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
		<INPUT type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id=reset1 name=reset1>
		</FORM>
		</CENTER>
		</BODY>
		</HTML>
		<%
		exit sub
	end if
	

	if Request("txtFrom")<>"" then
		 aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")<>"" then
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	
	'SQL文
	xStr = "		select M_ユーザ.ﾕｰｻﾞID,M_ユーザ.企業CD,M_ユーザ.店舗CD,"
 	xStr = xStr & " case when M_ユーザ.ﾕｰｻﾞ名 is NULL then '' "
 	xStr = xStr & "else M_ユーザ.ﾕｰｻﾞ名 end  "
	xStr = xStr & ",M_企業.企業名称,M_企業.企業略称  "
	xStr = xStr & " from M_ユーザ (nolock) inner join  M_企業 (nolock) "
	xStr = xStr & " on M_ユーザ.企業CD = M_企業.企業CD "
	xStr = xStr & " where M_ユーザ.利用者区分 = 5 "
	
	if Request("txtFrom")<>"" then
		xStr = xStr & " and M_ユーザ.ﾕｰｻﾞID >= '" & aglngFrom & "'"
	end if
	if Request("txtTo")<>"" then
		xStr = xStr & " and M_ユーザ.ﾕｰｻﾞID <= '" & aglngTo & "'"
	end if
	
	if agstrKensakuNm <> "" then
		xStr = xStr & " and 企業略称 like '%" & agstrKensakuNm & "%'"
	end if
	xStr = xStr & " order by M_ユーザ.ﾕｰｻﾞID,M_ユーザ.企業CD"	
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)

	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		call asNullHTML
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
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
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
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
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
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim apKignm		'企業名称(ﾕｰｻﾞ名)表示用

	%>
	<table WIDTH="280px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="280px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD width=25% height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>ﾕｰｻﾞID</FONT></TD>
		<TD width=75% height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>企業名称(ﾕｰｻﾞ名)</FONT></TD>
	</TR>
	<%
	aglngCnt_i = 0
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		%>
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--ﾕｰｻﾞID-->
			<TD width=60px align=right><a href="javascript:if (afDataSend('<% = agstrTblData(0,aglngCnt_i) %>',<% = agstrTblData(1,aglngCnt_i) %>,<% = agstrTblData(2,aglngCnt_i) %>)){frmMeisai.submit();}"><% = agstrTblData(0,aglngCnt_i) %></a></TD>
			<!--企業略称-->
			<TD width=200px><a href="javascript:if (afDataSend('<% = agstrTblData(0,aglngCnt_i) %>',<% = agstrTblData(1,aglngCnt_i) %>,<% = agstrTblData(2,aglngCnt_i) %>)){frmMeisai.submit();}">
				<%if agstrTblData(3,aglngCnt_i)  <> "" then
					apKignm = agstrTblData(5,aglngCnt_i) & "(" & agstrTblData(3,aglngCnt_i) & ")"
				  else
					apKignm = agstrTblData(5,aglngCnt_i)
				  end if%>
				<% = apKignm%></a></TD>
		</TR>
		<%
		aglngCnt_i = aglngCnt_i + 1
	Loop
	%>
	<!--企業情報表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidUserId">  
		<input type="hidden" name="hidKigyoCd"> 
		<input type="hidden" name="hidTenpoCd">  
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidKigyoCdFrom"> 
		<input type="hidden" name="hidKigyoCdTo">
		<input type="hidden" name="hidKigyoKana">  
		<input type="hidden" name="hidTenpoCdFrom"> 
		<input type="hidden" name="hidTenpoCdTo">  		
		<input type="hidden" name="hidTenpoKana">  
		<input type="hidden" name="hidSentakuChk">  
	</form>

	</TABLE>
	<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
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
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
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
'*  更新履歴　: 2010/03/10 Ver 001 版数を001とする  by 樋野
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

